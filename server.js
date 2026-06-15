'use strict';
require('dotenv').config();
const express  = require('express');
const multer   = require('multer');
const axios    = require('axios');
const nodemailer = require('nodemailer');
const { google } = require('googleapis');
const { Readable } = require('stream');
const path     = require('path');

const { parseXlsx, computeMetrics, computeDelta, detectAlerts } = require('./analyzer');
const { generateReport } = require('./reporter');
const { buildWhatsApp }  = require('./whatsapp');

const app    = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });
app.use(express.json());

/* ── env vars (set in Railway dashboard) ──────────────────────────────────
   GMAIL_USER          sergio@portland.cl
   GMAIL_APP_PASSWORD  tu app-password de Google
   REPORT_TO           sergio@portland.cl   (a quién mandar el Word)
   WHATSAPP_PHONE      569XXXXXXXX
   CALLMEBOT_APIKEY    tu key de CallMeBot
   GOOGLE_SA_JSON      JSON completo de la service account (base64 o raw)
   DRIVE_FOLDER_ID     ID carpeta Google Drive para historial
   AGENT_SECRET        string secreto para autenticar Make (cualquier texto largo)
──────────────────────────────────────────────────────────────────────── */

/* ── Google Drive helpers ── */
function getDriveClient() {
  const raw = process.env.GOOGLE_SA_JSON;
  if (!raw) return null;
  const creds = JSON.parse(Buffer.isBuffer(raw) ? raw : raw.startsWith('{') ? raw : Buffer.from(raw,'base64').toString());
  const auth = new google.auth.GoogleAuth({ credentials: creds, scopes: ['https://www.googleapis.com/auth/drive'] });
  return google.drive({ version: 'v3', auth });
}

async function saveMetricsToDrive(drive, metrics, fileName) {
  if (!drive || !process.env.DRIVE_FOLDER_ID) return null;
  const content = JSON.stringify(metrics);
  const histName = `datasur_metrics_${Date.now()}.json`;
  const res = await drive.files.create({
    requestBody: { name: histName, parents: [process.env.DRIVE_FOLDER_ID] },
    media: { mimeType: 'application/json', body: Readable.from([content]) },
    fields: 'id',
  });
  return res.data.id;
}

async function loadPreviousMetrics(drive) {
  if (!drive || !process.env.DRIVE_FOLDER_ID) return null;
  const res = await drive.files.list({
    q: `'${process.env.DRIVE_FOLDER_ID}' in parents and name contains 'datasur_metrics_' and trashed=false`,
    orderBy: 'createdTime desc',
    pageSize: 2,
    fields: 'files(id,name,createdTime)',
  });
  const files = res.data.files || [];
  if (files.length < 2) return null; // need at least 2 (current will be saved after this)
  // second most recent = previous period
  const prev = files[1];
  const dl = await drive.files.get({ fileId: prev.id, alt: 'media' }, { responseType: 'text' });
  return JSON.parse(dl.data);
}

async function saveReportToDrive(drive, buffer, fileName) {
  if (!drive || !process.env.DRIVE_FOLDER_ID) return null;
  const res = await drive.files.create({
    requestBody: { name: fileName, parents: [process.env.DRIVE_FOLDER_ID] },
    media: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', body: Readable.from([buffer]) },
    fields: 'id,webViewLink',
  });
  return res.data.webViewLink;
}

/* ── Gmail helpers ── */
function getMailer() {
  if (!process.env.GMAIL_USER || !process.env.GMAIL_APP_PASSWORD) return null;
  return nodemailer.createTransport({
    service: 'gmail',
    auth: { user: process.env.GMAIL_USER, pass: process.env.GMAIL_APP_PASSWORD },
  });
}

async function sendEmail(mailer, { to, subject, text, attachmentBuffer, attachmentName }) {
  if (!mailer) { console.warn('No mailer configured'); return; }
  await mailer.sendMail({
    from: `"Portland Analytics" <${process.env.GMAIL_USER}>`,
    to, subject, text,
    attachments: attachmentBuffer ? [{ filename: attachmentName, content: attachmentBuffer }] : [],
  });
}

/* ── WhatsApp via CallMeBot ── */
async function sendWhatsApp(text) {
  const phone = process.env.WHATSAPP_PHONE;
  const key   = process.env.CALLMEBOT_APIKEY;
  if (!phone || !key) { console.warn('WhatsApp not configured'); return; }
  const msg = encodeURIComponent(text);
  await axios.get(`https://api.callmebot.com/whatsapp.php?phone=${phone}&text=${msg}&apikey=${key}`);
}

/* ── health check ── */
app.get('/', (req, res) => res.json({ status: 'ok', service: 'datasur-agent', version: '1.0' }));

/* ── main webhook ── */
app.post('/analyze', upload.single('file'), async (req, res) => {
  // simple auth
  const secret = req.headers['x-agent-secret'] || req.body?.secret;
  if (process.env.AGENT_SECRET && secret !== process.env.AGENT_SECRET) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const file = req.file;
  if (!file) return res.status(400).json({ error: 'No se recibió archivo (campo: file)' });

  const fileName = file.originalname || 'datasur.xlsx';
  console.log(`[datasur-agent] Procesando: ${fileName} (${(file.size/1024).toFixed(0)} KB)`);

  try {
    /* 1 ── parse xlsx */
    const rows = parseXlsx(file.buffer);
    if (!rows.length) return res.status(422).json({ error: 'Archivo sin datos válidos' });

    /* 2 ── compute metrics */
    const metrics = computeMetrics(rows);

    /* 3 ── Drive: load previous, save current */
    const drive = getDriveClient();
    const prevMetrics = await loadPreviousMetrics(drive).catch(() => null);
    await saveMetricsToDrive(drive, metrics, fileName).catch(() => null);

    /* 4 ── delta + alerts */
    const delta  = computeDelta(metrics, prevMetrics);
    const alerts = detectAlerts(metrics, delta);

    /* 5 ── generate Word report */
    const reportName = `Datasur_Portland_${metrics.periodo.desde?.toISOString().slice(0,10) || 'reporte'}.docx`;
    const reportBuffer = await generateReport(metrics, delta, alerts, fileName);
    await saveReportToDrive(drive, reportBuffer, reportName).catch(() => null);

    /* 6 ── send WhatsApp */
    const waText = buildWhatsApp(metrics, delta, alerts, fileName);
    await sendWhatsApp(waText).catch(e => console.warn('WhatsApp error:', e.message));

    /* 7 ── send email with Word attached */
    const mailer = getMailer();
    const emailSubject = `📊 Análisis Datasur — ${metrics.periodo.desde?.toLocaleDateString('es-CL')} al ${metrics.periodo.hasta?.toLocaleDateString('es-CL')}`;
    const emailText = waText.replace(/\*/g, '').replace(/_/g, '');
    await sendEmail(mailer, {
      to:   process.env.REPORT_TO || process.env.GMAIL_USER,
      subject: emailSubject,
      text: emailText,
      attachmentBuffer: reportBuffer,
      attachmentName:   reportName,
    }).catch(e => console.warn('Email error:', e.message));

    /* 8 ── respond to Make */
    console.log(`[datasur-agent] ✅ Completado — ${rows.length} registros, ${alerts.length} alertas`);
    res.json({
      ok: true,
      registros: rows.length,
      periodo: {
        desde: metrics.periodo.desde,
        hasta: metrics.periodo.hasta,
      },
      totales: {
        cif:    Math.round(metrics.totales.cif),
        kg:     Math.round(metrics.totales.kg),
        cifTon: Math.round(metrics.ratios.cifTon),
      },
      alertas: alerts.length,
      mensajes: {
        whatsapp: 'enviado',
        email:    'enviado',
        reporte:  reportName,
      },
    });

  } catch (err) {
    console.error('[datasur-agent] Error:', err);
    res.status(500).json({ error: err.message, stack: err.stack?.slice(0, 400) });
  }
});

/* ── optional: manual trigger via JSON with base64 file ── */
app.post('/analyze-base64', express.json({ limit: '50mb' }), async (req, res) => {
  const secret = req.body?.secret;
  if (process.env.AGENT_SECRET && secret !== process.env.AGENT_SECRET) {
    return res.status(401).json({ error: 'Unauthorized' });
  }
  if (!req.body?.file) return res.status(400).json({ error: 'Campo "file" (base64) requerido' });

  req.file = {
    buffer: Buffer.from(req.body.file, 'base64'),
    originalname: req.body.fileName || 'datasur.xlsx',
    size: Buffer.from(req.body.file, 'base64').length,
  };
  req.body = {}; // clear so multer-like handler works
  // Re-route to same logic — simpler to just call the logic directly
  const file = req.file;
  const fileName = file.originalname;
  try {
    const rows = parseXlsx(file.buffer);
    if (!rows.length) return res.status(422).json({ error: 'Sin datos' });
    const metrics = computeMetrics(rows);
    const drive = getDriveClient();
    const prevMetrics = await loadPreviousMetrics(drive).catch(() => null);
    await saveMetricsToDrive(drive, metrics, fileName).catch(() => null);
    const delta  = computeDelta(metrics, prevMetrics);
    const alerts = detectAlerts(metrics, delta);
    const reportName   = `Datasur_Portland_${metrics.periodo.desde?.toISOString().slice(0,10) || 'reporte'}.docx`;
    const reportBuffer = await generateReport(metrics, delta, alerts, fileName);
    await saveReportToDrive(drive, reportBuffer, reportName).catch(() => null);
    const waText = buildWhatsApp(metrics, delta, alerts, fileName);
    await sendWhatsApp(waText).catch(e => console.warn('WA:', e.message));
    const mailer = getMailer();
    await sendEmail(mailer, {
      to: process.env.REPORT_TO || process.env.GMAIL_USER,
      subject: `📊 Análisis Datasur — ${fileName}`,
      text: waText.replace(/\*/g,'').replace(/_/g,''),
      attachmentBuffer: reportBuffer,
      attachmentName: reportName,
    }).catch(e => console.warn('Mail:', e.message));
    res.json({ ok: true, registros: rows.length, alertas: alerts.length });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`[datasur-agent] Escuchando en puerto ${PORT}`));
