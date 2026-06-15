'use strict';
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, Header, Footer,
} = require('docx');

const NAVY  = '1A5FA8';
const TEAL  = '3C9FC0';
const ORANGE= 'E8833A';
const GREEN = '3FA372';
const GREY  = '6B7785';
const WHITE = 'FFFFFF';

const fmtUSD = n => `$${Math.round(n).toLocaleString('es-CL')}`;
const fmtTon = n => `${(n / 1000).toLocaleString('es-CL', { maximumFractionDigits: 1 })} t`;
const fmtPct = n => `${Number(n).toFixed(1)}%`;
const fmtNum = n => Math.round(n).toLocaleString('es-CL');
const fmtDate = d => d ? d.toLocaleDateString('es-CL', { day: '2-digit', month: 'long', year: 'numeric' }) : '—';
const pctArrow = p => p === null ? '' : (+p > 0 ? ` ▲${Math.abs(p)}%` : ` ▼${Math.abs(p)}%`);

function border() {
  const b = { style: BorderStyle.SINGLE, size: 1, color: 'D0D5DD' };
  return { top: b, bottom: b, left: b, right: b };
}

function cell(text, opts = {}) {
  const { bold = false, bg = null, color = null, align = AlignmentType.LEFT, size = 18 } = opts;
  return new TableCell({
    borders: border(),
    width: { size: opts.w || 2000, type: WidthType.DXA },
    shading: bg ? { fill: bg, type: ShadingType.CLEAR } : undefined,
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: align,
      children: [new TextRun({ text: String(text), bold, color: color || '000000', size, font: 'Calibri' })],
    })],
  });
}

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 280, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 4 } },
    children: [new TextRun({ text, bold: true, size: 28, color: NAVY, font: 'Calibri' })],
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text, bold: true, size: 22, color: TEAL, font: 'Calibri' })],
  });
}

function body(text) {
  return new Paragraph({
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 18, font: 'Calibri' })],
  });
}

function kpiTable(kpis) {
  // kpis: [{label, value, sub}]
  const cols = kpis.length;
  const colW = Math.floor(9360 / cols);
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: Array(cols).fill(colW),
    rows: [
      new TableRow({ children: kpis.map(k => new TableCell({
        borders: border(),
        width: { size: colW, type: WidthType.DXA },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 160, right: 160 },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: k.value, bold: true, size: 28, color: WHITE, font: 'Calibri' })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: k.label, size: 14, color: 'BBDEFB', font: 'Calibri' })] }),
          ...(k.sub ? [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: k.sub, size: 14, color: 'FFA500', font: 'Calibri' })] })] : []),
        ],
      })) }),
    ],
  });
}

function rankTable(headers, rows, colWidths) {
  const totalW = colWidths.reduce((s, w) => s + w, 0);
  return new Table({
    width: { size: totalW, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [
      new TableRow({
        children: headers.map((h, i) => new TableCell({
          borders: border(),
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: NAVY, type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: h, bold: true, size: 16, color: WHITE, font: 'Calibri' })] })],
        })),
      }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((v, ci) => new TableCell({
          borders: border(),
          width: { size: colWidths[ci], type: WidthType.DXA },
          shading: ri % 2 === 0 ? { fill: 'F0F4F8', type: ShadingType.CLEAR } : undefined,
          margins: { top: 60, bottom: 60, left: 120, right: 120 },
          children: [new Paragraph({
            alignment: ci > 0 ? AlignmentType.RIGHT : AlignmentType.LEFT,
            children: [new TextRun({ text: String(v), size: 16, font: 'Calibri' })],
          })],
        })),
      })),
    ],
  });
}

function spacer() { return new Paragraph({ children: [new TextRun({ text: '' })] }); }

/* ── main export ── */
async function generateReport(metrics, delta, alerts, fileName) {
  const { periodo, totales, ratios, conteos, importadores, proveedores, paises, precios, tendencia, fletePorPais } = metrics;

  const titleDate = `${fmtDate(periodo.desde)} — ${fmtDate(periodo.hasta)}`;
  const totalTon = totales.kg / 1000;

  /* ── alertas section ── */
  const alertParas = alerts.length
    ? alerts.map(a => new Paragraph({
        spacing: { after: 60 },
        children: [new TextRun({ text: `${a.nivel}  ${a.msg}`, size: 17, font: 'Calibri', bold: a.nivel.includes('🔴') })],
      }))
    : [body('Sin alertas detectadas en este período.')];

  /* ── delta section ── */
  const deltaParas = delta ? [
    body(`• CIF total: ${fmtUSD(delta.cif.actual)} ${pctArrow(delta.cif.pct)} vs período anterior`),
    body(`• Volumen:   ${fmtTon(delta.kg.actual)}${pctArrow(delta.kg.pct)} vs período anterior`),
    body(`• Precio CIF/t promedio: ${fmtUSD(delta.cifTon.actual)}/t${pctArrow(delta.cifTon.pct)}`),
    body(`• Flete %FOB: ${fmtPct(delta.flete.actual)}${pctArrow(delta.flete.pct)}`),
  ] : [body('Primera carga — sin período anterior para comparar.')];

  /* ── market share tables ── */
  const impRows = importadores.map((x, i) => [
    `${i + 1}. ${x.nombre}`, fmtUSD(x.cif), `${x.share.toFixed(1)}%`,
  ]);
  const provRows = proveedores.map((x, i) => [
    `${i + 1}. ${x.nombre}`, fmtUSD(x.cif), `${x.share.toFixed(1)}%`,
  ]);
  const paisRows = paises.map((x, i) => [
    `${i + 1}. ${x.pais}`, fmtTon(x.kg), `${x.share.toFixed(1)}%`,
  ]);

  /* ── precios table ── */
  const precioRows = precios.map(p => [
    p.producto, fmtUSD(p.min)+'/t', fmtUSD(p.cifTon)+'/t', fmtUSD(p.max)+'/t', fmtTon(p.kg),
  ]);

  /* ── tendencia table ── */
  const tendRows = tendencia.slice(-12).map(t => {
    const [y, m] = t.mes.split('-');
    const MES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
    return [`${MES[+m-1]} ${y}`, fmtUSD(t.cif), fmtTon(t.kg), fmtUSD(t.cifTon)+'/t'];
  });

  /* ── fletes table ── */
  const fleteRows = fletePorPais.map(f => [f.pais, fmtUSD(f.flete), fmtPct(f.fletePct)]);

  const doc = new Document({
    styles: {
      default: { document: { run: { font: 'Calibri', size: 18 } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 28, bold: true, font: 'Calibri', color: NAVY },
          paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 0 } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 22, bold: true, font: 'Calibri', color: TEAL },
          paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 1 } },
      ],
    },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      headers: { default: new Header({ children: [new Paragraph({
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 4 } },
        children: [
          new TextRun({ text: 'Distribuidora Portland  · ', bold: true, size: 18, color: NAVY, font: 'Calibri' }),
          new TextRun({ text: 'Análisis de Importaciones Datasur', size: 18, color: GREY, font: 'Calibri' }),
          new TextRun({ text: `    ${titleDate}`, size: 16, color: GREY, font: 'Calibri' }),
        ],
      })] }) },
      footers: { default: new Footer({ children: [new Paragraph({
        alignment: AlignmentType.RIGHT,
        children: [new TextRun({ text: 'Pág. ', size: 16, color: GREY, font: 'Calibri' }),
          new TextRun({ children: [PageNumber.CURRENT], size: 16, color: GREY, font: 'Calibri' })],
      })] }) },
      children: [
        /* ── PORTADA ── */
        spacer(), spacer(),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 },
          children: [new TextRun({ text: 'REPORTE DE IMPORTACIONES', bold: true, size: 40, color: NAVY, font: 'Calibri' })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
          children: [new TextRun({ text: 'Datasur Chile — Análisis de mercado', size: 22, color: GREY, font: 'Calibri' })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 },
          children: [new TextRun({ text: titleDate, size: 20, color: TEAL, font: 'Calibri' })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 },
          children: [new TextRun({ text: `Archivo analizado: ${fileName}`, size: 16, color: GREY, font: 'Calibri', italics: true })] }),
        spacer(),

        /* ── KPIs ── */
        kpiTable([
          { label: 'Valor CIF Total',  value: fmtUSD(totales.cif), sub: delta?.cif.pct !== undefined ? pctArrow(delta.cif.pct) : '' },
          { label: 'Volumen Total',    value: fmtTon(totalTon),    sub: delta?.kg.pct !== undefined ? pctArrow(delta.kg.pct) : '' },
          { label: 'CIF Unit. Prom.',  value: fmtUSD(ratios.cifTon)+'/t', sub: delta?.cifTon.pct !== undefined ? pctArrow(delta.cifTon.pct) : '' },
          { label: 'Flete % FOB',      value: fmtPct(ratios.fletePct) },
          { label: 'Operaciones',      value: fmtNum(periodo.registros) },
          { label: 'Importadores',     value: String(conteos.importadores) },
        ]),
        spacer(),

        /* ── ALERTAS ── */
        heading1('⚠️ Alertas del período'),
        ...alertParas, spacer(),

        /* ── COMPARACIÓN ── */
        heading1('📊 Comparación vs período anterior'),
        ...deltaParas, spacer(),

        /* ── MARKET SHARE ── */
        heading1('Market Share'),
        heading2('Por importador (top 10)'),
        rankTable(['Importador', 'US$ CIF', 'Share'], impRows, [4800, 2400, 2160]),
        spacer(),
        heading2('Por proveedor/exportador (top 10)'),
        rankTable(['Proveedor', 'US$ CIF', 'Share'], provRows, [4800, 2400, 2160]),
        spacer(),
        heading2('Por país de origen (top 8)'),
        rankTable(['País', 'Volumen', 'Share'], paisRows, [3600, 3000, 2760]),
        spacer(),
        body(`HHI de concentración (sobre CIF): ${Math.round(ratios.hhiVal).toLocaleString('es-CL')} — ${ratios.hhiVal < 1500 ? 'mercado competitivo' : ratios.hhiVal < 2500 ? 'concentración moderada' : 'alta concentración'}`),
        spacer(),

        /* ── PRECIOS ── */
        heading1('Precios CIF/t por producto'),
        rankTable(['Producto (estandarizado)', 'Mín/t', 'Prom pond./t', 'Máx/t', 'Volumen'], precioRows, [3200, 1350, 1550, 1350, 1910]),
        spacer(),

        /* ── TENDENCIA ── */
        heading1('Tendencia mensual'),
        rankTable(['Mes', 'US$ CIF', 'Volumen', 'CIF/t'], tendRows, [1400, 2400, 2400, 2760]),
        spacer(),

        /* ── FLETES ── */
        heading1('Fletes por país de origen'),
        ...(() => fleteRows.length
          ? [rankTable(['País', 'Flete US$', 'Flete % FOB'], fleteRows, [3600, 2800, 2960])]
          : [body('No se detectó información de flete en este archivo.')]
        )(),
        spacer(),
      ],
    }],
  });

  return Packer.toBuffer(doc);
}

module.exports = { generateReport };
