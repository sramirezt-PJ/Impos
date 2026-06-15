'use strict';
const XLSX = require('xlsx');

/* ── column synonyms (same logic as the HTML dashboard) ── */
const FIELD_SYNS = {
  fecha:      ['FECHA ACEPTACION','FECHA DE ACEPTACION','FECHA EMBARQUE','FECHA DECLARACION','FECHA','PERIODO'],
  importador: ['NOMBRE IMPORTADOR','RAZON SOCIAL IMPORTADOR','IMPORTADOR NOMBRE','IMPORTADOR','CONSIGNATARIO','RAZON SOCIAL','RECEPTOR','CLIENTE'],
  proveedor:  ['NOMBRE PROVEEDOR','PROVEEDOR','EXPORTADOR','EMBARCADOR','SHIPPER','SUPPLIER'],
  pais:       ['PAIS ORIGEN','PAIS DE ORIGEN','PAIS ADQUISICION','PAIS DE ADQUISICION','ORIGEN','PAIS'],
  partida:    ['PARTIDA ARANCELARIA','CODIGO ARANCELARIO','PARTIDA','ARANCEL','HS CODE','HS'],
  producto:   ['PRODUCTO','MERCANCIA','ITEM'],
  variedad:   ['VARIEDAD','MODELO','TIPO'],
  descripcion:['DESCRIPCION','DESCRIPCION COMERCIAL','DESCRIPCION ARANCELARIA','GLOSA','DETALLE'],
  kg:         ['PESO NETO TOTAL','KILOS NETOS','KG NETOS','PESO NETO','CANTIDAD','KILOS','PESO'],
  via:        ['VIA TRANSPORTE','VIA DE TRANSPORTE','MODO TRANSPORTE','VIA','TRANSPORTE'],
  cif:        ['US$ CIF','U$ CIF','VALOR CIF','CIF US$','CIF TOTAL','MONTO CIF','CIF'],
  fob:        ['US$ FOB','U$ FOB','VALOR FOB','FOB US$','FOB TOTAL','MONTO FOB','FOB'],
  flete:      ['US$ FLETE','U$ FLETE','VALOR FLETE','FLETE US$','MONTO FLETE','FLETE'],
  seguro:     ['US$ SEGURO','U$ SEGURO','VALOR SEGURO','SEGURO US$','MONTO SEGURO','SEGURO'],
};

const FIELD_TYPES = {
  fecha:'date', importador:'text', proveedor:'text', pais:'text',
  partida:'code', producto:'text', variedad:'text', descripcion:'text',
  kg:'num', via:'text', cif:'num', fob:'num', flete:'num', seguro:'num',
};

/* ── product standardization rules ── */
const STD_RULES = [
  ['Metionina',               ['DL METIONINA','D L METIONINA','DL-METIONINA','METIONINA','METHIONINE']],
  ['Metionina líquida (MHA)', ['HIDROXI ANALOGO','HYDROXY ANALOG','MHA','METIONINA LIQUIDA']],
  ['Lisina',                  ['L LISINA','LISINA','LYSINE','SULFATO DE LISINA','LISINA HCL']],
  ['Treonina',                ['TREONINA','THREONINE']],
  ['Triptófano',              ['TRIPTOFANO','TRYPTOPHAN']],
  ['Histidina',               ['HISTIDINA','HISTIDINE']],
  ['Arginina',                ['ARGININA','ARGININE']],
  ['Taurina',                 ['TAURINA','TAURINE']],
  ['Cloruro de colina',       ['CLORURO DE COLINA','COLINA','CHOLINE']],
  ['Lecitina de soja',        ['LECITINA','LECITHIN']],
  ['Aceite de pescado crudo', ['ACEITE DE PESCADO CRUDO','FISH OIL CRUDE','PESCADO CRUDO']],
  ['Aceite de pescado semirref.',['SEMIRREFINADO','SEMI REFINADO','SEMIREFINED']],
  ['Aceite de pescado',       ['ACEITE DE PESCADO','FISH OIL']],
  ['Aceite de algas (EPA/DHA)',['ALGA','ALGAL','SCHIZOCHYTRIUM']],
  ['Aceite de canola',        ['CANOLA','RAPESEED','COLZA']],
  ['Aceite de soja',          ['ACEITE DE SOJA','ACEITE DE SOYA','SOYBEAN OIL']],
  ['Aceite de palma/estearina',['ESTEARINA','STEARIN','PALMA','PALM OIL']],
  ['Glicerina',               ['GLICERINA','GLICEROL','GLYCERIN','GLYCEROL']],
  ['Gluten de trigo',         ['GLUTEN']],
  ['Harina de pescado',       ['HARINA DE PESCADO','FISH MEAL','FISHMEAL']],
  ['Vitamina C',              ['VITAMINA C','ASCORBIC','ASCORBATO']],
  ['Vitamina E',              ['VITAMINA E','TOCOFEROL','TOCOPHEROL']],
  ['Vitamina D3',             ['VITAMINA D','D3','COLECALCIFEROL']],
  ['BHT',                     ['BHT','BUTILHIDROXITOLUENO']],
  ['BHA',                     ['BHA','BUTILHIDROXIANISOL']],
  ['Etoxiquina',              ['ETOXIQUINA','ETHOXYQUIN']],
  ['Antioxidante (mezcla)',   ['ANTIOXIDANTE','ANTIOXIDANT']],
  ['Glicinato (quelatado)',   ['GLICINATO','GLYCINATE','QUELATO','CHELATE','PROTEINATO']],
  ['Fosfato monoamónico (MAP)',['MONOAMONICO','MONOAMMONIUM']],
  ['Fosfato monocálcico (MCP)',['MONOCALCICO','MONOCALCIUM']],
  ['Fosfato bicálcico (DCP)', ['BICALCICO','DICALCICO','DICALCIUM']],
  ['Bicarbonato de sodio',    ['BICARBONATO','SODIUM BICARB','NAHCO3']],
  ['Carbonato de calcio',     ['CARBONATO DE CALCIO','CALCIUM CARBONATE']],
];

/* ── helpers ── */
function normStr(s) {
  return String(s || '').toUpperCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^A-Z0-9$ ]/g, ' ').replace(/\s+/g, ' ').trim();
}

function toNum(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  let s = String(v).replace(/[^0-9.,-]/g, '').trim();
  if (!s) return 0;
  const hasC = s.includes(','), hasD = s.includes('.');
  if (hasC && hasD) {
    s = s.lastIndexOf(',') > s.lastIndexOf('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (hasC) {
    const p = s.split(',');
    s = (p.length > 2 || p[p.length - 1].length === 3) ? s.replace(/,/g, '') : s.replace(',', '.');
  } else if (hasD) {
    const p = s.split('.');
    if (p.length > 2 || p[p.length - 1].length === 3) s = s.replace(/\./g, '');
  }
  const n = parseFloat(s); return isFinite(n) ? n : 0;
}

function parseDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return isNaN(d) ? null : d;
  }
  const s = String(v || '').trim(); if (!s) return null;
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return new Date(y, +m[2] - 1, +m[1]); }
  const d = new Date(s); return isNaN(d) ? null : d;
}

function monthKey(d) { return d ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}` : 's/f'; }

function stdProduct(hay) {
  const n = normStr(hay);
  for (const [canon, kws] of STD_RULES) {
    for (const kw of kws) if (n.includes(normStr(kw))) return canon;
  }
  return null;
}

/* ── column auto-detection ── */
function detectColumns(headers, rows) {
  const used = new Set();
  const map = {};
  const sample = rows.slice(0, 80);

  function colStats(h) {
    let n = 0, num = 0;
    for (const row of sample) {
      const v = row[h]; if (v == null || String(v).trim() === '') continue;
      n++;
      if (typeof v === 'number') { num++; continue; }
      if (/^[\s$.,\-+]*\d[\d\s$.,]*$/.test(String(v).trim())) num++;
    }
    return { numFrac: n ? num / n : 0 };
  }

  const normH = headers.map(h => ({ h, n: normStr(h), stats: colStats(h) }));

  for (const [key, syns] of Object.entries(FIELD_SYNS)) {
    const cands = [];
    syns.forEach((syn, si) => {
      const ns = normStr(syn);
      normH.forEach(x => {
        if (used.has(x.h)) return;
        let rank = 0;
        if (x.n === ns) rank = 3;
        else if (x.n.startsWith(ns)) rank = 2;
        else if (x.n.includes(ns)) rank = 1;
        if (!rank) return;
        const score = rank * 10 + (syns.length - si);
        const prev = cands.find(c => c.h === x.h);
        if (!prev) cands.push({ h: x.h, score, stats: x.stats });
        else if (score > prev.score) prev.score = score;
      });
    });
    if (!cands.length) { map[key] = null; continue; }
    const type = FIELD_TYPES[key];
    cands.forEach(c => {
      let fit = 0;
      if (type === 'num') fit = c.stats.numFrac >= 0.7 ? 20 : c.stats.numFrac >= 0.4 ? 5 : -20;
      else if (type === 'text') fit = c.stats.numFrac <= 0.2 ? 20 : c.stats.numFrac <= 0.5 ? 0 : -25;
      c.total = c.score + fit;
    });
    cands.sort((a, b) => b.total - a.total);
    map[key] = cands[0].h;
    used.add(cands[0].h);
  }
  return map;
}

/* ── main parse function ── */
function parseXlsx(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });

  // find header row
  let hrIdx = 0, bestScore = -1;
  for (let i = 0; i < Math.min(15, aoa.length); i++) {
    const row = aoa[i] || [];
    const score = row.filter(c => String(c).trim() !== '').length
      + row.filter(c => typeof c === 'string' && c.trim().length > 1 && isNaN(toNum(c))).length * 1.5;
    if (score > bestScore) { bestScore = score; hrIdx = i; }
  }

  const headers = (aoa[hrIdx] || []).map(h => String(h).trim());
  const rawRows = [];
  for (let i = hrIdx + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r.every(c => String(c).trim() === '')) continue;
    const o = {}; headers.forEach((h, j) => { o[h] = r[j]; });
    rawRows.push(o);
  }

  const map = detectColumns(headers, rawRows);
  const get = (o, k) => map[k] ? o[map[k]] : '';

  const rows = rawRows.map(o => {
    const kg = toNum(get(o, 'kg'));
    const cif = toNum(get(o, 'cif'));
    let fob = toNum(get(o, 'fob'));
    let flete = toNum(get(o, 'flete'));
    const seguro = toNum(get(o, 'seguro'));
    if (!fob && cif) fob = Math.max(0, cif - flete - seguro) || cif;
    if (!flete && cif && fob) flete = Math.max(0, cif - fob - seguro);
    let partida = String(get(o, 'partida') || '').trim().replace(/\.0$/, '');
    const prodRaw = String(get(o, 'producto') || '').trim();
    const hay = [prodRaw, get(o, 'variedad'), get(o, 'marca'), get(o, 'descripcion')].join(' ');
    const prodStd = stdProduct(hay) || (prodRaw ? prodRaw : partida ? `Partida ${partida}` : '(sin clasificar)');
    const fecha = parseDate(get(o, 'fecha'));
    return {
      fecha, mes: monthKey(fecha),
      importador: String(get(o, 'importador') || '(s/d)').trim() || '(s/d)',
      proveedor:  String(get(o, 'proveedor')  || '(s/d)').trim() || '(s/d)',
      pais:       String(get(o, 'pais')       || '(s/d)').trim() || '(s/d)',
      via:        String(get(o, 'via')        || '(s/d)').trim() || '(s/d)',
      partida, prodStd, producto: prodRaw,
      kg, cif, fob, flete, seguro,
      cifTon:    kg > 0 ? cif  / kg * 1000 : 0,
      fletePct:  fob > 0 ? flete / fob * 100 : 0,
    };
  }).filter(r => r.kg > 0 || r.cif > 0);

  return rows;
}

/* ── aggregation helpers ── */
function groupSum(rows, key, val) {
  const m = new Map();
  rows.forEach(r => m.set(r[key], (m.get(r[key]) || 0) + r[val]));
  return [...m.entries()].sort((a, b) => b[1] - a[1]);
}

function wAvgCifTon(rows) {
  const cif = rows.reduce((s, r) => s + r.cif, 0);
  const kg  = rows.reduce((s, r) => s + r.kg,  0);
  return kg > 0 ? cif / kg * 1000 : 0;
}

function hhi(rows, metric = 'cif') {
  const tot = rows.reduce((s, r) => s + r[metric], 0) || 1;
  const imp = groupSum(rows, 'importador', metric);
  return imp.reduce((s, [, v]) => s + (v / tot * 100) ** 2, 0);
}

/* ── compute all metrics ── */
function computeMetrics(rows) {
  const totalCif    = rows.reduce((s, r) => s + r.cif,    0);
  const totalFob    = rows.reduce((s, r) => s + r.fob,    0);
  const totalKg     = rows.reduce((s, r) => s + r.kg,     0);
  const totalFlete  = rows.reduce((s, r) => s + r.flete,  0);
  const totalSeguro = rows.reduce((s, r) => s + r.seguro, 0);
  const cifTon      = wAvgCifTon(rows);
  const fletePct    = totalFob > 0 ? totalFlete / totalFob * 100 : 0;
  const hhiVal      = hhi(rows, 'cif');

  const importadores = groupSum(rows, 'importador', 'cif').slice(0, 10)
    .map(([k, v]) => ({ nombre: k, cif: v, share: v / totalCif * 100 }));

  const proveedores = groupSum(rows, 'proveedor', 'cif').slice(0, 10)
    .map(([k, v]) => ({ nombre: k, cif: v, share: v / totalCif * 100 }));

  const paises = groupSum(rows, 'pais', 'kg').slice(0, 8)
    .map(([k, v]) => ({ pais: k, kg: v, share: v / totalKg * 100 }));

  // precio por producto estandarizado
  const prodMap = new Map();
  rows.filter(r => r.cifTon > 0).forEach(r => {
    const o = prodMap.get(r.prodStd) || { cif: 0, kg: 0, n: 0, min: Infinity, max: 0 };
    o.cif += r.cif; o.kg += r.kg; o.n++;
    o.min = Math.min(o.min, r.cifTon);
    o.max = Math.max(o.max, r.cifTon);
    prodMap.set(r.prodStd, o);
  });
  const precios = [...prodMap.entries()]
    .map(([k, o]) => ({ producto: k, cifTon: o.kg > 0 ? o.cif / o.kg * 1000 : 0, min: o.min, max: o.max, kg: o.kg, n: o.n }))
    .sort((a, b) => b.kg - a.kg).slice(0, 15);

  // tendencia mensual
  const meses = [...new Set(rows.filter(r => r.mes !== 's/f').map(r => r.mes))].sort();
  const tendencia = meses.map(m => {
    const rs = rows.filter(r => r.mes === m);
    const cif = rs.reduce((s, r) => s + r.cif, 0);
    const kg  = rs.reduce((s, r) => s + r.kg,  0);
    return { mes: m, cif, kg, cifTon: kg > 0 ? cif / kg * 1000 : 0 };
  });

  // flete
  const fleteUnit = totalKg > 0 ? totalFlete / totalKg * 1000 : 0;
  const fletePorPais = groupSum(rows.filter(r => r.flete > 0), 'pais', 'flete')
    .slice(0, 8).map(([pais, flete]) => {
      const sub = rows.filter(r => r.pais === pais);
      const fob = sub.reduce((s, r) => s + r.fob, 0);
      return { pais, flete, fletePct: fob > 0 ? flete / fob * 100 : 0 };
    });

  // fechas del período
  const fechas = rows.map(r => r.fecha).filter(Boolean).sort((a, b) => a - b);
  const periodoDesde = fechas[0] || null;
  const periodoHasta = fechas[fechas.length - 1] || null;

  return {
    periodo: { desde: periodoDesde, hasta: periodoHasta, meses: meses.length, registros: rows.length },
    totales: { cif: totalCif, fob: totalFob, kg: totalKg, flete: totalFlete, seguro: totalSeguro },
    ratios:  { cifTon, fletePct, fleteUnit, hhiVal },
    conteos: {
      importadores: new Set(rows.map(r => r.importador)).size,
      proveedores:  new Set(rows.map(r => r.proveedor)).size,
      paises:       new Set(rows.map(r => r.pais)).size,
    },
    importadores, proveedores, paises, precios, tendencia, fletePorPais,
  };
}

/* ── delta vs período anterior ── */
function computeDelta(curr, prev) {
  if (!prev) return null;
  const pct = (a, b) => b > 0 ? ((a - b) / b * 100).toFixed(1) : null;
  return {
    cif:     { actual: curr.totales.cif,    anterior: prev.totales.cif,    pct: pct(curr.totales.cif,    prev.totales.cif) },
    kg:      { actual: curr.totales.kg,     anterior: prev.totales.kg,     pct: pct(curr.totales.kg,     prev.totales.kg) },
    cifTon:  { actual: curr.ratios.cifTon,  anterior: prev.ratios.cifTon,  pct: pct(curr.ratios.cifTon,  prev.ratios.cifTon) },
    flete:   { actual: curr.ratios.fletePct,anterior: prev.ratios.fletePct,pct: pct(curr.ratios.fletePct,prev.ratios.fletePct) },
    importadores: { actual: curr.conteos.importadores, anterior: prev.conteos.importadores },
  };
}

/* ── alert detection ── */
function detectAlerts(metrics, delta) {
  const alerts = [];
  if (metrics.ratios.hhiVal > 2500)
    alerts.push({ nivel: '🔴 Alta', msg: `Mercado muy concentrado — HHI ${Math.round(metrics.ratios.hhiVal).toLocaleString('es-CL')}. Riesgo de dependencia.` });
  else if (metrics.ratios.hhiVal > 1500)
    alerts.push({ nivel: '🟡 Media', msg: `Concentración moderada — HHI ${Math.round(metrics.ratios.hhiVal).toLocaleString('es-CL')}.` });

  if (metrics.ratios.fletePct > 15)
    alerts.push({ nivel: '🟡 Media', msg: `Flete elevado: ${metrics.ratios.fletePct.toFixed(1)}% del FOB (umbral normal <10%).` });

  if (delta) {
    if (delta.cifTon.pct !== null && Math.abs(+delta.cifTon.pct) >= 5)
      alerts.push({ nivel: +delta.cifTon.pct > 0 ? '🔴 Alta' : '🟢 Info', msg: `Precio CIF/t ${+delta.cifTon.pct > 0 ? 'subió' : 'bajó'} ${Math.abs(+delta.cifTon.pct)}% vs período anterior.` });

    if (delta.cif.pct !== null && Math.abs(+delta.cif.pct) >= 15)
      alerts.push({ nivel: '🟡 Media', msg: `Valor CIF total ${+delta.cif.pct > 0 ? 'aumentó' : 'disminuyó'} ${Math.abs(+delta.cif.pct)}% vs período anterior.` });
  }

  // proveedor dominante (>40% CIF)
  const top = metrics.importadores[0];
  if (top && top.share > 40)
    alerts.push({ nivel: '🟡 Media', msg: `${top.nombre} concentra ${top.share.toFixed(1)}% del CIF total. Alta dependencia de un solo importador.` });

  return alerts;
}

module.exports = { parseXlsx, computeMetrics, computeDelta, detectAlerts };
