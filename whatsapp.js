'use strict';

const MES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
const fmtUSD = n => `$${Math.round(n).toLocaleString('es-CL')}`;
const fmtTon = n => `${(n/1000).toFixed(1)}t`;
const fmtPct = n => `${Number(n).toFixed(1)}%`;
const arrow  = p => p === null ? '' : (+p > 0 ? ` ▲${Math.abs(p)}%` : ` ▼${Math.abs(p)}%`);
const fmtMes = ym => { const [y,m]=ym.split('-'); return `${MES[+m-1]} ${y}`; };

function buildWhatsApp(metrics, delta, alerts, fileName) {
  const { periodo, totales, ratios, conteos, importadores, precios } = metrics;

  const lines = [];

  lines.push(`*📊 Análisis Datasur — Portland*`);
  lines.push(`_${fmtMes(periodo.desde? `${periodo.desde.getFullYear()}-${String(periodo.desde.getMonth()+1).padStart(2,'0')}` : '')} → ${fmtMes(periodo.hasta? `${periodo.hasta.getFullYear()}-${String(periodo.hasta.getMonth()+1).padStart(2,'0')}` : '')}_`);
  lines.push(`Archivo: ${fileName}`);
  lines.push('');

  // KPIs
  lines.push('*── Resumen ──*');
  lines.push(`💰 CIF total:  ${fmtUSD(totales.cif)}${delta ? arrow(delta.cif.pct) : ''}`);
  lines.push(`📦 Volumen:    ${fmtTon(totales.kg)}${delta ? arrow(delta.kg.pct) : ''}`);
  lines.push(`💲 CIF/t prom: ${fmtUSD(ratios.cifTon)}/t${delta ? arrow(delta.cifTon.pct) : ''}`);
  lines.push(`🚢 Flete %FOB: ${fmtPct(ratios.fletePct)}${delta ? arrow(delta.flete.pct) : ''}`);
  lines.push(`🏢 Importadores: ${conteos.importadores}   🌍 Países: ${conteos.paises}`);
  lines.push('');

  // Alertas
  if (alerts.length) {
    lines.push('*── Alertas ──*');
    alerts.forEach(a => lines.push(`${a.nivel}: ${a.msg}`));
    lines.push('');
  }

  // Top 3 importadores
  lines.push('*── Top importadores ──*');
  importadores.slice(0, 5).forEach((x, i) =>
    lines.push(`${i+1}. ${x.nombre.slice(0,30)}  ${fmtUSD(x.cif)} (${x.share.toFixed(1)}%)`)
  );
  lines.push('');

  // Top 5 precios
  lines.push('*── Precio CIF/t por producto ──*');
  precios.slice(0, 5).forEach(p =>
    lines.push(`• ${p.producto.slice(0,28)}: ${fmtUSD(p.cifTon)}/t`)
  );
  lines.push('');

  // Comparación
  if (delta) {
    lines.push('*── vs período anterior ──*');
    lines.push(`CIF: ${arrow(delta.cif.pct)}  |  Vol: ${arrow(delta.kg.pct)}  |  Precio: ${arrow(delta.cifTon.pct)}`);
    lines.push('');
  }

  lines.push(`_Reporte Word adjunto en tu email. Dashboard: carga el xlsx en Datasur Analytics Portland._`);

  return lines.join('\n');
}

module.exports = { buildWhatsApp };
