/**
 * Tarjetas Auxiliares ZTMO - Envío de correos con PDF (Google Apps Script)
 * La plataforma (que abre en la red de CFE) solo escribe solicitudes en Firebase (colección "correos").
 * Este script, que corre en Google cada minuto, las lee, genera el PDF y lo envía desde Gmail a un correo @cfe.mx.
 * Instalación: ejecutar UNA vez la función "instalar" y aceptar los permisos.
 */
const FB_P = 'tarjetas-auxiliares-ztmo';
const FB_K = 'AIzaSyCLqDFBb80lSX45K_mu0vA7Um37p40Wnmk';
const DB = 'https://firestore.googleapis.com/v1/projects/' + FB_P + '/databases/(default)/documents';
const VERSION = '3.3.1';
const ZONA = 'Zona de Transmisión Monterrey Oriente';
const TZ = 'America/Monterrey';
const DEPARTAMENTOS = [
  { id: 1, nombre: 'Subestaciones' }, { id: 2, nombre: 'Líneas' }, { id: 3, nombre: 'Protecciones y Medición' },
  { id: 4, nombre: 'Control' }, { id: 5, nombre: 'Comunicaciones' },
];
const reCfe_ = /^[a-z0-9._%+-]+@cfe\.mx$/i;

function fromF_(d) {
  const o = {}; const f = d.fields || {};
  for (const k in f) o[k] = f[k].integerValue !== undefined ? Number(f[k].integerValue) : (f[k].stringValue !== undefined ? f[k].stringValue : '');
  return o;
}
function fs_(url, opt) {
  const o = Object.assign({ muteHttpExceptions: true, contentType: 'application/json' }, opt || {});
  const r = UrlFetchApp.fetch(url + (url.indexOf('?') < 0 ? '?' : '&') + 'key=' + FB_K, o);
  const c = r.getResponseCode(); let j = {};
  try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) { j = {}; }
  if (c >= 300) throw new Error((j.error && j.error.message) || ('HTTP ' + c));
  return j;
}
function ahora_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function decorar_(t) {
  const d = DEPARTAMENTOS.filter((x) => x.id === t.departamento_id)[0];
  return Object.assign({}, t, { zona: ZONA, departamento: d ? d.nombre : '' });
}
function pendientes_() {
  const j = fs_(DB + ':runQuery', { method: 'post', payload: JSON.stringify({ structuredQuery: {
    from: [{ collectionId: 'correos' }], limit: 20,
    where: { fieldFilter: { field: { fieldPath: 'estado' }, op: 'EQUAL', value: { stringValue: 'pendiente' } } } } }) });
  return j.filter((x) => x.document).map((x) => Object.assign(fromF_(x.document), { _id: x.document.name.split('/').pop() }));
}
function marcar_(id, estado, detalle) {
  fs_(DB + '/correos/' + id + '?updateMask.fieldPaths=estado&updateMask.fieldPaths=detalle&updateMask.fieldPaths=procesado', {
    method: 'patch', payload: JSON.stringify({ fields: { estado: { stringValue: estado }, detalle: { stringValue: detalle || '' }, procesado: { stringValue: ahora_() } } }) });
}
function enviar_(t, c) {
  const r = pdf_(t);
  const blob = Utilities.newBlob(Utilities.base64Decode(r.base64), 'application/pdf', r.nombre);
  const cierre = c.tipo === 'cierre';
  MailApp.sendEmail({
    to: c.para,
    subject: 'Tarjeta auxiliar ' + t.color + ' ' + folioStr_(t.folio) + ' - ' + t.subestacion + (cierre ? ' - cerrada' : ''),
    body: 'Tarjeta auxiliar ' + t.color + ' No ' + folioStr_(t.folio) + '\n' +
      'Departamento: ' + t.departamento + '\nSubestación: ' + t.subestacion + '\nEquipo: ' + t.equipo + '\nLicencia No.: ' + t.licencia_no + '\n' +
      'Se concede: ' + fechaMx_(t.concede_fecha) + ' ' + t.concede_hora + ' (registró ' + (t.creada_por || '') + ')\n' +
      (t.regresa_hora ? 'Se regresa: ' + fechaMx_(t.regresa_fecha) + ' ' + t.regresa_hora + ' (cerró ' + (t.cerrada_por || '') + ')\n' : 'Estado: ' + t.estado + '\n') +
      'Comentarios: ' + (t.comentarios || '-') + '\n\nPDF adjunto.\n--\nTarjetas Auxiliares v' + VERSION,
    attachments: [blob], name: 'Tarjetas Auxiliares',
  });
}

/** Se ejecuta sola cada minuto. */
function procesar() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    pendientes_().forEach((c) => {
      try {
        if (!reCfe_.test(String(c.para))) throw new Error('Destino no permitido');
        marcar_(c._id, 'enviando', '');
        const t = decorar_(fromF_(fs_(DB + '/tarjetas/' + c.tarjeta_id)));
        enviar_(t, c);
        marcar_(c._id, 'enviado', '');
      } catch (e) {
        try { marcar_(c._id, 'error', String(e.message).slice(0, 200)); } catch (e2) { /* sin más */ }
      }
    });
  } finally { lock.releaseLock(); }
}

/** Ejecutar UNA vez: autoriza permisos y programa la revisión cada minuto. */
function instalar() {
  pendientes_();
  const cuota = MailApp.getRemainingDailyQuota();
  ScriptApp.getProjectTriggers().forEach((tr) => { if (tr.getHandlerFunction() === 'procesar') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('procesar').timeBased().everyMinutes(1).create();
  return 'Listo. Revisión cada minuto activada. Correos disponibles hoy: ' + cuota;
}

const esc_ = (s) => String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fechaMx_ = (f) => { if (!f) return ''; const p = String(f).split('-'); return p[2] + '/' + p[1] + '/' + p[0]; };
const folioStr_ = (n) => ('0000' + n).slice(-Math.max(4, String(n).length));

// Anchos de Helvetica (caracteres 32 a 126, por cada 1000 unidades)
const AW_ = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015,
  667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333,
  556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584];
const AWB_ = [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975,
  722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333,
  556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584];

function pl1_(s) {
  return String(s === null || s === undefined ? '' : s).replace(/[–—]/g, '-').replace(/[“”]/g, '"').replace(/[‘’]/g, "'").replace(/…/g, '...')
    .replace(/[^\x20-\x7E\u00A0-\u00FF]/g, '?');
}
function pw_(s, size, bold) {
  const T = bold ? AWB_ : AW_; let w = 0;
  for (const ch of String(s)) {
    const c = ch.normalize('NFD').charCodeAt(0);
    w += (c >= 32 && c <= 126 ? T[c - 32] : 556);
  }
  return w * size / 1000;
}
const pe_ = (s) => pl1_(s).replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
function pfit_(s, size, bold, max) {
  s = pl1_(s);
  if (pw_(s, size, bold) <= max) return s;
  while (s.length > 1 && pw_(s + '...', size, bold) > max) s = s.slice(0, -1);
  return s + '...';
}
function pwrap_(s, size, max, nl) {
  const words = pl1_(s).split(/\s+/).filter(Boolean); const out = []; let cur = '';
  words.forEach((wd) => {
    const test = cur ? cur + ' ' + wd : wd;
    if (pw_(test, size, false) <= max) cur = test; else { if (cur) out.push(cur); cur = wd; }
  });
  if (cur) out.push(cur);
  const r = out.slice(0, nl);
  if (out.length > nl) r[nl - 1] = r[nl - 1] + ' ...';
  return r.map((l) => pfit_(l, size, false, max));
}

function pdfBytes_(t) {
  const W = 255, H = 552, M = 14, INK = '0.102 0.102 0.078';
  const roja = t.color === 'roja';
  const bg = roja ? '0.933 0.231 0.208' : '0.969 0.847 0.184';
  const o = [];
  const n = (v) => Math.round(v * 100) / 100;
  const Y = (y) => n(H - y);
  const txt = (s, x, ytop, size, bold, align, width) => {
    const str = pl1_(s); const w = pw_(str, size, bold);
    let px = x;
    if (align === 'center') px = x + (width - w) / 2; else if (align === 'right') px = x + width - w;
    o.push('BT /' + (bold ? 'F2' : 'F1') + ' ' + size + ' Tf ' + INK + ' rg ' + n(px) + ' ' + n(H - ytop - size * 0.82) + ' Td (' + pe_(str) + ') Tj ET');
  };
  const line = (x1, y1, x2, y2, lw) => o.push(INK + ' RG ' + lw + ' w ' + n(x1) + ' ' + Y(y1) + ' m ' + n(x2) + ' ' + Y(y2) + ' l S');
  const rect = (x, y, w, h, lw) => o.push(INK + ' RG ' + lw + ' w ' + n(x) + ' ' + Y(y + h) + ' ' + n(w) + ' ' + n(h) + ' re S');
  const vtxt = (s, cx, cy, size) => {
    const w = pw_(s, size, true);
    o.push('BT /F2 ' + size + ' Tf ' + INK + ' rg 0 1 -1 0 ' + n(cx + size * 0.35) + ' ' + n(H - cy - w / 2) + ' Tm (' + pe_(s) + ') Tj ET');
  };
  const campo = (label, val, x, y, w, alto, size) => {
    txt(String(label).toUpperCase(), x, y, 6.8, true);
    txt(pfit_(val, size, false, w), x, y + 8.5, size, false);
    line(x, y + alto, x + w, y + alto, 0.7);
    return y + alto + 4;
  };
  const seccion = (tit, d, y) => {
    const w = W - 2 * M, alto = 104;
    rect(M, y, w, alto, 1); rect(M, y, 16, alto, 1);
    vtxt(tit, M + 8, y + alto / 2, 8.5);
    const cx = M + 22, cw = w - 28; let cy = y + 6;
    cy = campo('Concedió', d.c, cx, cy, cw, 24, 10.5);
    cy = campo('Ejecutó', d.e, cx, cy, cw, 24, 10.5);
    const m2 = (cw - 8) / 2;
    campo('Fecha', fechaMx_(d.f), cx, cy, m2, 24, 10.5);
    campo('Hora', d.h, cx + m2 + 8, cy, m2, 24, 10.5);
    return y + alto + 8;
  };

  o.push(bg + ' rg 0 0 ' + W + ' ' + H + ' re f');
  rect(6, 6, W - 12, H - 12, 1.2);
  const w = W - 2 * M;
  let y = 16;
  txt(String(t.zona).toUpperCase(), M, y, 8, true, 'center', w);
  y += 14; txt(roja ? 'TRABAJO EN MUERTO' : 'TRABAJO EN VIVO', M, y, 15, true, 'center', w);
  y += 20; txt(roja ? 'TARJETA ROJA · NO OPERE ESTE EQUIPO' : 'TARJETA AMARILLA', M, y, 7.5, false, 'center', w);
  y += 16; line(M, y, W - M, y, 1.4); y += 4;
  txt('Tarjeta Auxiliar', M, y + 4, 11, false);
  txt('No ' + folioStr_(t.folio), M, y, 18, true, 'right', w);
  y += 28; line(M, y, W - M, y, 1.4); y += 8;
  y = campo('Licencia No.', t.licencia_no, M, y, w, 26, 12);
  y = campo('RIM', t.rim || '', M, y, w, 24, 10.5);
  y = campo('Departamento', t.departamento, M, y, w, 24, 10.5);
  y = campo('Subestación', t.subestacion, M, y, w, 26, 10.5);
  y = campo('Equipo', t.equipo, M, y, w, 36, 10.5);
  y += 4;
  y = seccion('SE CONCEDE', { c: t.concede_concedio, e: t.concede_ejecuto, f: t.concede_fecha, h: t.concede_hora }, y);
  y = seccion('SE REGRESA', { c: t.regresa_concedio, e: t.regresa_ejecuto, f: t.regresa_fecha, h: t.regresa_hora }, y);
  txt('COMENTARIOS', M, y, 8, true);
  const cy0 = y + 11;
  const com = pwrap_(t.comentarios, 8.5, w, 3);
  for (let i = 0; i < 3; i++) {
    if (com[i]) txt(com[i], M, cy0 + i * 12, 8.5, false);
    line(M, cy0 + i * 12 + 11, W - M, cy0 + i * 12 + 11, 0.5);
  }
  const estado = t.estado === 'abierta' ? 'LICENCIA ABIERTA' : t.estado === 'cerrada' ? 'LICENCIA CERRADA' : 'CANCELADA';
  txt(estado, M, H - 24, 8, true, 'center', w);
  txt('Generada el ' + Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'), M, H - 15, 6, false, 'center', w);

  const content = o.join('\n');
  const objs = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' + W + ' ' + H + '] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> /Contents 4 0 R >>',
    '<< /Length ' + content.length + ' >>\nstream\n' + content + '\nendstream',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>',
  ];
  let pdf = '%PDF-1.4\n'; const off = [];
  objs.forEach((b, i) => { off.push(pdf.length); pdf += (i + 1) + ' 0 obj\n' + b + '\nendobj\n'; });
  const xref = pdf.length;
  pdf += 'xref\n0 ' + (objs.length + 1) + '\n0000000000 65535 f \n' +
    off.map((v) => ('0000000000' + v).slice(-10) + ' 00000 n \n').join('') +
    'trailer\n<< /Size ' + (objs.length + 1) + ' /Root 1 0 R /Info << /Title (Tarjeta Auxiliar) >> >>\nstartxref\n' + xref + '\n%%EOF';
  const bytes = [];
  for (let i = 0; i < pdf.length; i++) { const k = pdf.charCodeAt(i) & 255; bytes.push(k > 127 ? k - 256 : k); }
  return bytes;
}

function pdf_(t) {
  const nombre = 'Tarjeta-' + t.color + '-' + folioStr_(t.folio) + '.pdf';
  return { nombre: nombre, base64: Utilities.base64Encode(pdfBytes_(t)) };
}
