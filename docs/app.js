/* Control presupuestario – infraestructura de la página: almacenamiento, cargas, utilidades de interfaz.
 * Las vistas están en views.js. Todo el texto que viene de archivos o de la base se inserta como texto. */
'use strict';

// ───────────────────────── utilidades de interfaz ─────────────────────────
const $ = (sel, el = document) => el.querySelector(sel);
function h(tag, attrs, ...kids) {
  const el = document.createElement(tag);
  if (attrs) for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined || v === null || v === false) continue;
    if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
    else if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k === 'value') el.value = v;
    else if (k === 'checked' || k === 'disabled' || k === 'selected') el[k] = !!v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  kids.flat(Infinity).forEach((k) => { if (k === null || k === undefined || k === false) return; el.append(k instanceof Node ? k : document.createTextNode(String(k))); });
  return el;
}
const fmt = (n) => (n === null || n === undefined || n === '' || isNaN(n) ? '' : Math.round(Number(n)).toLocaleString('es-CL'));
const fmtP = (n) => (n === null || n === undefined || isNaN(n) ? '' : '$ ' + fmt(n));
const fdate = (iso) => (iso ? iso.slice(8, 10) + '-' + iso.slice(5, 7) + '-' + iso.slice(0, 4) : '');
const hoyISO = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const ahora = () => { const d = new Date(); return hoyISO() + ' ' + String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0') + ':' + String(d.getSeconds()).padStart(2, '0'); };
const tipoDoc = (t) => Core.TIPOS_DOC[t] || ('Tipo ' + t);
const badge = (txt, kind) => h('span', { class: 'badge ' + (kind || badgeKind(txt)) }, txt);
function badgeKind(t) {
  t = String(t || '');
  if (/^(Pagada|Facturada|Confirmado|Exacta única|Clasificado|Sí|activa)/.test(t)) return 'ok';
  if (/Parcial|Automático|Pendiente|alternativas|aproximad|abiertas|Varias/.test(t)) return 'warn';
  if (/Diferencia|Revisar|Sin RUT|Sin clasificar|SIN CLASIFICAR|Sin registro|Sin OC candidata|Sin factura/.test(t)) return 'bad';
  if (/Anulada|Nula|No –|excluid|Banco|reemplazada|anulada/i.test(t)) return 'mute';
  return '';
}
function toast(msg, kind) {
  const t = h('div', { class: 'toast ' + (kind || ''), role: 'status' }, msg);
  $('#toasts').append(t);
  setTimeout(() => t.remove(), kind === 'bad' ? 9000 : 4500);
}

// diálogo propio (alert/confirm no funcionan en la página)
function modal(title, body, actions, opts = {}) {
  const back = h('div', { class: 'modal-back' });
  let cerrado = false;
  const close = () => { if (cerrado) return; cerrado = true; back.remove(); document.removeEventListener('keydown', onKey); if (opts.onClose) opts.onClose(); };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  const box = h('div', { class: 'modal' + (opts.wide ? ' wide' : ''), role: 'dialog', 'aria-modal': 'true', 'aria-label': title },
    h('div', { class: 'modal-head' }, h('h2', null, title), h('button', { class: 'icon', 'aria-label': 'Cerrar', onclick: close }, '×')),
    h('div', { class: 'modal-body' }, body),
    h('div', { class: 'modal-foot' }, (actions || []).map((a) => h('button', { class: a.primary ? 'primary' : a.danger ? 'danger' : '', disabled: a.disabled, onclick: async (e) => { const b = e.currentTarget; b.disabled = true; try { const r = await a.onClick(close); if (r !== false) close(); } catch (err) { console.error(err); toast('Error: ' + (err.message || err), 'bad'); } finally { b.disabled = false; } } }, a.label)).concat([h('button', { onclick: close }, opts.cancel || 'Cancelar')])));
  back.append(box);
  back.addEventListener('mousedown', (e) => { if (e.target === back) close(); });
  document.body.append(back);
  setTimeout(() => { const f = box.querySelector('input,select,textarea,button.primary'); if (f) f.focus(); }, 30);
  return close;
}
function confirmar(title, texto, okLabel = 'Confirmar', danger) {
  return new Promise((res) => {
    let ok = false;
    modal(title, Array.isArray(texto) || texto instanceof Node ? texto : h('p', null, texto), [{ label: okLabel, primary: !danger, danger, onClick: () => { ok = true; } }], { onClose: () => res(ok) });
  });
}

// ───────────────────────── estado ─────────────────────────
const EDIT_TIPOS = ['prov', 'aux', 'prod', 'fact', 'assoc', 'cuentas', 'reglas', 'manual', 'linea', 'ocman'];
const S = {
  db: null, user: null, uid: '', assets: null, downloads: null, sample: null, persist: false, puedeEditar: true,
  imports: [], datos: {}, edits: { prov: {}, aux: {}, prod: {}, fact: {}, assoc: {}, cuentas: {}, reglas: {}, manual: {}, linea: {}, ocman: {}, cfg: {} },
  log: [], M: null, route: 'inicio', tab: {}, f: {}, nombres: {}, cargando: true,
};
function rebuild() {
  const imps = S.imports.filter((i) => i.estado === 'activa' && S.datos[i.id]).map((i) => Object.assign({}, i, { data: S.datos[i.id] }));
  S.M = Core.buildModel(imps, S.edits);
}

// ───────────────────────── almacenamiento (db) ─────────────────────────
function hashStr(t) { let x = 2166136261; for (let i = 0; i < t.length; i++) { x ^= t.charCodeAt(i); x = Math.imul(x, 16777619); } return (x >>> 0).toString(36); }
function docId(k) {
  let e = String(k).replace(/[^A-Za-z0-9_\-]/g, (c) => '~' + c.charCodeAt(0).toString(16));
  if (e.length > 140) e = e.slice(0, 100) + '~' + hashStr(String(k));
  return e || '~0';
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function conReintento(fn) {
  for (let i = 0; ; i++) {
    try { return await fn(); } catch (e) {
      if ((e && (e.code === 'resource_exhausted' || e.code === 'unavailable')) && i < 6) { await sleep(800 * (i + 1) + Math.random() * 400); continue; }
      throw e;
    }
  }
}
async function dbSet(path, data) { if (!S.persist) return; await conReintento(() => S.db.doc(path).set(data)); }
async function dbDel(path) { if (!S.persist) return; await conReintento(() => S.db.doc(path).delete()); }
async function cargarColeccion(col) {
  const out = [];
  let last = '';
  for (;;) {
    const snap = await conReintento(() => S.db.collection(col).where('k', '>', last).orderBy('k').limit(500).get());
    snap.docs.forEach((d) => out.push(d.data()));
    if (snap.size < 500) break;
    last = snap.docs[snap.docs.length - 1].data().k;
  }
  return out;
}
async function enParalelo(items, fn, n = 3, onProg) {
  let i = 0, hechos = 0;
  const work = async () => { while (i < items.length) { const it = items[i++]; await fn(it); hechos++; if (onProg) onProg(hechos, items.length); } };
  await Promise.all(Array.from({ length: Math.min(n, items.length) }, work));
}

/** Guarda ediciones (una o varias) y registra el cambio en el historial. */
async function guardarEdits(tipo, cambios, log) {
  // cambios: [{key, value|null}]
  const prev = cambios.map((c) => S.edits[tipo][c.key]);
  cambios.forEach((c) => { if (c.value === null) delete S.edits[tipo][c.key]; else S.edits[tipo][c.key] = c.value; });
  rebuild(); render();
  try {
    const prog = cambios.length > 20 ? progreso('Guardando ' + cambios.length + ' cambios…') : null;
    await enParalelo(cambios, (c) => (c.value === null ? dbDel(`e_${tipo}/${docId(c.key)}`) : dbSet(`e_${tipo}/${docId(c.key)}`, { k: String(c.key), v: c.value, t: ahora(), u: S.uid })), 3, prog && prog.set);
    if (prog) prog.done();
    if (log) await registrar(log);
  } catch (e) {
    console.error(e);
    cambios.forEach((c, i) => { if (prev[i] === undefined) delete S.edits[tipo][c.key]; else S.edits[tipo][c.key] = prev[i]; });
    rebuild(); render();
    toast(errorTexto(e, 'No se pudo guardar el cambio'), 'bad');
    throw e;
  }
}
async function guardarCfg(cfg, log) {
  const prev = S.edits.cfg;
  S.edits.cfg = cfg; rebuild(); render();
  try { await dbSet('e_cfg/main', { k: 'main', v: cfg, t: ahora(), u: S.uid }); if (log) await registrar(log); }
  catch (e) { S.edits.cfg = prev; rebuild(); render(); toast(errorTexto(e, 'No se pudo guardar'), 'bad'); }
}
async function registrar(e) {
  const entry = Object.assign({ t: ahora(), u: S.uid }, e);
  const k = entry.t.replace(/[^0-9]/g, '') + '-' + Math.random().toString(36).slice(2, 7);
  entry.k = k;
  S.log.unshift(entry);
  try { await dbSet('log/' + k, entry); } catch (err) { console.error(err); }
}
function errorTexto(e, base) {
  if (!e) return base;
  if (e.code === 'quota_exceeded') return base + ': se alcanzó el límite de almacenamiento de la página (' + e.message + ').';
  if (e.code === 'invalid_argument') return base + ': no tiene permiso de edición o el dato es inválido.';
  return base + ': ' + (e.message || e.code || e);
}
function progreso(titulo) {
  const bar = h('div', { class: 'bar' }, h('i', { style: { width: '0%' } }));
  const txt = h('p', null, titulo);
  const back = h('div', { class: 'modal-back' }, h('div', { class: 'modal small' }, h('div', { class: 'modal-body' }, txt, bar)));
  document.body.append(back);
  return { set: (a, b) => { bar.firstChild.style.width = Math.round((a / b) * 100) + '%'; txt.textContent = titulo + ' ' + a + ' de ' + b; }, done: () => back.remove(), text: (t) => (txt.textContent = t) };
}

async function nombreUsuario(id) {
  if (!id) return '';
  if (S.nombres[id] !== undefined) return S.nombres[id];
  try { const ps = S.user && S.user.profiles ? await S.user.profiles([id]) : {}; S.nombres[id] = (ps[id] && ps[id].name) || 'Usuario'; } catch (e) { S.nombres[id] = 'Usuario'; }
  return S.nombres[id];
}
async function resolverNombres(ids) {
  const faltan = [...new Set(ids.filter((i) => i && S.nombres[i] === undefined))];
  if (!faltan.length || !S.user || !S.user.profiles) return;
  try { const ps = await S.user.profiles(faltan); faltan.forEach((i) => (S.nombres[i] = (ps[i] && ps[i].name) || 'Usuario')); } catch (e) { faltan.forEach((i) => (S.nombres[i] = 'Usuario')); }
}

// ───────────────────────── arranque ─────────────────────────
async function iniciar() {
  render();
  const timer = setTimeout(() => { if (S.cargando) { S.avisoCarga = 'La base de datos aún no responde. Si persiste, recargue la página.'; render(); } }, 12000);
  let db = null;
  try { db = window.claude && window.claude.use ? await window.claude.use('db') : null; } catch (e) { db = null; }
  S.db = db; S.persist = !!db;
  try {
    const [user, assets, downloads, sample] = await Promise.all(['user', 'assets', 'downloads', 'sample'].map((n) => (window.claude && window.claude.use ? window.claude.use(n).catch(() => null) : null)));
    S.user = user; S.assets = assets; S.downloads = downloads; S.sample = sample;
    if (user) { S.uid = (await user.id().catch(() => '')) || ''; const ce = await (user.canEdit ? user.canEdit().catch(() => null) : null); if (ce === false) S.puedeEditar = false; }
  } catch (e) { console.warn(e); }
  if (db) {
    try {
      const imps = await cargarColeccion('imports');
      S.imports = imps.map((x) => x.v || x).sort((a, b) => (a.fecha < b.fecha ? -1 : 1));
      for (const t of EDIT_TIPOS) (await cargarColeccion('e_' + t)).forEach((d) => (S.edits[t][d.k] = d.v));
      const cfg = await S.db.doc('e_cfg/main').get();
      if (cfg.exists) S.edits.cfg = cfg.data().v || {};
      S.log = (await cargarColeccion('log')).sort((a, b) => (a.k < b.k ? 1 : -1));
      for (const imp of S.imports.filter((i) => i.estado === 'activa')) await cargarDatosImport(imp);
      await asegurarBases();
    } catch (e) { console.error(e); S.avisoCarga = errorTexto(e, 'No se pudieron leer los datos guardados'); }
  }
  clearTimeout(timer);
  S.cargando = false;
  rebuild();
  render();
}
async function cargarDatosImport(imp) {
  if (S.datos[imp.id]) return S.datos[imp.id];
  const snap = await conReintento(() => S.db.collection('chunks').where('imp', '==', imp.id).get());
  const parts = snap.docs.map((d) => d.data()).sort((a, b) => a.n - b.n);
  if (parts.length !== imp.nChunks) throw new Error(`La carga "${imp.archivo}" está incompleta (${parts.length} de ${imp.nChunks} partes).`);
  S.datos[imp.id] = JSON.parse(parts.map((p) => p.s).join(''), (k, v) => (typeof v === 'string' ? Core.fixTexto(v) : v));
  return S.datos[imp.id];
}

// ───────────────────────── importación de archivos ─────────────────────────
async function sha256(buf) {
  try { const d = await crypto.subtle.digest('SHA-256', buf); return [...new Uint8Array(d)].map((b) => b.toString(16).padStart(2, '0')).join(''); }
  catch (e) { return 'x' + hashStr(String(buf.byteLength)); }
}
function b64(buf) { let s = ''; const a = new Uint8Array(buf); for (let i = 0; i < a.length; i += 0x8000) s += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000)); return btoa(s); }
function unb64(t) { const s = atob(t); const a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return a; }

/** Lector de PDF (pdf.js) cargado solo cuando se sube un PDF. Devuelve el texto renglón por renglón. */
function cargarScript(src) { return new Promise((ok, mal) => { if (document.querySelector(`script[src="${src}"]`)) return ok(); const sc = document.createElement('script'); sc.src = src; sc.onload = ok; sc.onerror = () => mal(new Error('No se pudo cargar ' + src)); document.head.append(sc); }); }
async function pdfLineas(buf) {
  if (!window.pdfjsLib) { await cargarScript('lib/pdf.min.js'); await cargarScript('lib/pdf.worker.min.js'); }
  const lib = window.pdfjsLib;
  if (!lib) throw new Error('El lector de PDF no se cargó. Recargue la página.');
  const doc = await lib.getDocument({ data: new Uint8Array(buf.slice(0)), isEvalSupported: false }).promise;
  const out = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const pg = await doc.getPage(n);
    const tc = await pg.getTextContent();
    const its = tc.items.filter((it) => it.str && it.str.trim()).map((it) => ({ x: it.transform[4], y: it.transform[5], t: it.str.trim() })).sort((a, b) => b.y - a.y || a.x - b.x);
    const grupos = [];
    its.forEach((it) => { const g = grupos[grupos.length - 1]; if (g && Math.abs(g.y - it.y) <= 3) g.its.push(it); else grupos.push({ y: it.y, its: [it] }); });
    grupos.forEach((g) => out.push(g.its.sort((a, b) => a.x - b.x).map((i) => i.t).join(' ')));
  }
  // PDF "impreso" desde el navegador: las letras vienen dibujadas y no hay texto. Se lee como imagen.
  if (out.join('').replace(/\s/g, '').length < 40) return pdfLineasOCR(doc);
  return out;
}
/** Limpia la imagen para leerla: deja solo trazos del tamaño de una letra (quita bordes de tabla e íconos). */
function limpiarParaOCR(img, k) {
  const { width: W, height: H, data } = img, N = W * H;
  const gris = new Uint8Array(N);
  for (let i = 0; i < N; i++) gris[i] = (data[4 * i] * 0.3 + data[4 * i + 1] * 0.59 + data[4 * i + 2] * 0.11) | 0;
  // 1) bordes de tabla: trazos rectos largos (horizontales o verticales) se borran antes, para que no arrastren letras pegadas
  const L = Math.round(60 * k), linea = new Uint8Array(N);
  for (let y = 0; y < H; y++) { let a = -1; for (let x = 0; x <= W; x++) { const osc = x < W && gris[y * W + x] < 200; if (osc && a < 0) a = x; if (!osc && a >= 0) { if (x - a >= L) for (let t = a; t < x; t++) linea[y * W + t] = 1; a = -1; } } }
  for (let x = 0; x < W; x++) { let a = -1; for (let y = 0; y <= H; y++) { const osc = y < H && gris[y * W + x] < 200; if (osc && a < 0) a = y; if (!osc && a >= 0) { if (y - a >= L) for (let t = a; t < y; t++) linea[t * W + x] = 1; a = -1; } } }
  for (let i = 0; i < N; i++) if (linea[i]) gris[i] = 255;
  // 2) manchas que no son letras (íconos, restos de bordes): se borran
  const lab = new Int32Array(N), par = [0], x0 = [0], x1 = [0], y0 = [0], y1 = [0];
  const raiz = (a) => { while (par[a] !== a) { par[a] = par[par[a]]; a = par[a]; } return a; };
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
    const i = y * W + x; if (gris[i] >= 200) continue;
    const vec = [x > 0 ? lab[i - 1] : 0, y > 0 ? lab[i - W] : 0, y > 0 && x > 0 ? lab[i - W - 1] : 0, y > 0 && x < W - 1 ? lab[i - W + 1] : 0].filter(Boolean);
    if (!vec.length) { const n = par.length; par.push(n); x0.push(x); x1.push(x); y0.push(y); y1.push(y); lab[i] = n; continue; }
    let r = raiz(vec[0]); vec.forEach((v) => { const rv = raiz(v); if (rv !== r) { if (rv < r) { par[r] = rv; r = rv; } else par[rv] = r; } });
    lab[i] = r;
  }
  for (let n = par.length - 1; n > 0; n--) { const r = raiz(n); if (r !== n) { x0[r] = Math.min(x0[r], x0[n]); x1[r] = Math.max(x1[r], x1[n]); y0[r] = Math.min(y0[r], y0[n]); y1[r] = Math.max(y1[r], y1[n]); } }
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
    const i = y * W + x; if (!lab[i]) { data[4 * i] = data[4 * i + 1] = data[4 * i + 2] = 255; continue; }
    const r = raiz(lab[i]); lab[i] = r;
    const ok = (y1[r] - y0[r]) <= 45 * k && (x1[r] - x0[r]) <= 120 * k;
    const v = ok ? gris[i] : 255; data[4 * i] = data[4 * i + 1] = data[4 * i + 2] = v;
  }
  return img;
}
async function pdfLineasOCR(doc) {
  if (!window.Tesseract) await cargarScript('lib/tesseract/tesseract.min.js');
  if (!window.Tesseract) throw new Error('El lector de imágenes no se cargó. Recargue la página.');
  const w = await window.Tesseract.createWorker('spa', 1, { workerPath: new URL('lib/tesseract/worker.min.js', location.href).href, corePath: new URL('lib/tesseract/', location.href).href, langPath: new URL('lib/tesseract/', location.href).href, gzip: true });
  try {
    // varios intentos: si un intento no deja ninguna boleta legible, se prueba con otra resolución o modo de lectura
    const INTENTOS = [{ dpi: 300, psm: '6', limpiar: true }, { dpi: 400, psm: '6', limpiar: true }, { dpi: 300, psm: '4', limpiar: true }, { dpi: 300, psm: '6', limpiar: false }];
    const fila = /\d{2}-\d{2}-\d{4}.*\d{1,2}\.?\d{3}\.?\d{3}-[\dkK].*\d{1,3}(\.\d{3})*\s+\d{1,3}(\.\d{3})*\s+\d{1,3}(\.\d{3})*\s*$/;
    let mejor = null;
    for (const it of INTENTOS) {
      await w.setParameters({ preserve_interword_spaces: '1', tessedit_pageseg_mode: it.psm });
      const out = ['[OCR]'];
      for (let n = 1; n <= doc.numPages; n++) {
        const pg = await doc.getPage(n);
        const vp = pg.getViewport({ scale: it.dpi / 72 });
        const cv = document.createElement('canvas'); cv.width = Math.ceil(vp.width); cv.height = Math.ceil(vp.height);
        const cx = cv.getContext('2d', { willReadFrequently: true }); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height);
        await pg.render({ canvasContext: cx, viewport: vp }).promise;
        if (it.limpiar) cx.putImageData(limpiarParaOCR(cx.getImageData(0, 0, cv.width, cv.height), it.dpi / 300), 0, 0);
        const r = await w.recognize(cv);
        r.data.text.split('\n').map((l) => l.replace(/[|\[\]{}()—–_€£$¢]+/g, ' ').replace(/\s+/g, ' ').trim()).filter(Boolean).forEach((l) => out.push(l));
      }
      const nFilas = out.filter((l) => fila.test(l) && !/TOTAL/i.test(l)).length;
      if (!mejor || nFilas > mejor.n) mejor = { n: nFilas, out };
      if (nFilas > 0) break;
    }
    return mejor.out;
  } finally { await w.terminate(); }
}
/** Analiza un archivo sin guardarlo: devuelve lo detectado + comparación con lo ya cargado. */
async function analizarArchivo(file, opts) {
  const buf = await file.arrayBuffer();
  const hash = await sha256(buf);
  const esPdf = /\.pdf$/i.test(file.name) || String.fromCharCode.apply(null, new Uint8Array(buf.slice(0, 5))) === '%PDF-';
  const parsed = esPdf ? Core.readBHPdf(await pdfLineas(buf), file.name, opts || {}) : Core.readFile(XLSX, buf, file.name, opts || {});
  const previa = S.imports.find((i) => i.hash === hash && i.estado === 'activa');
  const M = S.M;
  const comp = { ocNuevas: 0, ocCambian: 0, ocIguales: 0, factNuevas: 0, factIguales: 0, factCambian: 0, factOtroLibro: [], pagos: 0 };
  if (parsed.oc) parsed.oc.ocs.forEach((o) => { const e = M.ocs[o.num]; if (!e) comp.ocNuevas++; else if (e.total !== o.total || e.estado !== o.estado || e.lineas.length !== o.lineas.length) comp.ocCambian++; else comp.ocIguales++; });
  parsed.lc.forEach((l) => l.recs.forEach((f) => { const e = M.facts[f.key]; if (!e) comp.factNuevas++; else if (e.periodo !== l.periodo) comp.factOtroLibro.push(f); else if (e.total !== f.total) comp.factCambian++; else comp.factIguales++; }));
  (parsed.bh || []).forEach((f) => { const e = M.facts[f.key]; if (!e) comp.factNuevas++; else if (e.total !== f.total) comp.factCambian++; else comp.factIguales++; });
  if (parsed.pagos) { comp.pagos = parsed.pagos.length; comp.basePagos = Core.consolidarPagos(baseInicial('pagos'), parsed.pagos); }
  if ((parsed.productos || []).length || (parsed.cuentasProductos || []).length) comp.baseProd = Core.consolidarProductos(baseInicial('productos'), parsed, false);
  return { file, buf, hash, parsed, previa, comp };
}

/** Guarda una carga: metadatos + datos en partes + archivo original. */
async function guardarCarga(an, reemplazaId) {
  const p = an.parsed;
  const id = 'imp' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  if (an.soloPlan) { // solo estructura: plan Fijo/Variable, cuentas, equivalencias (no documentos)
    p.oc = null; p.lc = []; p.bh = null; p.pagos = null; p.banco = [];
    p.tipos = p.tipos.filter((t) => ['plan', 'productos', 'auxiliares'].includes(t));
  }
  const data = { oc: p.oc, lc: p.lc, bh: p.bh, pagos: p.pagos, banco: p.banco, productos: p.productos, cuentasProductos: p.cuentasProductos, auxiliares: p.auxiliares, equivalencias: p.equivalencias, plan: p.plan, planCuentas: p.planCuentas };
  const json = JSON.stringify(data);
  const TAM = 180000;
  const piezas = [];
  for (let i = 0; i < json.length; i += TAM) piezas.push(json.slice(i, i + TAM));
  const periodos = [...new Set([].concat(p.lc.map((l) => l.periodo), p.oc ? [p.oc.desde && p.oc.desde.slice(0, 7), p.oc.hasta && p.oc.hasta.slice(0, 7)] : [], (p.bh || []).map((b) => b.mesSugerido || (b.split[0] && b.split[0].mes))).filter(Boolean))].sort();
  const meta = {
    id, archivo: an.file.name, tam: an.buf.byteLength, hash: an.hash, fecha: new Date().toISOString(), u: S.uid, estado: 'activa', tipos: p.tipos, hojas: p.hojas, periodos,
    resumen: { oc: p.oc ? p.oc.ocs.length : 0, lc: p.lc.reduce((t, l) => t + l.recs.length, 0), bh: (p.bh || []).length, pagos: p.pagos ? p.pagos.length : 0, productos: (p.productos || p.cuentasProductos || []).length, auxiliares: (p.auxiliares || []).length },
    avisos: p.warnings.slice(0, 200), nChunks: piezas.length, reemplazaA: reemplazaId || null, asset: null,
  };
  const prog = progreso('Guardando la carga…');
  try {
    if (S.persist) {
      if (S.assets) {
        try { prog.text('Guardando el archivo original…'); const r = await S.assets.upload(new Blob([b64(an.buf)], { type: 'text/plain' })); meta.asset = r.id; }
        catch (e) { console.warn('original no guardado', e); meta.avisos.unshift('El archivo original no se pudo guardar: ' + (e.message || e.code)); }
      }
      await enParalelo(piezas.map((s, n) => ({ s, n })), (x) => dbSet(`chunks/${id}-${x.n}`, { k: id + '-' + String(x.n).padStart(4, '0'), imp: id, n: x.n, s: x.s }), 2, prog.set);
      await dbSet('imports/' + id, { k: id, v: meta });
    }
    S.datos[id] = data;
    S.imports.push(meta);
    if (reemplazaId) await cambiarEstadoCarga(reemplazaId, 'reemplazada', true);
    const rb = await actualizarBases(an, meta, data);
    if (rb.productos) toast(`Maestro: ${rb.productos.nuevos.length} códigos nuevos agregados; ${rb.productos.cambios.length} con otra cuenta ${an.actualizarCuentas ? 'actualizados' : '(se mantuvo la cuenta registrada)'}.`, 'ok');
    if (rb.pagos) toast(`Pagos: ${rb.pagos.agregados} nuevos, ${rb.pagos.actualizados} actualizan su estado, ${rb.pagos.conservados} se conservan del registro anterior.`, 'ok');
    // asociaciones manuales que traía el informe anterior (columna "Nº OC manual")
    const nuevas = [];
    p.lc.forEach((l) => l.recs.forEach((f) => {
      if (!f.ocManual) return;
      f.ocManual.split(/\s*[\/,;]\s*/).filter(Boolean).forEach((oc, i, arr) => {
        const aid = 'inf-' + f.key + '-' + oc;
        if (S.edits.assoc[aid] || Object.values(S.edits.assoc).some((a) => a.fact === f.key && a.oc === oc && !a.anulada)) return;
        const neto = (f.neto + f.exento) * Core.signo(f.tipo);
        nuevas.push({ key: aid, value: { id: aid, fact: f.key, oc, monto: arr.length === 1 ? neto : Math.round(neto / arr.length), origen: 'Manual (informe anterior)', t: ahora(), u: S.uid } });
      });
    }));
    prog.done();
    if (nuevas.length) await guardarEdits('assoc', nuevas, { mod: 'Conciliación', acc: 'Importa asociaciones manuales del informe', clave: an.file.name, despues: nuevas.length + ' asociaciones' });
    await registrar({ mod: 'Cargas', acc: reemplazaId ? 'Reemplaza carga' : 'Nueva carga', clave: an.file.name, despues: JSON.stringify(meta.resumen) });
    rebuild(); render();
    toast('Carga guardada: ' + an.file.name, 'ok');
  } catch (e) {
    prog.done();
    console.error(e);
    toast(errorTexto(e, 'No se pudo guardar la carga'), 'bad');
  }
}
// ───────────────────────── bases acumuladas ─────────────────────────
// El maestro de servicios y la hoja de pagos se acumulan en una "base" propia: borrar o reemplazar archivos no cambia lo ya registrado.
const BASE_FECHA = '2000-01-01T00:00:00.000Z';
const datosBase = (tipo) => { const b = S.imports.find((i) => i.id === 'base-' + tipo); return b && S.datos[b.id] ? (tipo === 'pagos' ? S.datos[b.id].pagos : S.datos[b.id].productos) || [] : null; };
/** Base de partida: la guardada o, si aún no existe, la que resulta de las cargas activas (sin la que se excluye). */
function baseInicial(tipo, excluirId) {
  const b = datosBase(tipo);
  if (b) return b;
  const acts = S.imports.filter((i) => i.estado === 'activa' && !i.base && i.id !== excluirId && S.datos[i.id]).sort((a, c) => (a.fecha < c.fecha ? -1 : 1));
  if (tipo === 'productos') { const m = {}; acts.forEach((i) => Core.mergeProductosDe(m, S.datos[i.id])); return Object.values(m); }
  const m = {}; acts.forEach((i) => (S.datos[i.id].pagos || []).forEach((p) => (m[p.key] = p))); return Object.values(m);
}
async function guardarBase(tipo, lista, ultimo) {
  const id = 'base-' + tipo;
  const data = tipo === 'pagos' ? { pagos: lista } : { productos: lista };
  const json = JSON.stringify(data);
  const TAM = 180000, piezas = [];
  for (let i = 0; i < json.length; i += TAM) piezas.push(json.slice(i, i + TAM));
  const prev = S.imports.find((i) => i.id === id);
  const meta = { id, base: tipo, archivo: tipo === 'pagos' ? 'Base acumulada de pagos' : 'Base acumulada del maestro de servicios', fecha: BASE_FECHA, u: S.uid, estado: 'activa', tipos: [tipo], periodos: [],
    resumen: tipo === 'pagos' ? { pagos: lista.length } : { productos: lista.length }, nChunks: piezas.length, avisos: [], ultimoArchivo: ultimo ? ultimo.archivo : (prev && prev.ultimoArchivo) || '', ultimaFecha: ultimo ? ultimo.fecha : (prev && prev.ultimaFecha) || '', actualizada: new Date().toISOString() };
  if (S.persist) {
    await enParalelo(piezas.map((s, n) => ({ s, n })), (x) => dbSet(`chunks/${id}-${x.n}`, { k: id + '-' + String(x.n).padStart(4, '0'), imp: id, n: x.n, s: x.s }), 2);
    for (let n = piezas.length; prev && n < (prev.nChunks || 0); n++) await dbDel(`chunks/${id}-${n}`);
    await dbSet('imports/' + id, { k: id, v: meta });
  }
  S.datos[id] = data;
  S.imports = S.imports.filter((i) => i.id !== id).concat([meta]).sort((a, c) => (a.fecha < c.fecha ? -1 : 1));
}
/** Incorpora una carga nueva a las bases (maestro y/o pagos). */
async function actualizarBases(an, meta, data) {
  const res = {};
  if ((data.productos && data.productos.length) || (data.cuentasProductos && data.cuentasProductos.length)) {
    const r = Core.consolidarProductos(baseInicial('productos', meta.id), data, !!an.actualizarCuentas);
    await guardarBase('productos', r.lista, meta);
    res.productos = r;
  }
  if (data.pagos && data.pagos.length) {
    const r = Core.consolidarPagos(baseInicial('pagos', meta.id), data.pagos);
    await guardarBase('pagos', r.lista, meta);
    res.pagos = r;
  }
  return res;
}
/** Al abrir: si hay maestro o pagos cargados y aún no hay base, se arma con lo que hay hoy (no cambia ningún valor). */
async function asegurarBases() {
  if (!S.persist || !S.puedeEditar) return;
  for (const tipo of ['productos', 'pagos']) {
    if (S.imports.some((i) => i.id === 'base-' + tipo)) continue;
    const hay = S.imports.some((i) => i.estado === 'activa' && !i.base && S.datos[i.id] && (tipo === 'pagos' ? (S.datos[i.id].pagos || []).length : (S.datos[i.id].productos || S.datos[i.id].cuentasProductos || []).length));
    if (!hay) continue;
    try { await guardarBase(tipo, baseInicial(tipo), null); await registrar({ mod: 'Cargas', acc: 'Crea base acumulada', clave: tipo === 'pagos' ? 'Pagos' : 'Maestro de servicios', despues: 'desde las cargas activas' }); }
    catch (e) { console.error('base', e); }
  }
}
async function cambiarEstadoCarga(id, estado, silencioso) {
  const imp = S.imports.find((i) => i.id === id);
  if (!imp) return;
  const antes = imp.estado;
  imp.estado = estado;
  imp.fechaEstado = new Date().toISOString();
  if (estado === 'activa' && !S.datos[id] && S.persist) await cargarDatosImport(imp);
  await dbSet('imports/' + id, { k: id, v: imp });
  await registrar({ mod: 'Cargas', acc: 'Cambia estado de carga', clave: imp.archivo, antes, despues: estado });
  if (!silencioso) { rebuild(); render(); }
}
async function eliminarCarga(id) {
  const imp = S.imports.find((i) => i.id === id);
  if (!imp) return;
  const prog = progreso('Eliminando la carga…');
  try {
    if (S.persist) {
      const snap = await conReintento(() => S.db.collection('chunks').where('imp', '==', id).get());
      const paths = snap.docs.map((d) => 'chunks/' + id + '-' + d.data().n);
      await enParalelo(paths, (pth) => dbDel(pth), 2, prog.set);
      await dbDel('imports/' + id);
      if (imp.asset && S.assets && typeof S.assets.delete === 'function') { try { await S.assets.delete(imp.asset); } catch (e) { console.warn('original no eliminado', e); } }
    }
    S.imports = S.imports.filter((i) => i.id !== id);
    delete S.datos[id];
    prog.done();
    await registrar({ mod: 'Cargas', acc: 'Elimina carga', clave: imp.archivo, antes: imp.estado + ' · ' + JSON.stringify(imp.resumen || {}) });
    rebuild(); render();
    toast('Carga eliminada: ' + imp.archivo, 'ok');
  } catch (e) {
    prog.done();
    console.error(e);
    toast(errorTexto(e, 'No se pudo eliminar la carga'), 'bad');
  }
}
async function descargarOriginal(imp) {
  if (!imp.asset) return toast('El archivo original de esta carga no está guardado.', 'bad');
  if (!S.downloads) return toast('Las descargas no están disponibles en esta vista.', 'bad');
  try {
    const r = await fetch('/_blob/' + imp.asset);
    const data = unb64((await r.text()).trim());
    await S.downloads.save({ filename: imp.archivo, data });
  } catch (e) { if (e && e.code !== 'declined') toast(errorTexto(e, 'No se pudo descargar'), 'bad'); }
}

// ───────────────────────── tablas ─────────────────────────
/**
 * cols: [{t:'Título', v:(r)=>valor para ordenar/buscar, r:(r)=>Node|string (opcional), num:true, w:'10em'}]
 * opts: {id, buscar:true, pagina:100, onRow:(r)=>{}, vacio:'texto', sel:{has(r), toggle(r), all(rows)} }
 */
function tabla(cols, rows, opts = {}) {
  const st = (S.f['tbl-' + (opts.id || 'x')] = S.f['tbl-' + (opts.id || 'x')] || { q: '', sort: null, dir: 1, pag: 0 });
  const wrap = h('div', { class: 'tblwrap' });
  const pintar = () => {
    let rs = rows;
    if (st.q) { const q = Core.normName(st.q); rs = rs.filter((r) => cols.some((c) => Core.normName(c.v(r)).includes(q))); }
    if (st.sort !== null && cols[st.sort]) { const c = cols[st.sort]; rs = rs.slice().sort((a, b) => { const x = c.v(a), y = c.v(b); return (typeof x === 'number' && typeof y === 'number' ? x - y : String(x ?? '').localeCompare(String(y ?? ''), 'es', { numeric: true })) * st.dir; }); }
    const pg = opts.pagina || 100, npag = Math.max(1, Math.ceil(rs.length / pg));
    if (st.pag >= npag) st.pag = npag - 1;
    const vis = rs.slice(st.pag * pg, st.pag * pg + pg);
    const thead = h('thead', null, h('tr', null, opts.sel ? h('th', { class: 'chk' }, h('input', { type: 'checkbox', 'aria-label': 'Seleccionar todo lo filtrado', checked: rs.length && rs.every((r) => opts.sel.has(r)), onchange: (e) => { opts.sel.all(rs, e.target.checked); pintar(); } })) : null,
      cols.map((c, i) => h('th', { class: c.num ? 'num' : '', style: c.w ? { minWidth: c.w } : null, onclick: () => { st.dir = st.sort === i ? -st.dir : 1; st.sort = i; pintar(); }, title: 'Ordenar' }, c.t, st.sort === i ? (st.dir > 0 ? ' ▲' : ' ▼') : ''))));
    const tbody = h('tbody', null, vis.map((r) => h('tr', { class: (opts.rowClass ? opts.rowClass(r) : '') + (opts.onRow ? ' click' : ''), onclick: opts.onRow ? (e) => { if (!e.target.closest('input,select,button,a')) opts.onRow(r); } : null },
      opts.sel ? h('td', { class: 'chk' }, h('input', { type: 'checkbox', 'aria-label': 'Seleccionar', checked: opts.sel.has(r), onchange: () => { opts.sel.toggle(r); pintar(); } })) : null,
      cols.map((c) => { const v = c.r ? c.r(r) : c.v(r); return h('td', { class: c.num ? 'num' : '' }, c.num && typeof v === 'number' ? fmt(v) : v); }))));
    const total = opts.totales ? h('tfoot', null, h('tr', null, opts.sel ? h('td') : null, cols.map((c, i) => h('td', { class: c.num ? 'num' : '' }, i === 0 ? 'Total (' + rs.length + ')' : c.sum ? fmt(rs.reduce((t, r) => t + (Number(c.v(r)) || 0), 0)) : '')))) : null;
    const pager = h('div', { class: 'pager' },
      h('span', null, rs.length === rows.length ? `${rows.length} filas` : `${rs.length} de ${rows.length} filas`),
      npag > 1 ? [h('button', { disabled: st.pag === 0, onclick: () => { st.pag--; pintar(); } }, 'Anterior'), h('span', null, `Página ${st.pag + 1} de ${npag}`), h('button', { disabled: st.pag >= npag - 1, onclick: () => { st.pag++; pintar(); } }, 'Siguiente')] : null);
    wrap.replaceChildren(
      opts.buscar === false ? '' : h('div', { class: 'tbltools' }, h('input', { type: 'search', placeholder: opts.placeholder || 'Buscar…', value: st.q, 'aria-label': 'Buscar en la tabla', oninput: (e) => { st.q = e.target.value; st.pag = 0; const pos = e.target.selectionStart; pintar(); const i = wrap.querySelector('input[type=search]'); i.focus(); i.setSelectionRange(pos, pos); } }), opts.tools || null),
      rows.length ? h('div', { class: 'scroll' }, h('table', { class: 'data' }, thead, tbody, total)) : h('p', { class: 'vacio' }, opts.vacio || 'No hay datos.'),
      rows.length ? pager : '');
  };
  pintar();
  return wrap;
}
function selector(keyFn) {
  const set = new Set();
  return { set, has: (r) => set.has(keyFn(r)), toggle: (r) => (set.has(keyFn(r)) ? set.delete(keyFn(r)) : set.add(keyFn(r))), all: (rs, on) => rs.forEach((r) => (on ? set.add(keyFn(r)) : set.delete(keyFn(r)))) };
}
function tabs(view, list) {
  const cur = S.tab[view] || list[0][0];
  return h('div', { class: 'tabs', role: 'tablist' }, list.map(([id, label, n]) => h('button', { role: 'tab', 'aria-selected': cur === id ? 'true' : 'false', class: cur === id ? 'on' : '', onclick: () => { S.tab[view] = id; render(); } }, label, n !== undefined && n !== null ? h('span', { class: 'cnt' }, fmt(n)) : '')));
}
const tabActual = (view, def) => S.tab[view] || def;

function mesesSelect() {
  const M = S.M;
  const ms = Core.mesesDisponibles(M);
  const y0 = ms.length ? Number(ms[0].slice(0, 4)) : new Date().getFullYear();
  const y1 = ms.length ? Number(ms[ms.length - 1].slice(0, 4)) : y0;
  const out = [];
  for (let y = y0 - 1; y <= y1 + 1; y++) for (let m = 1; m <= 12; m++) out.push(y + '-' + String(m).padStart(2, '0'));
  return out;
}
// Mes + año libres: cualquier año (no se limita a los meses con datos).
function selMes(value, onchange, attrs = {}) {
  const v = /^\d{4}-\d{2}$/.test(value || '') ? value : hoyISO().slice(0, 7);
  const cls = attrs.class || '';
  const lab = attrs['aria-label'] || 'Mes';
  const mes = h('select', { class: cls, 'aria-label': lab }, Core.MESES.map((n, i) => h('option', { value: String(i + 1).padStart(2, '0'), selected: Number(v.slice(5, 7)) === i + 1 }, n.charAt(0) + n.slice(1).toLowerCase())));
  const anio = h('input', { type: 'number', class: 'anio ' + cls, step: 1, min: 1900, value: v.slice(0, 4), 'aria-label': lab + ' (año)' });
  const emitir = () => { const y = Math.trunc(Number(anio.value)); if (!(y >= 1900)) { anio.value = v.slice(0, 4); return; } const nv = String(y).padStart(4, '0') + '-' + mes.value; if (nv !== v) onchange(nv); };
  mes.onchange = emitir; anio.onchange = emitir;
  anio.onkeydown = (e) => { if (e.key === 'Enter') anio.blur(); };
  const w = h('span', { class: 'selmes' }, mes, anio);
  Object.defineProperty(w, 'value', { get: () => { const y = Math.trunc(Number(anio.value)); return (y >= 1900 ? String(y) : v.slice(0, 4)) + '-' + mes.value; } });
  return w;
}
function campo(label, input, ayuda) { return h('label', { class: 'campo' }, h('span', null, label), input, ayuda ? h('small', null, ayuda) : null); }
function itemsPlan() { return S.M.plan.slice().sort((a, b) => (a.tipo < b.tipo ? -1 : a.tipo > b.tipo ? 1 : a.orden - b.orden)); }
function selItem(value, attrs = {}) {
  const items = itemsPlan();
  const tipos = [...new Set(items.map((p) => p.tipo || 'Sin tipo'))];
  return h('select', attrs, h('option', { value: '' }, '— Sin ítem —'), tipos.map((t) => h('optgroup', { label: t }, items.filter((p) => (p.tipo || 'Sin tipo') === t).map((p) => h('option', { value: p.item, selected: p.item === value }, p.item + ' · ' + p.cuenta)))));
}
function cuentasConocidas() {
  const M = S.M, set = {};
  Object.entries(M.descCuenta).forEach(([c, d]) => (set[c] = d));
  Object.values(M.productos).forEach((p) => { if (p.cuenta && !set[p.cuenta]) set[p.cuenta] = p.descCuentaFinal || ''; });
  return Object.entries(set).filter(([c]) => c).sort((a, b) => (a[0] < b[0] ? -1 : 1));
}
/** Cuenta contable: se elige de la lista o se escribe a mano (por ejemplo una cuenta nueva). */
function selCuenta(value, attrs = {}) {
  let dl = document.getElementById('dl-cuentas');
  if (!dl) { dl = h('datalist', { id: 'dl-cuentas' }); document.body.append(dl); }
  if (dl._m !== S.M) { dl.replaceChildren(...cuentasConocidas().map(([c, d]) => h('option', { value: c }, d))); dl._m = S.M; }
  const inp = h('input', Object.assign({ list: 'dl-cuentas', value: value || '', placeholder: 'Ej.: 5-01-02-041', autocomplete: 'off', spellcheck: 'false' }, attrs));
  inp.addEventListener('change', () => { inp.value = inp.value.trim(); });
  return inp;
}
