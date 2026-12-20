/* Control presupuestario – detalle por cuenta y cruce de facturas con / sin OC.
 * Usa la misma base (cargas + asignaciones) que el flujo. Descargas en Excel (ExcelJS) y PDF (jsPDF). */
'use strict';

// ───────────────────────── utilidades de descarga ─────────────────────────
const AZUL_X = 'FF1F4E78';
/** cols: [{t, w, tipo:'num'|'fecha'|'mes'|'txt', sum}] · rows: arrays de valores (fechas ISO 'AAAA-MM-DD' o 'AAAA-MM'). */
async function bajarExcel(archivo, hoja, tituloX, sub, cols, rows) {
  if (!S.downloads) return toast('Las descargas no están disponibles en esta vista.', 'bad');
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Control presupuestario – Provagro Pack SpA';
  const ws = wb.addWorksheet(hoja.slice(0, 31), { views: [{ state: 'frozen', ySplit: 4 }] });
  ws.getCell('A1').value = tituloX; ws.getCell('A1').font = { bold: true, size: 14 };
  ws.getCell('A2').value = sub;
  const hr = ws.getRow(4);
  cols.forEach((c, i) => {
    const cell = hr.getCell(i + 1);
    cell.value = c.t; cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AZUL_X } };
    cell.alignment = { vertical: 'middle', wrapText: true };
    ws.getColumn(i + 1).width = c.w || 14;
  });
  const aFecha = (v) => (v && /^\d{4}-\d{2}(-\d{2})?$/.test(v) ? new Date(Date.UTC(Number(v.slice(0, 4)), Number(v.slice(5, 7)) - 1, Number(v.slice(8, 10)) || 1)) : v || null);
  rows.forEach((r, j) => {
    const row = ws.getRow(5 + j);
    cols.forEach((c, i) => {
      const cell = row.getCell(i + 1);
      if (c.tipo === 'num') { cell.value = r[i] === '' || r[i] === null || r[i] === undefined ? null : Math.round(Number(r[i]) || 0); cell.numFmt = '#,##0;(#,##0);-'; }
      else if (c.tipo === 'fecha') { cell.value = aFecha(r[i]); cell.numFmt = 'dd-mm-yyyy'; }
      else if (c.tipo === 'mes') { cell.value = aFecha(r[i]); cell.numFmt = 'mmmm yyyy'; }
      else cell.value = r[i] === undefined ? null : r[i];
    });
  });
  if (rows.length && cols.some((c) => c.sum)) {
    const tr = ws.getRow(5 + rows.length);
    tr.getCell(1).value = 'Total'; tr.font = { bold: true };
    cols.forEach((c, i) => {
      if (!c.sum) return;
      const L = ws.getColumn(i + 1).letter;
      tr.getCell(i + 1).value = { formula: `SUBTOTAL(9,${L}5:${L}${4 + rows.length})`, result: Math.round(rows.reduce((t, r) => t + (Number(r[i]) || 0), 0)) };
      tr.getCell(i + 1).numFmt = '#,##0;(#,##0);-';
    });
  }
  ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4, column: cols.length } };
  try {
    const buf = await wb.xlsx.writeBuffer();
    await S.downloads.save({ filename: archivo + '.xlsx', data: new Blob([buf]) });
  } catch (e) { if (e && e.code !== 'declined') toast(errorTexto(e, 'No se pudo descargar'), 'bad'); }
}
async function bajarPDF(archivo, tituloX, sub, cols, rows) {
  if (!S.downloads) return toast('Las descargas no están disponibles en esta vista.', 'bad');
  if (!window.jspdf) return toast('El generador de PDF no se cargó. Recargue la página.', 'bad');
  const doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'pt', format: 'a4' });
  doc.setFontSize(13); doc.text(tituloX, 30, 32);
  doc.setFontSize(8); doc.text(doc.splitTextToSize(sub, 780), 30, 46);
  const txt = (c, v) => (c.tipo === 'num' ? (v === '' || v === null || v === undefined ? '' : fmt(v)) : c.tipo === 'fecha' ? fdate(v || '') : c.tipo === 'mes' ? (v ? Core.mesLabel(String(v).slice(0, 7)) : '') : String(v ?? ''));
  const foot = cols.some((c) => c.sum) ? [cols.map((c, i) => (i === 0 ? 'Total (' + rows.length + ')' : c.sum ? fmt(rows.reduce((t, r) => t + (Number(r[i]) || 0), 0)) : ''))] : undefined;
  doc.autoTable({
    startY: 64, head: [cols.map((c) => c.t)], body: rows.map((r) => cols.map((c, i) => txt(c, r[i]))), foot,
    styles: { fontSize: 6.5, cellPadding: 2, overflow: 'linebreak' }, headStyles: { fillColor: [31, 78, 120], textColor: 255 }, footStyles: { fillColor: [221, 235, 247], textColor: 20, fontStyle: 'bold' },
    columnStyles: Object.fromEntries(cols.map((c, i) => [i, c.tipo === 'num' ? { halign: 'right' } : {}])), margin: { left: 24, right: 24 }, showFoot: 'lastPage',
    didDrawPage: () => { doc.setFontSize(7); doc.text('Provagro Pack SpA · Control presupuestario · generado ' + fdate(hoyISO()), 24, doc.internal.pageSize.getHeight() - 12); },
  });
  try { await S.downloads.save({ filename: archivo + '.pdf', data: doc.output('blob') }); }
  catch (e) { if (e && e.code !== 'declined') toast(errorTexto(e, 'No se pudo descargar'), 'bad'); }
}
const botonesDescarga = (fx, fp) => h('div', { class: 'acc' }, h('button', { class: 'primary', onclick: fx }, 'Descargar Excel'), fp ? h('button', { onclick: fp }, 'Descargar PDF') : null);
const nombreDoc = (f) => (f.esBH ? (f.tipo === 'BTE' ? 'Boleta de terceros' : 'Boleta de honorarios') : (Core.TIPOS_DOC[f.tipo] || 'Documento ' + f.tipo));

/** Rango de meses del flujo (Desde / Hasta), compartido por las vistas de esta sección. */
function rangoMeses() {
  const meses = Core.mesesDisponibles(S.M);
  const st = (S.f.rango = S.f.rango || {});
  if (!st.desde) st.desde = meses[0] || hoyISO().slice(0, 7);
  if (!st.hasta) st.hasta = meses[meses.length - 1] || hoyISO().slice(0, 7);
  return st;
}
const filtroRango = (st) => [campo('Mes del flujo desde', selMes(st.desde, (v) => { st.desde = v; render(); })), campo('Hasta', selMes(st.hasta, (v) => { st.hasta = v; render(); }))];
const txtRango = (st) => Core.mesLabel(st.desde) + (st.hasta !== st.desde ? ' a ' + Core.mesLabel(st.hasta) : '');

/** Partes de cada documento por cuenta y mes del flujo (misma base que el flujo presupuestario). */
function partesPorCuenta(M, st) {
  const out = [];
  Object.values(M.facts).forEach((f) => {
    if (!f.enFlujo) return;
    const partes = Core.partesFactura(M, f);
    f.imputaciones.forEach((imp) => {
      if (imp.mes < st.desde || imp.mes > st.hasta) return;
      const k = f.netoDoc ? imp.monto / f.netoDoc : 0;
      const porCta = {};
      partes.forEach((p) => {
        const x = (porCta[p.cuenta] = porCta[p.cuenta] || { f, mes: imp.mes, cuenta: p.cuenta, item: p.item, tipo: p.tipo, monto: 0, cods: new Set(), ocs: new Set(), origen: new Set() });
        x.monto += p.monto * k;
        if (p.cod) x.cods.add(p.cod);
        if (p.oc) String(p.oc).split(', ').filter(Boolean).forEach((o) => x.ocs.add(o));
        x.origen.add(p.origen);
      });
      Object.values(porCta).forEach((x) => { if (Math.abs(x.monto) > 0.5) out.push(x); });
    });
  });
  return out;
}

// ───────────────────────── DETALLE POR CUENTA ─────────────────────────
V.cuentas = () => {
  const t = tabActual('cuentas', 'detalle');
  const cab = [titulo('Detalle por cuenta', 'Elija una cuenta contable y vea todas las facturas y boletas de honorarios que la forman, con o sin OC. Es la misma base del flujo presupuestario.'),
    tabs('cuentas', [['detalle', 'Detalle por cuenta'], ['manual', 'Ingreso manual (remuneraciones, contribuciones, seguros…)', (S.M.manuales || []).length || null]])];
  return h('section', null, ...cab, t === 'manual' ? vistaIngresoManual() : vistaDetalleCuenta());
};
function vistaDetalleCuenta() {
  const M = S.M;
  const st = rangoMeses();
  const partes = partesPorCuenta(M, st);
  const ctas = {};
  partes.forEach((x) => { const c = (ctas[x.cuenta] = ctas[x.cuenta] || { cuenta: x.cuenta, monto: 0, n: 0 }); c.monto += x.monto; c.n++; });
  M.plan.forEach((p) => { if (p.cuenta && !ctas[p.cuenta]) ctas[p.cuenta] = { cuenta: p.cuenta, monto: 0, n: 0 }; });
  const lista = Object.values(ctas).sort((a, b) => (a.cuenta === 'SIN CLASIFICAR' ? 1 : b.cuenta === 'SIN CLASIFICAR' ? -1 : a.cuenta < b.cuenta ? -1 : 1));
  const sel = (S.f.detCta = S.f.detCta && ctas[S.f.detCta] ? S.f.detCta : (lista.filter((c) => c.cuenta !== 'SIN CLASIFICAR').sort((a, b) => b.monto - a.monto)[0] || lista[0] || {}).cuenta || '');
  const desc = (c) => M.descCuenta[c] || (M.planPorCuenta[c] || {}).descCuenta || '';
  const items = M.plan.filter((p) => p.cuenta === sel);
  const tipoActual = items.length ? (items.every((p) => p.tipo === items[0].tipo) ? items[0].tipo : 'Mixto') : '';
  const rows = partes.filter((x) => x.cuenta === sel).sort((a, b) => (a.f.fDoc < b.f.fDoc ? -1 : a.f.fDoc > b.f.fDoc ? 1 : 0));
  const tot = rows.reduce((t, x) => t + x.monto, 0), totBH = rows.filter((x) => x.f.esBH).reduce((t, x) => t + x.monto, 0), totOC = rows.filter((x) => x.ocs.size).reduce((t, x) => t + x.monto, 0);
  const selCta = h('select', { 'aria-label': 'Cuenta contable', onchange: (e) => { S.f.detCta = e.target.value; render(); } },
    lista.map((c) => h('option', { value: c.cuenta, selected: c.cuenta === sel }, `${c.cuenta}${desc(c.cuenta) ? ' · ' + desc(c.cuenta) : ''}${c.n ? ' · $' + fmt(c.monto) : ''}`)));
  const selTipo = h('select', { 'aria-label': 'Tipo de costo de la cuenta', disabled: !S.puedeEditar || sel === 'SIN CLASIFICAR', onchange: (e) => guardarTipoCuenta(sel, e.target.value, items) },
    (tipoActual ? [] : [['', '— Sin tipo —']]).concat(tipoActual === 'Mixto' ? [['Mixto', 'Mixto (varios ítems)']] : []).concat([['Fijo', 'Fijo'], ['Variable', 'Variable']]).map(([v, t]) => h('option', { value: v, selected: v === tipoActual }, t)));
  const COLS = [{ t: 'Fecha', tipo: 'fecha', w: 11 }, { t: 'Documento', w: 20 }, { t: 'Folio', w: 11 }, { t: 'RUT', w: 12 }, { t: 'Proveedor', w: 36 }, { t: 'Tipo proveedor', w: 13 }, { t: 'Nº OC', w: 12 }, { t: 'Códigos de producto', w: 30 }, { t: 'Descripción', w: 40 }, { t: 'Mes del flujo', tipo: 'mes', w: 14 }, { t: 'Neto en la cuenta', tipo: 'num', sum: true, w: 16 }, { t: 'Estado pago', w: 18 }, { t: 'Origen de la cuenta', w: 24 }];
  const arr = (x) => [x.f.fDoc, nombreDoc(x.f), x.f.folio, x.f.rut, x.f.razon, x.f.clase, [...x.ocs].join(', ') || 'Sin OC', [...x.cods].join(', '), x.f.descripcion, x.mes, x.monto, x.f.estadoPago, [...x.origen].join(' · ')];
  const subX = `Cuenta ${sel} ${desc(sel)} · ${tipoActual || 'sin tipo'} · mes del flujo ${txtRango(st)} · facturas y boletas de honorarios, montos netos.`;
  const nombre = `detalle cuenta ${sel} ${st.desde}${st.hasta !== st.desde ? ' a ' + st.hasta : ''}`;
  return h('div', null,
    h('div', { class: 'card' },
      h('div', { class: 'row filtros' }, campo('Cuenta contable', selCta), campo('Tipo de costo', selTipo, items.length ? (items.length > 1 ? 'Se aplica a los ' + items.length + ' ítems del plan con esta cuenta.' : 'Ítem: ' + items[0].item) : 'La cuenta no está en el plan: al elegir el tipo se agrega.'), ...filtroRango(st)),
      h('div', { class: 'kpis' }, kpi('Neto en la cuenta', fmt(tot)), kpi('Documentos', String(new Set(rows.map((x) => x.f.key)).size)), kpi('Con OC', fmt(totOC)), kpi('Sin OC', fmt(tot - totOC)), kpi('Boletas de honorarios', fmt(totBH))),
      botonesDescarga(() => bajarExcel(nombre, 'Detalle cuenta', 'Detalle de la cuenta ' + sel + ' ' + desc(sel), subX, COLS, rows.map(arr)), () => bajarPDF(nombre, 'Detalle de la cuenta ' + sel + ' ' + desc(sel), subX, COLS, rows.map(arr)))),
    tabla([
      { t: 'Fecha', v: (x) => x.f.fDoc, r: (x) => h('span', { class: 'nw' }, fdate(x.f.fDoc)) },
      { t: 'Documento', v: (x) => docTxt(x.f), r: (x) => h('span', null, docTxt(x.f), anulTxt(x.f)) },
      { t: 'Proveedor', v: (x) => x.f.razon, r: (x) => h('span', null, x.f.razon, h('small', { class: 'mute' }, ' ' + x.f.rut + ' · ' + x.f.clase)) },
      { t: 'Nº OC', v: (x) => [...x.ocs].join(', '), r: (x) => (x.ocs.size ? [...x.ocs].map((n) => h('button', { class: 'link', onclick: () => M.ocs[n] && ocDialog(M.ocs[n]) }, n)) : badge('Sin OC', 'warn')) },
      { t: 'Códigos de producto', v: (x) => [...x.cods].join(', '), r: (x) => h('small', null, [...x.cods].join(', ')) },
      { t: 'Descripción', v: (x) => x.f.descripcion, r: (x) => descInput(x.f) },
      { t: 'Mes del flujo', v: (x) => x.mes, r: (x) => Core.mesLabel(x.mes) },
      { t: 'Neto en la cuenta', v: (x) => x.monto, num: true, sum: true },
      { t: 'Estado pago', v: (x) => x.f.estadoPago, r: (x) => badge(x.f.estadoPago) },
    ], rows, { id: 'detcta', totales: true, onRow: (x) => factDialog(x.f), vacio: 'Esta cuenta no tiene documentos en el período elegido.', placeholder: 'Buscar proveedor, folio, OC o código…' }));
}

// ───────────────────────── INGRESO MANUAL (grilla concepto × mes) ─────────────────────────
const CONCEPTOS_MANUALES = [
  ['Mano de obra fija', /MANO DE OBRA PROVAGRO FIJ/], ['Mano de obra variable', /MANO DE OBRA PROVAGRO VARIAB/], ['Contribuciones', /^CONTRIBUCIONES/], ['Microsoft', /^MICROSOFT/],
  ['Seguro grúas', /^SEGURO GRUAS/], ['Permiso de edificación', /^PERMISOS? DE EDIFICACION/], ['Patente comercial', /^PATENTE COMERCIAL/], ['Patente camionetas', /^PATENTE CAMIONETAS/], ['Responsabilidad civil', /^RESPONSABILIDAD CIVIL/],
];
/** Filas de la grilla: guardadas en la configuración; si no hay, se arman con el plan presupuestario. */
function filasManuales() {
  const M = S.M;
  const cfg = S.edits.cfg || {};
  const base = cfg.manualFilas && cfg.manualFilas.length ? cfg.manualFilas.slice() : CONCEPTOS_MANUALES.map(([concepto, re]) => {
    const p = M.plan.find((x) => re.test(Core.normName(x.item))) || {};
    return { concepto, item: p.item || '', cuenta: p.cuenta || '', tipo: p.tipo || (/variable/i.test(concepto) ? 'Variable' : 'Fijo') };
  });
  // además, todo concepto fijo o variable del plan (para ingresos de emergencia), salvo los que se quitaron
  const ocultos = new Set(cfg.manualOcultos || []);
  const usados = new Set(base.flatMap((f) => [Core.normName(f.item || ''), Core.normName(f.concepto)]));
  M.plan.filter((p) => p.item && !p.eliminado).sort((a, b) => (a.tipo === b.tipo ? a.orden - b.orden : a.tipo === 'Fijo' ? -1 : 1)).forEach((p) => {
    const k = Core.normName(p.item);
    if (usados.has(k) || ocultos.has(k)) return;
    usados.add(k);
    base.push({ concepto: p.item, item: p.item, cuenta: p.cuenta, tipo: p.tipo === 'Variable' ? 'Variable' : 'Fijo', delPlan: true });
  });
  return base;
}
const idManual = (concepto, mes) => 'mm|' + Core.normName(concepto).replace(/ /g, '_') + '|' + mes;
function mesesEntre(a, b) {
  const out = [];
  for (let y = Number(a.slice(0, 4)), m = Number(a.slice(5, 7)); y * 100 + m <= Number(b.slice(0, 4)) * 100 + Number(b.slice(5, 7)) && out.length < 120; m === 12 ? (y++, m = 1) : m++) out.push(y + '-' + String(m).padStart(2, '0'));
  return out;
}
function vistaIngresoManual() {
  const st = rangoMeses();
  const filas = filasManuales();
  const meses = mesesEntre(st.desde, st.hasta);
  const ed = S.edits.manual;
  const puede = S.puedeEditar;
  const guardarFilas = async (nuevas, log, ocultar) => guardarCfg(Object.assign({}, S.edits.cfg || {}, { manualFilas: nuevas.map((x) => { const y = Object.assign({}, x); delete y.delPlan; return y; }), manualOcultos: [...new Set((S.edits.cfg.manualOcultos || []).concat(ocultar || []))] }), log);
  const reclasificar = async (fi, cambio) => {
    const nuevas = filas.map((x, i) => (i === fi ? Object.assign({}, x, cambio) : x));
    const f2 = nuevas[fi];
    await guardarFilas(nuevas, { mod: 'Ingreso manual', acc: 'Cambia clasificación de concepto manual', clave: f2.concepto, antes: [filas[fi].cuenta, filas[fi].tipo].join(' · '), despues: [f2.cuenta, f2.tipo].join(' · ') });
    const pref = idManual(filas[fi].concepto, '');
    const afect = Object.entries(ed).filter(([k, g]) => k.startsWith(pref) && !g.anulado);
    if (afect.length) await guardarEdits('manual', afect.map(([k, g]) => ({ key: k, value: Object.assign({}, g, { desc: f2.concepto, item: f2.item || f2.concepto, cuenta: f2.cuenta, tipo: f2.tipo, t: ahora(), u: S.uid }) })));
  };
  const guardarMonto = async (f, mes, v) => {
    const key = idManual(f.concepto, mes);
    const prev = ed[key];
    const n = v === '' ? 0 : Math.round(Number(String(v).replace(/\./g, '').replace(',', '.')) || 0);
    if (!n && !prev) return;
    if (prev && !prev.anulado && Number(prev.neto) === n) return;
    const value = n ? { id: key, mes, desc: f.concepto, item: f.item || f.concepto, cuenta: f.cuenta, tipo: f.tipo, neto: n, pagado: prev ? prev.pagado || 0 : 0, origen: 'Grilla de ingreso manual', t: ahora(), u: S.uid } : Object.assign({}, prev, { anulado: true, t: ahora(), u: S.uid });
    await guardarEdits('manual', [{ key, value }], { mod: 'Ingreso manual', acc: n ? 'Ingresa monto manual' : 'Borra monto manual', clave: f.concepto + ' ' + Core.mesLabel(mes), antes: prev && !prev.anulado ? fmt(prev.neto) : '', despues: n ? fmt(n) : '' });
  };
  const val = (f, mes) => { const g = ed[idManual(f.concepto, mes)]; return g && !g.anulado ? Number(g.neto) || 0 : 0; };
  const totMes = (mes) => filas.reduce((t, f) => t + val(f, mes), 0);
  const totFila = (f) => meses.reduce((t, m) => t + val(f, m), 0);
  const tabla2 = h('div', { class: 'scroll' }, h('table', { class: 'data matriz manualgrid' },
    h('thead', null, h('tr', null, h('th', null, 'Concepto'), h('th', null, 'Cuenta contable'), h('th', null, 'Tipo'), meses.map((m) => h('th', { class: 'num' }, Core.mesLabel(m))), h('th', { class: 'num' }, 'Total'), h('th'))),
    h('tbody', null, ['Fijo', 'Variable'].map((tp) => {
      const idx = filas.map((f, fi) => fi).filter((fi) => (filas[fi].tipo === 'Variable' ? 'Variable' : 'Fijo') === tp);
      const sub = (m) => idx.reduce((t, fi) => t + val(filas[fi], m), 0);
      return [h('tr', { class: 'grupo' }, h('td', { colspan: 3 }, h('b', null, tp === 'Fijo' ? 'Costos fijos' : 'Costos variables'), h('small', { class: 'mute' }, ' · ' + idx.length + ' conceptos')), meses.map((m) => h('td', { class: 'num' }, h('b', null, fmt(sub(m)) || ''))), h('td', { class: 'num' }, h('b', null, fmt(meses.reduce((t, m) => t + sub(m), 0)))), h('td'))]
        .concat(idx.map((fi) => { const f = filas[fi];
      const cta = selCuenta(f.cuenta, { class: 'cta', disabled: !puede, 'aria-label': 'Cuenta de ' + f.concepto });
      cta.addEventListener('change', () => { const c = cta.value.trim(); if (c !== f.cuenta) { const pc = S.M.planPorCuenta[c]; reclasificar(fi, { cuenta: c, item: pc ? pc.item : f.item }); } });
      return h('tr', null,
        h('td', null, h('b', null, f.concepto), f.item ? h('small', { class: 'mute' }, ' ' + f.item) : null),
        h('td', null, cta),
        h('td', null, h('select', { disabled: !puede, 'aria-label': 'Tipo de ' + f.concepto, onchange: (e) => reclasificar(fi, { tipo: e.target.value }) }, ['Fijo', 'Variable'].map((x) => h('option', { selected: x === f.tipo }, x)))),
        meses.map((m) => h('td', { class: 'num' }, h('input', { class: 'monto', inputmode: 'numeric', disabled: !puede, value: val(f, m) ? fmt(val(f, m)) : '', placeholder: '0', 'aria-label': f.concepto + ' ' + Core.mesLabel(m),
          onfocus: (e) => { e.target.value = val(f, m) || ''; }, onchange: (e) => guardarMonto(f, m, e.target.value.trim()), onkeydown: (e) => { if (e.key === 'Enter') e.target.blur(); } }))),
        h('td', { class: 'num' }, h('b', null, fmt(totFila(f)))),
        h('td', null, puede ? h('button', { class: 'sm', title: 'Quitar concepto', onclick: async () => {
          if (totFila(f) && !(await confirmar('Quitar concepto', `"${f.concepto}" tiene montos ingresados. Se quitará de la grilla y sus montos dejarán de contar en el flujo.`, 'Quitar', true))) return;
          const pref = idManual(f.concepto, '');
          const afect = Object.entries(ed).filter(([k, g]) => k.startsWith(pref) && !g.anulado);
          if (afect.length) await guardarEdits('manual', afect.map(([k, g]) => ({ key: k, value: Object.assign({}, g, { anulado: true, t: ahora(), u: S.uid }) })));
          await guardarFilas(filas.filter((x, i) => i !== fi), { mod: 'Ingreso manual', acc: 'Quita concepto manual', clave: f.concepto }, [Core.normName(f.item || f.concepto), Core.normName(f.concepto)]);
        } }, '×') : ''));
    }));
    })),
    h('tfoot', null, h('tr', null, h('td', null, 'Total'), h('td'), h('td'), meses.map((m) => h('td', { class: 'num' }, fmt(totMes(m)))), h('td', { class: 'num' }, fmt(meses.reduce((t, m) => t + totMes(m), 0))), h('td')))));
  const nuevo = h('input', { placeholder: 'Nuevo concepto, ej.: Seguro vehículos' });
  const nuevoTipo = h('select', null, ['Fijo', 'Variable'].map((x) => h('option', null, x)));
  const nuevaCta = selCuenta('', { class: 'cta' });
  const COLS = [{ t: 'Concepto', w: 26 }, { t: 'Cuenta contable', w: 14 }, { t: 'Tipo de costo', w: 11 }].concat(meses.map((m) => ({ t: Core.mesLabel(m), tipo: 'num', sum: true, w: 14 })), [{ t: 'Total', tipo: 'num', sum: true, w: 15 }]);
  const arr = filas.map((f) => [f.concepto, f.cuenta, f.tipo].concat(meses.map((m) => val(f, m)), [totFila(f)]));
  const sub = 'Montos netos ingresados a mano · ' + txtRango(st) + '. Se suman al flujo presupuestario en el mes, cuenta y tipo indicados.';
  return h('div', null,
    h('div', { class: 'card' },
      h('p', { class: 'sub' }, 'Están todos los conceptos fijos y variables del plan, para ingresar montos de emergencia; puede agregar o quitar conceptos. Ingrese el monto neto de cada concepto en su mes (se guarda al salir de la celda). La cuenta y si es Fijo o Variable se eligen a mano en cada fila y se aplican a todos sus meses. Estos montos entran al flujo presupuestario como gasto manual.'),
      h('div', { class: 'row filtros' }, ...filtroRango(st)),
      botonesDescarga(() => bajarExcel('ingreso manual ' + st.desde + ' a ' + st.hasta, 'Ingreso manual', 'Gastos de ingreso manual', sub, COLS, arr), () => bajarPDF('ingreso manual ' + st.desde + ' a ' + st.hasta, 'Gastos de ingreso manual', sub, COLS, arr))),
    tabla2,
    puede ? h('div', { class: 'row', style: { marginTop: '10px', alignItems: 'end' } }, campo('Agregar concepto', nuevo), campo('Tipo', nuevoTipo), campo('Cuenta contable', nuevaCta), h('button', { onclick: async () => {
      const c = nuevo.value.trim();
      if (!c) return toast('Escriba el nombre del concepto.', 'bad');
      if (filas.some((x) => Core.normName(x.concepto) === Core.normName(c))) return toast('Ese concepto ya está en la grilla.', 'bad');
      const ct = nuevaCta.value.trim(), pc = S.M.planPorCuenta[ct];
      await guardarFilas(filas.concat([{ concepto: c, item: '', cuenta: ct || (pc ? pc.cuenta : ''), tipo: nuevoTipo.value }]), { mod: 'Ingreso manual', acc: 'Agrega concepto manual', clave: c, despues: nuevoTipo.value + ' · ' + ct });
    } }, '+ Agregar')) : null);
}
/** Fijo / Variable de una cuenta: cambia el tipo de los ítems del plan con esa cuenta (o agrega uno). */
async function guardarTipoCuenta(cuenta, tipo, items) {
  if (!tipo || tipo === 'Mixto') return;
  const cambios = items.length ? items.map((p) => {
    const key = Object.keys(S.edits.cuentas).find((k) => Core.normName(S.edits.cuentas[k].item || k) === Core.normName(p.item)) || p.item;
    return { key, value: Object.assign({}, S.edits.cuentas[key] || {}, { item: p.item, cuenta: p.cuenta, descCuenta: p.descCuenta || '', tipo }) };
  }) : [{ key: S.M.descCuenta[cuenta] || cuenta, value: { item: S.M.descCuenta[cuenta] || cuenta, cuenta, descCuenta: S.M.descCuenta[cuenta] || '', tipo } }];
  await guardarEdits('cuentas', cambios, { mod: 'Plan', acc: 'Cambia tipo de costo de la cuenta', clave: cuenta, antes: items.map((p) => p.tipo).join(', '), despues: tipo });
  toast(`Cuenta ${cuenta}: ${tipo}`, 'ok');
}

// ───────────────────────── FACTURAS CON Y SIN OC ─────────────────────────
V.cruce = () => {
  const M = S.M;
  const st = rangoMeses();
  const enRango = (f) => f.enFlujo && f.imputaciones.some((x) => x.mes >= st.desde && x.mes <= st.hasta) && Math.abs(f.netoDoc) > 0;
  const docs = Object.values(M.facts).filter(enRango).sort((a, b) => (a.fDoc < b.fDoc ? -1 : a.fDoc > b.fDoc ? 1 : 0));
  const sinOC = docs.filter((f) => !f.assocs.length), conOC = docs.filter((f) => f.assocs.length);
  const t = tabActual('cruce', 'sin');
  return h('section', null,
    titulo('Facturas con y sin OC', 'Mismo cruce del Libro de compras. "Sin OC" muestra lo que no tiene orden de compra (para revisar o justificar). "Con OC" baja el Excel con el detalle de cada OC y los códigos de producto.'),
    h('div', { class: 'row filtros' }, ...filtroRango(st)),
    tabs('cruce', [['sin', 'Sin orden de compra', sinOC.length], ['con', 'Con orden de compra', conOC.length]]),
    t === 'sin' ? vistaSinOC(M, sinOC, st) : vistaConOC(M, conOC, st));
};
/** Ítem presupuestario y tipo de costo según la cuenta que usted eligió para el documento (no los códigos de la OC). */
function itemDoc(M, f) { return [...new Set(Core.partesFactura(M, f).map((p) => (p.cuenta === 'SIN CLASIFICAR' ? 'Sin clasificar' : p.item || (M.planPorCuenta[p.cuenta] || {}).item || 'Cuenta sin ítem')))].join(', '); }
function tipoDoc2(M, f) { return [...new Set(Core.partesFactura(M, f).map((p) => p.tipo || (M.planPorCuenta[p.cuenta] || {}).tipo).filter(Boolean))].join(', '); }
function vistaSinOC(M, docs, st) {
  const fil = S.f.sinocFil || 'todas';
  const rows = docs.filter((f) => fil === 'todas' || (fil === 'falta' ? !f.sinOC : f.sinOC));
  const cta = (f) => { const ps = Core.partesFactura(M, f); return [...new Set(ps.map((p) => p.cuenta))].join(', '); };
  const tipoCta = (f) => [...new Set(Core.partesFactura(M, f).map((p) => p.tipo).filter(Boolean))].join(', ');
  const req = (f) => (f.sinOC ? 'No (' + (f.esBH ? 'honorarios' : f.clase === 'Contratista' ? 'contratista' : 'regla del proveedor') + ')' : 'Sí: falta OC');
  const COLS = [{ t: 'Fecha', tipo: 'fecha', w: 11 }, { t: 'Documento', w: 20 }, { t: 'Folio', w: 11 }, { t: 'RUT', w: 12 }, { t: 'Proveedor', w: 36 }, { t: 'Tipo proveedor', w: 13 }, { t: 'Neto', tipo: 'num', sum: true, w: 14 }, { t: 'Total', tipo: 'num', sum: true, w: 14 }, { t: 'Ítem presupuestario', w: 30 }, { t: 'Tipo de costo', w: 11 }, { t: 'Descripción', w: 40 }, { t: 'Mes del flujo', tipo: 'mes', w: 14 }, { t: '¿Requiere OC?', w: 22 }, { t: 'Estado pago', w: 18 }];
  const arr = (f) => [f.fDoc, nombreDoc(f), f.folio, f.rut, f.razon, f.clase, f.netoDoc, f.totalDoc, itemDoc(M, f), tipoCta(f), f.descripcion, f.repartida ? f.imputaciones.map((x) => Core.mesLabel(x.mes)).join(' / ') : f.mesImput, req(f), f.estadoPago];
  const sub = `Documentos del libro de compras y boletas sin orden de compra · mes del flujo ${txtRango(st)} · ${fil === 'falta' ? 'solo los que requieren OC' : fil === 'noreq' ? 'solo los que no requieren OC' : 'todos'}.`;
  const nombre = `facturas sin OC ${st.desde}${st.hasta !== st.desde ? ' a ' + st.hasta : ''}`;
  const neto = rows.reduce((t, f) => t + f.netoDoc, 0);
  return h('div', null,
    h('div', { class: 'kpis' }, kpi('Documentos sin OC', String(rows.length)), kpi('Neto', fmt(neto)), kpi('Requieren OC', String(docs.filter((f) => !f.sinOC).length), fmt(docs.filter((f) => !f.sinOC).reduce((t, f) => t + f.netoDoc, 0)), 'warn'), kpi('No requieren (contratistas, combustible, TAG, honorarios…)', String(docs.filter((f) => f.sinOC).length))),
    botonesDescarga(() => bajarExcel(nombre, 'Facturas sin OC', 'Facturas sin orden de compra', sub, COLS, rows.map(arr)), () => bajarPDF(nombre, 'Facturas sin orden de compra', sub, COLS, rows.map(arr))),
    tabla([
      { t: 'Fecha', v: (f) => f.fDoc, r: (f) => h('span', { class: 'nw' }, fdate(f.fDoc)) },
      { t: 'Documento', v: (f) => docTxt(f), r: (f) => h('span', null, docTxt(f), anulTxt(f)) },
      { t: 'Proveedor', v: (f) => f.razon, r: (f) => h('span', null, f.razon, h('small', { class: 'mute' }, ' ' + f.rut + ' · ' + f.clase)) },
      { t: 'Neto', v: (f) => f.netoDoc, num: true, sum: true },
      { t: 'Cuenta', v: (f) => cta(f), r: (f) => { const c = cta(f); return c.includes('SIN CLASIFICAR') ? badge('Sin cuenta', 'bad') : c; } },
      { t: 'Descripción', v: (f) => f.descripcion, r: (f) => descInput(f) },
      { t: 'Mes del flujo', v: (f) => f.mesImput, r: (f) => (f.repartida ? 'Repartida' : Core.mesLabel(f.mesImput)) },
      { t: '¿Requiere OC?', v: (f) => req(f), r: (f) => (f.sinOC ? h('small', { class: 'mute' }, req(f)) : badge('Falta OC', 'warn')) },
      { t: 'Estado pago', v: (f) => f.estadoPago, r: (f) => badge(f.estadoPago) },
    ], rows, { id: 'sinoc', totales: true, onRow: (f) => factDialog(f), placeholder: 'Buscar proveedor, RUT o folio…',
      tools: [h('select', { 'aria-label': 'Filtro', onchange: (e) => { S.f.sinocFil = e.target.value; render(); } }, [['todas', 'Todas'], ['falta', 'Requieren OC (falta)'], ['noreq', 'No requieren OC']].map(([v, tx]) => h('option', { value: v, selected: v === fil }, tx)))] }));
}
/** Ítem de la factura; si no tiene, sugerencia según los mismos códigos de producto en facturas ya clasificadas (se aplica solo con su clic). */
function itemConSugerencia(M, f) {
  const it = itemDoc(M, f);
  if (!/Sin clasificar/.test(it)) return it;
  const sg = Core.sugerenciaPorProducto(M, f);
  if (!sg) return badge('Sin clasificar', 'bad');
  return h('span', { onclick: (e) => e.stopPropagation() }, badge('Sin clasificar', 'bad'), h('br'),
    h('small', { class: 'mute', title: 'Mismos productos (' + sg.cods.join(', ') + ') en ' + sg.nFacts + ' factura(s) que usted ya clasificó' + (sg.otras ? '; también hay ' + sg.otras + ' otra(s) cuenta(s) posibles' : '') }, 'Sugerida: ' + sg.item + ' · ' + sg.cuenta + ' '),
    S.puedeEditar ? h('button', { class: 'sm', onclick: () => guardarCampoFact(f, (ed) => { ed.item = sg.item; ed.cuenta = sg.cuenta; ed.tipoCosto = sg.tipo; ed.forzar = true; }, 'Aplica cuenta sugerida por código de producto', 'Sin clasificar', `${sg.item} · ${sg.cuenta} · ${sg.tipo}`) }, 'Aplicar') : null);
}
function vistaConOC(M, docs, st) {
  // Filas como "Detalle OC por Mes": una por línea de OC y documento, con el neto facturado repartido según el neto de cada línea.
  const det = [];
  docs.forEach((f) => f.assocs.forEach((a) => {
    const o = M.ocs[a.oc]; if (!o) return;
    const tot = o.lineas.reduce((t, l) => t + l.neto, 0) || 1;
    o.lineas.forEach((l) => det.push({ o, l, f, monto: (a.monto * l.neto) / tot }));
  }));
  det.sort((a, b) => (a.o.mes < b.o.mes ? -1 : a.o.mes > b.o.mes ? 1 : (Number(a.o.num) || 0) - (Number(b.o.num) || 0) || a.l.l - b.l.l || (a.f.fDoc < b.f.fDoc ? -1 : 1)));
  const ocsDocs = new Set(docs.flatMap((f) => f.assocs.map((a) => a.oc)));
  const COLS = [{ t: 'Mes emisión', tipo: 'mes', w: 13 }, { t: 'Nº OC', w: 9 }, { t: 'Proveedor', w: 36 }, { t: 'RUT', w: 12 }, { t: 'Producto', w: 14 }, { t: 'Descripción producto', w: 42 }, { t: 'Monto neto (Sub Total)', tipo: 'num', w: 15 }, { t: 'Ítem presupuestario', w: 30 }, { t: 'Tipo de costo', w: 10 },
    { t: 'Documento', w: 18 }, { t: 'Folio', w: 11 }, { t: 'Fecha docto', tipo: 'fecha', w: 11 }, { t: 'Descripción', w: 40 }, { t: 'Mes del flujo', tipo: 'mes', w: 13 }, { t: 'Neto facturado (línea)', tipo: 'num', sum: true, w: 16 }, { t: 'Estado pago', w: 18 }];
  const arr = (x) => [x.o.mes, x.o.num, x.o.proveedor, x.o.rut, x.l.cod, x.l.desc, x.l.neto, itemDoc(M, x.f), tipoDoc2(M, x.f), nombreDoc(x.f), x.f.folio, x.f.fDoc, x.f.descripcion, x.f.repartida ? x.f.imputaciones[0].mes : x.f.mesImput, x.monto, x.f.estadoPago];
  const sub = `Formato "Detalle OC por Mes": una fila por línea de OC (código de producto) y documento. Neto facturado repartido según el neto de cada línea · mes del flujo ${txtRango(st)}.`;
  const nombre = `facturas con OC detalle productos ${st.desde}${st.hasta !== st.desde ? ' a ' + st.hasta : ''}`;
  const neto = docs.reduce((t, f) => t + f.asignado, 0);
  return h('div', null,
    h('div', { class: 'kpis' }, kpi('Documentos con OC', String(docs.length)), kpi('OC', String(ocsDocs.size)), kpi('Neto asignado a OC', fmt(neto)), kpi('Líneas de producto', String(det.length))),
    botonesDescarga(() => bajarExcel(nombre, 'Detalle OC por Mes', 'Detalle de OC con facturas y códigos de producto', sub, COLS, det.map(arr)), () => bajarPDF(nombre, 'Detalle de OC con facturas y códigos de producto', sub, COLS.filter((c, i) => i !== 3), det.map((x) => arr(x).filter((v, i) => i !== 3)))),
    tabla([
      { t: 'Fecha', v: (f) => f.fDoc, r: (f) => h('span', { class: 'nw' }, fdate(f.fDoc)) },
      { t: 'Documento', v: (f) => docTxt(f), r: (f) => h('span', null, docTxt(f), anulTxt(f)) },
      { t: 'Proveedor', v: (f) => f.razon },
      { t: 'Nº OC', v: (f) => f.assocs.map((a) => a.oc).join(', '), r: (f) => f.assocs.map((a) => h('button', { class: 'link', onclick: () => M.ocs[a.oc] && ocDialog(M.ocs[a.oc]) }, a.oc)) },
      { t: 'Códigos de producto', v: (f) => [...new Set(f.assocs.flatMap((a) => (M.ocs[a.oc] ? M.ocs[a.oc].lineas.map((l) => l.cod) : [])))].join(', '), r: (f) => h('small', null, [...new Set(f.assocs.flatMap((a) => (M.ocs[a.oc] ? M.ocs[a.oc].lineas.map((l) => l.cod || l.desc) : [])))].join(', ')) },
      { t: 'Ítem presupuestario', v: (f) => itemDoc(M, f), r: (f) => itemConSugerencia(M, f) },
      { t: 'Descripción', v: (f) => f.descripcion, r: (f) => descInput(f) },
      { t: 'Neto doc.', v: (f) => f.netoDoc, num: true, sum: true },
      { t: 'Asignado a OC', v: (f) => f.asignado, num: true, sum: true },
      { t: 'Mes del flujo', v: (f) => f.mesImput, r: (f) => (f.repartida ? 'Repartida' : Core.mesLabel(f.mesImput)) },
      { t: 'Estado pago', v: (f) => f.estadoPago, r: (f) => badge(f.estadoPago) },
    ], docs, { id: 'conoc', totales: true, onRow: (f) => factDialog(f), placeholder: 'Buscar proveedor, folio, OC o código…' }));
}
