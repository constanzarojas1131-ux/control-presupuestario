/* Control presupuestario – vistas: conciliación, pagos, control presupuestario, informe. */
'use strict';

// ───────────────────────── CONCILIACIÓN ─────────────────────────
V.conciliacion = () => {
  const M = S.M;
  const t = tabActual('conciliacion', 'revision');
  const props = Object.values(M.propuestas);
  const pend = Object.values(M.facts).filter((f) => f.enFlujo && !f.conciliada && !f.sinOC && Math.abs(f.netoDoc) > 0);
  return h('section', null,
    titulo('Conciliación OC – factura', 'Se proponen asociaciones solo cuando la coincidencia es única y exacta (RUT + monto). Las demás se resuelven a mano. Una factura no puede usarse dos veces para cuadrar montos.'),
    tabs('conciliacion', [['revision', 'Revisión rápida de facturas'], ['propuestas', 'Propuestas', props.filter((p) => p.tipo === 'Exacta única' || p.sugerida).length], ['pendientes', 'Facturas sin OC', pend.length], ['oc', 'Órdenes de compra', Object.keys(M.ocs).length], ['asoc', 'Asociaciones confirmadas', M.assocs.length + M.assocsHuerfanas.length], ['docs', 'Documentos e imputación', Object.keys(M.facts).length]]),
    t === 'revision' ? vistaRevision() : t === 'propuestas' ? vistaPropuestas(props) : t === 'pendientes' ? vistaPendientes(pend) : t === 'oc' ? vistaOCs() : t === 'asoc' ? vistaAsoc() : vistaDocs());
};
function anulTxt(f) {
  const M = S.M;
  if (f.anulada) return [h('br'), badge(f.ncAnula ? 'Anulada con ' + docTxt(M.facts[f.ncAnula]) : 'Anulada con NC', 'bad')];
  if (f.anulaA) return [h('br'), h('small', { class: 'mute' }, 'Anula ' + docTxt(M.facts[f.anulaA]))];
  return '';
}
/** Revisión rápida: una fila por factura con OC, cuenta contable y mes del flujo editables en la misma fila. */
function vistaRevision() {
  const M = S.M;
  const st = (S.f.rev = S.f.rev || { libro: '', fil: 'todas' });
  const libros = [...new Set(Object.values(M.facts).map((f) => f.periodo))].sort();
  const info = (f) => {
    const partes = Core.partesFactura(M, f);
    const ctas = [...new Set(partes.map((p) => p.cuenta))];
    const items = [...new Set(partes.map((p) => p.item).filter(Boolean))];
    const tipos = [...new Set(partes.map((p) => p.tipo).filter(Boolean))];
    const origen = [...new Set(partes.map((p) => p.origen))];
    const ed = S.edits.fact[f.key] || {};
    const varios = ctas.some((c) => M.plan.filter((p) => p.cuenta === c).length > 1);
    return { ctas, items, tipos, origen, sinCla: ctas.includes('SIN CLASIFICAR'), porConfirmar: varios && !ed.item };
  };
  const rows = Object.values(M.facts).filter((f) => {
    if (st.libro && f.periodo !== st.libro) return false;
    if (st.fil === 'sincla') return f.enFlujo && info(f).sinCla;
    if (st.fil === 'sinoc') return f.enFlujo && !f.assocs.length && !(f.ocExternas || []).length;
    if (st.fil === 'conoc') return f.assocs.length || (f.ocExternas || []).length;
    if (st.fil === 'excl') return !f.enFlujo;
    if (st.fil === 'anul') return f.anulada || f.anulaA;
    if (st.fil === 'conf') return f.enFlujo && info(f).porConfirmar;
    return true;
  }).map((f) => Object.assign({ f }, info(f))).sort((a, b) => (a.f.fDoc < b.f.fDoc ? -1 : a.f.fDoc > b.f.fDoc ? 1 : 0));
  const guardarCuenta = async (r, v) => {
    const f = r.f;
    v = String(v || '').trim();
    const ed = Object.assign({}, S.edits.fact[f.key] || {});
    const antes = r.ctas.join(', ');
    if (!v) { delete ed.cuenta; delete ed.item; delete ed.forzar; } else { ed.cuenta = v; ed.item = ''; ed.forzar = f.assocs.length > 0; }
    await guardarEdits('fact', [{ key: f.key, value: ed }], { mod: 'Documentos', acc: v ? 'Asigna cuenta contable (revisión rápida)' : 'Quita cuenta manual (revisión rápida)', clave: `${docTxt(f)} ${f.razon}`, antes, despues: v || 'según OC / reglas' });
  };
  const guardarMes = async (f, v) => {
    const ed = Object.assign({}, S.edits.fact[f.key] || {});
    if (v === f.periodo) delete ed.mes; else ed.mes = v;
    await guardarEdits('fact', [{ key: f.key, value: ed }], { mod: 'Documentos', acc: 'Cambia mes del flujo (revisión rápida)', clave: `${docTxt(f)} ${f.razon}`, antes: f.mesImput, despues: v });
  };
  const ocCell = (r) => {
    const f = r.f;
    const ocs = f.assocs.map((a) => a.oc);
    if (ocs.length) return h('span', null, ocs.map((n, i) => [i ? ' / ' : '', h('button', { class: 'link', onclick: () => M.ocs[n] && ocDialog(M.ocs[n]) }, 'OC ' + n)]));
    if ((f.ocExternas || []).length) return h('small', null, 'OC ' + f.ocExternas.join(' / ') + ' (no cargada)');
    if (f.sinOC) return h('small', { class: 'mute' }, 'No requiere OC');
    if (!f.enFlujo) return h('small', { class: 'mute' }, '—');
    return S.puedeEditar && !f.esBH ? h('button', { class: 'sm', onclick: () => asociarDialog(f) }, 'Sin OC · Asociar…') : h('small', null, 'Sin OC');
  };
  const cuentaCell = (r) => {
    const f = r.f;
    if (!f.enFlujo) return h('small', { class: 'mute' }, 'Fuera del flujo');
    const manual = !!(S.edits.fact[f.key] || {}).cuenta;
    const actual = r.ctas.length === 1 && r.ctas[0] !== 'SIN CLASIFICAR' ? r.ctas[0] : '';
    if (!S.puedeEditar) return r.ctas.join(', ');
    const inp = selCuenta(manual ? S.edits.fact[f.key].cuenta : actual, { 'aria-label': 'Cuenta contable', class: 'cta' + (r.sinCla ? ' falta' : '') + (manual ? ' cambiado' : ''), placeholder: r.ctas.length > 1 ? 'Varias: ' + r.ctas.join(', ') : 'Sin cuenta' });
    inp.addEventListener('change', () => { const v = inp.value.trim(); if (v === (manual ? S.edits.fact[f.key].cuenta : actual)) return; guardarCuenta(r, v); });
    return inp;
  };
  const guardarItem = async (r, idx) => {
    const f = r.f;
    const ed = Object.assign({}, S.edits.fact[f.key] || {});
    const p = idx === '' ? null : M.plan[Number(idx)];
    if (!p) { delete ed.item; delete ed.cuenta; delete ed.tipoCosto; delete ed.forzar; }
    else { ed.item = p.item; ed.cuenta = p.cuenta; ed.tipoCosto = p.tipo; ed.forzar = f.assocs.length > 0; }
    await guardarEdits('fact', [{ key: f.key, value: ed }], { mod: 'Documentos', acc: p ? 'Asigna ítem del presupuesto (revisión rápida)' : 'Quita ítem manual (revisión rápida)', clave: `${docTxt(f)} ${f.razon}`, antes: r.items.join(' / '), despues: p ? `${p.item} · ${p.cuenta} · ${p.tipo}` : 'según OC / reglas' });
  };
  const itemCell = (r) => {
    const f = r.f;
    if (!f.enFlujo) return '';
    const ed = S.edits.fact[f.key] || {};
    const txt = h('small', { class: 'mute' }, (r.items.join(' / ') || (r.sinCla ? 'Sin clasificar' : '')) + (r.tipos.length ? ' · ' + r.tipos.join('/') : ''));
    if (!S.puedeEditar) return txt;
    const cur = ed.item ? M.plan.findIndex((p) => p.item === ed.item && (!ed.tipoCosto || p.tipo === ed.tipoCosto)) : -1;
    const sel = h('select', { 'aria-label': 'Ítem del presupuesto', class: 'itm' + (cur >= 0 ? ' cambiado' : ''), onchange: (e) => guardarItem(r, e.target.value) },
      h('option', { value: '' }, cur >= 0 ? '— Volver a OC / regla —' : 'Elegir ítem…'),
      ['Fijo', 'Variable'].map((t) => h('optgroup', { label: t }, M.plan.map((p, i) => [p, i]).filter(([p]) => (p.tipo || 'Variable') === t).sort((a, b) => a[0].orden - b[0].orden).map(([p, i]) => h('option', { value: String(i), selected: i === cur }, p.item + ' · ' + p.cuenta)))));
    return h('div', null, txt, h('br'), sel);
  };
  const mesCell = (r) => {
    const f = r.f;
    if (f.repartida) return h('button', { class: 'link', onclick: () => factDialog(f) }, 'Repartida (' + f.imputaciones.length + ' meses)');
    if (!S.puedeEditar) return Core.mesLabel(f.mesImput);
    return selMes(f.mesImput, (v) => guardarMes(f, v), { 'aria-label': 'Mes del flujo', class: f.mesImput !== f.periodo ? 'cambiado' : '' });
  };
  return h('div', null,
    h('div', { class: 'aviso info' }, 'Una fila por factura. Elija a mano el ítem del presupuesto (fija la cuenta y el tipo Fijo/Variable), o escriba solo la cuenta contable, y el mes en que entra al flujo. Se guarda al cambiar el campo y queda en el historial. Si la factura tiene OC, lo elegido aquí reemplaza la clasificación de las líneas de la OC para esa factura. Por defecto manda la cuenta contable del producto (maestro); el filtro "Cuenta con varios ítems" muestra las facturas cuya cuenta comparte ítems en el presupuesto, por si quiere precisarlas.'),
    tabla([
      { t: 'Fecha factura', v: (r) => r.f.fDoc, r: (r) => fdate(r.f.fDoc) },
      { t: 'Documento', v: (r) => docTxt(r.f) + (r.f.anulada ? ' anulada' : ''), r: (r) => h('span', null, h('button', { class: 'link', onclick: () => factDialog(r.f) }, docTxt(r.f)), anulTxt(r.f)) },
      { t: 'Proveedor', v: (r) => r.f.razon + ' ' + r.f.rut, r: (r) => h('span', null, r.f.razon, h('br'), h('small', { class: 'mute' }, r.f.rut + ' · ' + r.f.clase)) },
      { t: 'Neto', v: (r) => r.f.netoDoc, num: true, sum: true },
      { t: 'Orden de compra', v: (r) => r.f.assocs.map((a) => a.oc).join(' / ') || (r.f.sinOC ? 'No requiere' : 'Sin OC'), r: ocCell },
      { t: 'Cuenta contable', v: (r) => r.ctas.join(', '), r: cuentaCell },
      { t: 'Ítem del presupuesto', v: (r) => r.items.join(' / '), r: itemCell },
      { t: 'Mes del flujo', v: (r) => r.f.mesImput, r: mesCell },
    ], rows, { id: 'revision', totales: true, pagina: 50, placeholder: 'Buscar proveedor, RUT, folio, OC o cuenta…', vacio: 'No hay facturas con este filtro.', rowClass: (r) => (r.f.enFlujo && r.sinCla ? 'warnrow' : !r.f.enFlujo ? 'mute' : ''),
      tools: [h('select', { 'aria-label': 'Libro', onchange: (e) => { st.libro = e.target.value; render(); } }, h('option', { value: '' }, 'Todos los libros'), libros.map((m) => h('option', { value: m, selected: m === st.libro }, 'Libro ' + Core.mesLabel(m)))),
        h('select', { 'aria-label': 'Filtro', onchange: (e) => { st.fil = e.target.value; render(); } }, [['todas', 'Todas las facturas'], ['sincla', 'Sin cuenta contable'], ['sinoc', 'Sin OC'], ['conoc', 'Con OC'], ['conf', 'Cuenta con varios ítems en el presupuesto'], ['excl', 'Fuera del flujo'], ['anul', 'Anuladas con nota de crédito']].map(([v, t]) => h('option', { value: v, selected: v === st.fil }, t)))] }));
}
function vistaPropuestas(props) {
  const M = S.M;
  const modo = S.f.propModo || 'exactas';
  const rows = props.filter((p) => (modo === 'exactas' ? p.tipo === 'Exacta única' : p.tipo !== 'Exacta única' && p.sugerida)).map((p) => {
    const f = M.facts[p.fact], oc = M.ocs[modo === 'exactas' ? p.exactas[0].oc : p.sugerida];
    return { p, f, oc, regla: modo === 'exactas' ? p.exactas[0].regla : 'Orden cronológico entre ' + p.exactas.length + ' OC exactas' };
  });
  const sel = (S.f['propSel' + modo] = S.f['propSel' + modo] || selector((r) => r.p.fact));
  return h('div', null,
    h('div', { class: 'aviso info' }, modo === 'exactas' ? 'Cada factura tiene una sola OC del mismo RUT con el mismo monto, y esa OC no coincide con otra factura. Revise y confirme.' : 'Facturas con varias OC del mismo monto (servicios repetidos). Se sugiere emparejar por fecha. Revise cada una antes de confirmar.'),
    tabla([
      { t: 'Documento', v: (r) => docTxt(r.f) }, { t: 'Proveedor', v: (r) => r.f.razon }, { t: 'Fecha doc.', v: (r) => r.f.fDoc, r: (r) => fdate(r.f.fDoc) }, { t: 'Libro', v: (r) => Core.mesLabel(r.f.periodo) },
      { t: 'Neto doc.', v: (r) => r.f.netoDoc, num: true }, { t: 'Total doc.', v: (r) => r.f.total, num: true }, { t: 'OC', v: (r) => Number(r.oc.num) }, { t: 'Fecha OC', v: (r) => r.oc.fEmision, r: (r) => fdate(r.oc.fEmision) },
      { t: 'Neto OC', v: (r) => r.oc.netoOC, num: true }, { t: 'Total OC', v: (r) => r.oc.total, num: true }, { t: 'Regla', v: (r) => r.regla },
    ], rows, { id: 'prop' + modo, sel, onRow: (r) => asociarDialog(r.f), vacio: 'No hay propuestas pendientes.',
      tools: [h('select', { 'aria-label': 'Tipo de propuesta', onchange: (e) => { S.f.propModo = e.target.value; render(); } }, [['exactas', 'Exactas únicas'], ['crono', 'Sugeridas por orden cronológico']].map(([v, t]) => h('option', { value: v, selected: v === modo }, t))),
        S.puedeEditar ? h('button', { class: 'primary', onclick: async () => {
          const xs = rows.filter((r) => sel.set.has(r.p.fact));
          if (!xs.length) return toast('Seleccione propuestas (puede marcar todas con la casilla del encabezado).');
          const tot = xs.reduce((t, r) => t + r.f.netoDoc, 0);
          if (!(await confirmar('Confirmar asociaciones', `Se confirmarán ${xs.length} asociaciones OC–factura por $ ${fmt(tot)} neto. Ambos documentos quedarán conciliados. Puede deshacer cada una en "Asociaciones confirmadas".`))) return;
          await guardarEdits('assoc', xs.map((r) => { const id = 'a-' + r.f.key + '-' + r.oc.num; return { key: id, value: { id, fact: r.f.key, oc: r.oc.num, monto: r.f.netoDoc - r.f.asignado, origen: modo === 'exactas' ? 'Automática exacta' : 'Sugerida cronológica (confirmada)', regla: r.regla, t: ahora(), u: S.uid } }; }),
            { mod: 'Conciliación', acc: 'Confirma asociaciones ' + (modo === 'exactas' ? 'exactas' : 'cronológicas'), despues: xs.length + ' asociaciones: ' + xs.map((r) => r.f.folio + '→' + r.oc.num).join(', ').slice(0, 400) });
          sel.set.clear();
        } }, 'Confirmar seleccionadas') : null] }));
}
function vistaPendientes(pend) {
  const M = S.M;
  const sit = S.f.pendSit || 'Todas';
  const rows = pend.map((f) => ({ f, p: M.propuestas[f.key] || { tipo: f.sg < 0 ? 'Nota de crédito' : 'Sin OC candidata', exactas: [], aprox: [], abiertas: [] } })).filter((r) => sit === 'Todas' || r.p.tipo === sit);
  return tabla([
    { t: 'Documento', v: (r) => docTxt(r.f) }, { t: 'Proveedor', v: (r) => r.f.razon }, { t: 'RUT', v: (r) => r.f.rut }, { t: 'Fecha', v: (r) => r.f.fDoc, r: (r) => fdate(r.f.fDoc) }, { t: 'Libro', v: (r) => Core.mesLabel(r.f.periodo) },
    { t: 'Neto', v: (r) => r.f.netoDoc, num: true }, { t: 'Total', v: (r) => r.f.totalDoc, num: true }, { t: 'Situación', v: (r) => r.p.tipo, r: (r) => badge(r.p.tipo) },
    { t: 'Candidatas', v: (r) => r.p.exactas.length + r.p.aprox.length + r.p.abiertas.length, num: true }, { t: 'Clasificación sin OC', v: (r) => { const c = Core.clasificacionSinOC(M, r.f); return c.cuenta === 'SIN CLASIFICAR' ? 'Sin clasificar' : c.item || c.cuenta; }, r: (r) => { const c = Core.clasificacionSinOC(M, r.f); return c.cuenta === 'SIN CLASIFICAR' ? badge('Sin clasificar') : h('small', null, (c.item || c.cuenta) + ' · ' + c.origen); } },
  ], rows, { id: 'pend', onRow: (r) => asociarDialog(r.f), totales: true, placeholder: 'Buscar proveedor, RUT o folio…',
    tools: h('select', { 'aria-label': 'Situación', onchange: (e) => { S.f.pendSit = e.target.value; render(); } }, ['Todas', 'Varias alternativas exactas', 'Solo coincidencias aproximadas', 'OC abiertas del proveedor (revisión manual)', 'Sin OC candidata', 'Nota de crédito', 'Exacta única'].map((x) => h('option', { selected: x === sit }, x))) });
}
/** Diálogo para asociar una factura a una o varias OC (con montos), o clasificarla sin OC. */
function asociarDialog(f) {
  const M = S.M;
  const p = M.propuestas[f.key] || { exactas: [], aprox: [], abiertas: [] };
  const elegidas = new Map(); // oc -> monto
  const extra = [];
  const lista = h('div');
  const val = h('div');
  const chk = h('input', { type: 'checkbox' });
  const buscar = h('input', { type: 'search', placeholder: 'Agregar otra OC por número o proveedor…', 'aria-label': 'Buscar OC' });
  const resBus = h('div', { class: 'chips' });
  const cand = () => [].concat(p.exactas.map((x) => [x, 'Exacta']), p.aprox.map((x) => [x, 'Aproximada']), p.abiertas.map((x) => [x, 'Abierta']), extra.map((x) => [x, 'Agregada']));
  const validar = () => {
    const l = [...elegidas.entries()].map(([oc, monto]) => ({ oc, monto: Number(monto) }));
    if (!l.length) { val.replaceChildren(h('p', { class: 'mute' }, 'Seleccione una o más OC.')); return null; }
    const v = Core.validarAsociacion(M, f.key, l);
    val.replaceChildren(...v.errores.map((e) => h('div', { class: 'aviso bad' }, e)), ...v.avisos.map((e) => h('div', { class: 'aviso warn' }, e)), v.avisos.length ? h('label', { class: 'check' }, chk, ' Revisé las diferencias y confirmo la asociación') : '');
    return { l, v };
  };
  const pintar = () => {
    const rows = cand();
    lista.replaceChildren(rows.length ? h('table', { class: 'data' }, h('thead', null, h('tr', null, ['', 'OC', 'Coincidencia', 'Fecha', 'Proveedor', 'Estado', 'Neto OC', 'Ya facturado', 'Saldo', 'Monto a asignar'].map((t) => h('th', null, t)))),
      h('tbody', null, rows.map(([x, tipo]) => {
        const o = M.ocs[x.oc];
        const on = elegidas.has(o.num);
        const monto = h('input', { type: 'number', step: '1', value: on ? elegidas.get(o.num) : '', disabled: !on, class: 'num', 'aria-label': 'Monto', oninput: (e) => { elegidas.set(o.num, e.target.value); validar(); } });
        return h('tr', { class: p.sugerida === o.num ? 'sug' : '' }, h('td', null, h('input', { type: 'checkbox', checked: on, 'aria-label': 'Elegir OC ' + o.num, onchange: (e) => {
          if (e.target.checked) { elegidas.set(o.num, 0); const rep = Core.repartoSugerido(M, f.key, [...elegidas.keys()]); rep.forEach((r) => elegidas.set(r.oc, r.monto)); } else elegidas.delete(o.num);
          pintar();
        } })), h('td', null, o.num), h('td', null, badge(tipo + (x.regla ? ' · ' + x.regla : ''), tipo === 'Exacta' ? 'ok' : 'warn'), p.sugerida === o.num ? h('small', null, ' sugerida por fecha') : ''), h('td', null, fdate(o.fEmision)), h('td', null, o.proveedor),
          h('td', null, o.estado), h('td', { class: 'num' }, fmt(o.netoOC)), h('td', { class: 'num' }, fmt(o.asignado)), h('td', { class: 'num' }, fmt(o.saldo)), h('td', null, monto));
      }))) : h('p', { class: 'mute' }, 'No hay OC candidatas del mismo RUT. Busque una OC abajo o clasifique la factura sin OC.'));
    validar();
  };
  buscar.addEventListener('input', () => {
    const q = Core.normName(buscar.value);
    if (q.length < 2) return resBus.replaceChildren();
    const ya = new Set(cand().map(([x]) => x.oc));
    const found = Object.values(M.ocs).filter((o) => !o.nula && !ya.has(o.num) && (o.num === buscar.value.trim() || Core.normName(o.proveedor).includes(q))).slice(0, 12);
    resBus.replaceChildren(...found.map((o) => h('button', { class: 'chip', onclick: () => { extra.push({ oc: o.num, regla: 'Búsqueda manual', dif: 0 }); buscar.value = ''; resBus.replaceChildren(); pintar(); } }, `OC ${o.num} · ${o.proveedor} · neto ${fmt(o.netoOC)} · saldo ${fmt(o.saldo)}`)));
  });
  pintar();
  const ya = f.assocs.map((a) => h('li', null, `OC ${a.oc} · ${fmt(a.monto)} · ${a.origen}`));
  const clas = Core.clasificacionSinOC(M, f);
  modal(`${tipoDoc(f.tipo)} ${f.folio} · ${f.razon}`, h('div', null,
    h('div', { class: 'kpis small' }, kpi('RUT', f.rut), kpi('Fecha', fdate(f.fDoc)), kpi('Libro', Core.mesLabel(f.periodo)), kpi('Neto + exento', fmt(f.netoDoc)), kpi('IVA', fmt(f.ivaDoc)), kpi('Total', fmt(f.totalDoc)), kpi('Pago', f.estadoPago)),
    ya.length ? h('div', null, h('h3', null, 'Ya asociada a'), h('ul', null, ya), h('p', null, 'Neto libre por asignar: ' + fmt(f.libre))) : null,
    f.ocExternas && f.ocExternas.length ? h('div', { class: 'aviso info' }, 'Asociada a OC que no están en las cargas: ' + f.ocExternas.join(', ')) : null,
    h('h3', null, 'OC candidatas'), lista, buscar, resBus, val,
    h('details', null, h('summary', null, 'Sin OC: clasificación, imputación y exclusión'), h('p', null, 'Clasificación actual sin OC: ', h('b', null, clas.cuenta === 'SIN CLASIFICAR' ? 'Sin clasificar' : (clas.item || '') + ' · ' + clas.cuenta), ' (' + clas.origen + ')'),
      h('button', { onclick: () => factDialog(f) }, 'Editar clasificación, mes de imputación o exclusión…'))),
  S.puedeEditar ? [{ label: 'Confirmar asociación', primary: true, onClick: async () => {
    const r = validar();
    if (!r) { toast('Seleccione al menos una OC.', 'bad'); return false; }
    if (r.v.errores.length) { toast(r.v.errores[0], 'bad'); return false; }
    if (r.v.avisos.length && !chk.checked) { toast('Marque la confirmación de revisión de diferencias.', 'bad'); return false; }
    await guardarEdits('assoc', r.l.map((x) => { const id = 'm-' + f.key + '-' + x.oc + '-' + Date.now().toString(36); return { key: id, value: { id, fact: f.key, oc: x.oc, monto: x.monto, origen: 'Manual', avisos: r.v.avisos, t: ahora(), u: S.uid } }; }),
      { mod: 'Conciliación', acc: 'Asociación manual', clave: `${docTxt(f)} ${f.razon}`, despues: r.l.map((x) => 'OC ' + x.oc + ' $' + fmt(x.monto)).join(', ') });
  } }] : [], { wide: true });
}
/** Ficha de documento: mes de imputación (uno o repartido), clasificación sin OC, exclusión, nota. */
function factDialog(f) {
  const M = S.M, ed = S.edits.fact[f.key] || {};
  const split = (ed.split && ed.split.length ? ed.split : f.repartida ? f.imputaciones : [{ mes: f.mesImput, monto: f.netoDoc }]).map((x) => ({ mes: x.mes, monto: Math.round(x.monto) }));
  const cont = h('div');
  const pintar = () => {
    const sum = split.reduce((t, x) => t + Number(x.monto || 0), 0);
    cont.replaceChildren(h('table', { class: 'data mini' }, h('tbody', null, split.map((x, i) => h('tr', null, h('td', null, selMes(x.mes, (v) => (x.mes = v), { 'aria-label': 'Mes' })), h('td', null, h('input', { type: 'number', class: 'num', value: x.monto, 'aria-label': 'Monto', oninput: (e) => { x.monto = e.target.value; pintar2(); } })), h('td', null, split.length > 1 ? h('button', { class: 'sm', onclick: () => { split.splice(i, 1); pintar(); } }, 'Quitar') : ''))))),
      h('button', { class: 'sm', onclick: () => { split.push({ mes: split[split.length - 1].mes, monto: Math.round(f.netoDoc - sum) }); pintar(); } }, 'Repartir en otro mes'), h('span', { id: 'sumsplit', class: Math.abs(sum - f.netoDoc) > 0.5 ? 'bad' : 'ok' }, ` Suma ${fmt(sum)} de ${fmt(f.netoDoc)}`));
  };
  const pintar2 = () => { const sum = split.reduce((t, x) => t + Number(x.monto || 0), 0); const el = $('#sumsplit'); if (el) { el.textContent = ` Suma ${fmt(sum)} de ${fmt(f.netoDoc)}`; el.className = Math.abs(sum - f.netoDoc) > 0.5 ? 'bad' : 'ok'; } };
  pintar();
  const item = selItem(ed.item || ''), cuenta = selCuenta(ed.cuenta || ''), excl = h('select', null, [['', 'Según reglas (bancos excluidos)'], ['excluir', 'Excluir del flujo'], ['incluir', 'Incluir en el flujo']].map(([v, t]) => h('option', { value: v, selected: v === (ed.excluir ? 'excluir' : ed.incluir ? 'incluir' : '') }, t)));
  const motivo = h('input', { value: ed.motivoExcluir || '' }), nota = h('input', { value: ed.nota || '' });
  const forzar = h('input', { type: 'checkbox', checked: !!ed.forzar });
  const tipoC = h('select', null, [['', 'Según el plan'], ['Fijo', 'Fijo'], ['Variable', 'Variable']].map(([v, t]) => h('option', { value: v, selected: v === (ed.tipoCosto || '') }, t)));
  const partes = Core.partesFactura(M, f);
  modal(`${tipoDoc(f.tipo)} ${f.folio} · ${f.razon}`, h('div', null,
    h('div', { class: 'kpis small' }, kpi('Fecha documento', fdate(f.fDoc)), kpi('Mes del libro', Core.mesLabel(f.periodo)), kpi('Neto', fmt(f.netoDoc)), kpi('Total', fmt(f.totalDoc)), kpi('Pago', f.estadoPago), kpi('En flujo', f.enFlujo ? 'Sí' : 'No – ' + f.exclMotivo)),
    f.assocs.length ? h('p', null, 'OC asociadas: ' + f.assocs.map((a) => a.oc + ' ($' + fmt(a.monto) + ')').join(', ')) : null,
    h('h3', null, 'Mes de imputación presupuestaria'), h('p', { class: 'sub' }, 'No altera el documento: solo indica a qué mes del presupuesto corresponde. Ej.: factura de diciembre por servicios de noviembre.'), cont,
    h('h3', null, 'Clasificación manual (ítem / cuenta contable)'), h('p', { class: 'sub' }, 'Sin marcar la casilla se aplica solo a la parte sin OC (neto sin OC: ' + fmt(f.netoDoc - f.asignado) + '); lo asociado a OC sigue las líneas de la OC. La cuenta se puede escribir a mano.'),
    h('div', { class: 'row' }, campo('Ítem presupuestario', item), campo('Cuenta contable', cuenta), campo('Tipo de costo', tipoC)),
    h('label', { class: 'chk' }, forzar, ' Corrección de emergencia: imputar TODO el documento a esta cuenta/ítem, aunque esté asociado a OC'),
    h('div', { class: 'row' }, campo('Flujo presupuestario', excl), campo('Motivo', motivo)), campo('Nota', nota),
    h('h3', null, 'Cómo entra al control'), h('table', { class: 'data mini' }, h('thead', null, h('tr', null, ['Cuenta', 'Ítem', 'Tipo', 'Monto', 'Origen'].map((t) => h('th', null, t)))), h('tbody', null, partes.map((p) => h('tr', null, h('td', null, p.cuenta), h('td', null, p.item), h('td', null, p.tipo), h('td', { class: 'num' }, fmt(p.monto)), h('td', null, p.origen + (p.oc ? ' ' + p.oc : '')))))),
  ), S.puedeEditar ? [
    f.assocs.length || f.esBH ? null : { label: 'Asociar a OC…', onClick: () => { setTimeout(() => asociarDialog(f), 10); } },
    { label: 'Guardar', primary: true, onClick: async () => {
      const sp = split.map((x) => ({ mes: x.mes, monto: Number(x.monto) }));
      const sum = sp.reduce((t, x) => t + x.monto, 0);
      if (sp.length > 1 && Math.abs(sum - f.netoDoc) > 0.5) { toast('El reparto por meses debe sumar el neto del documento.', 'bad'); return false; }
      const value = Object.assign({}, ed, { item: item.value, cuenta: cuenta.value.trim(), tipoCosto: tipoC.value, forzar: forzar.checked && !!(item.value || cuenta.value.trim()), excluir: excl.value === 'excluir', incluir: excl.value === 'incluir', motivoExcluir: motivo.value.trim(), nota: nota.value.trim() });
      if (sp.length > 1) { value.split = sp; delete value.mes; } else { delete value.split; if (sp[0].mes !== f.periodo) value.mes = sp[0].mes; else delete value.mes; }
      await guardarEdits('fact', [{ key: f.key, value }], { mod: 'Documentos', acc: 'Edita imputación/clasificación', clave: `${docTxt(f)} ${f.razon}`, antes: JSON.stringify(ed), despues: JSON.stringify(value) });
    } }].filter(Boolean) : [], { wide: true });
}
function vistaOCs() {
  const M = S.M;
  const est = S.f.ocEst || 'Todos';
  const rows = Object.values(M.ocs).filter((o) => est === 'Todos' || o.estadoControl === est || o.estadoFact === est);
  return tabla([
    { t: 'Nº OC', v: (o) => Number(o.num) || o.num }, { t: 'Emisión', v: (o) => o.fEmision, r: (o) => fdate(o.fEmision) }, { t: 'Proveedor', v: (o) => o.proveedor }, { t: 'RUT', v: (o) => o.rut || '' },
    { t: 'Estado OC', v: (o) => o.estado, r: (o) => badge(o.estado) }, { t: 'Neto OC', v: (o) => o.netoOC, num: true, sum: true }, { t: 'Facturado', v: (o) => o.asignado, num: true, sum: true }, { t: 'Saldo', v: (o) => o.saldo, num: true, sum: true },
    { t: 'Facturación', v: (o) => o.estadoFact, r: (o) => badge(o.estadoFact) }, { t: 'Pago', v: (o) => o.estadoPago, r: (o) => badge(o.estadoPago) }, { t: 'Control', v: (o) => o.estadoControl, r: (o) => badge(o.estadoControl) },
    { t: 'Folios', v: (o) => o.facts.map((a) => M.facts[a.fact].folio).join(' / ') },
  ], rows, { id: 'ocs', onRow: (o) => ocDialog(o), totales: true, placeholder: 'Buscar Nº OC, proveedor, RUT o folio…',
    tools: h('select', { 'aria-label': 'Estado', onchange: (e) => { S.f.ocEst = e.target.value; render(); } }, ['Todos', 'Pagada contra factura', 'Pendiente de pago contra factura', 'Parcialmente pagada contra factura', 'Sin factura', 'Facturación parcial', 'Anulada', 'Diferencia por revisar'].map((x) => h('option', { selected: x === est }, x))) });
}
function ocDialog(o) {
  const M = S.M;
  modal('OC ' + o.num + ' · ' + o.proveedor, h('div', null,
    h('div', { class: 'kpis small' }, kpi('Emisión', fdate(o.fEmision)), kpi('Estado OC', o.estado), kpi('RUT', o.rut || 'Sin RUT'), kpi('Neto OC', fmt(o.netoOC)), kpi('Total OC', fmt(o.total)), kpi('Facturado', fmt(o.asignado)), kpi('Saldo', fmt(o.saldo)), kpi('Control', o.estadoControl)),
    o.problemas.length ? h('div', { class: 'aviso warn' }, o.problemas.join(' · ')) : null,
    o.esManual ? h('div', { class: 'aviso' }, 'OC ingresada a mano', o.nota ? ': ' + o.nota : '', '. ', S.puedeEditar ? h('button', { class: 'sm', onclick: () => { document.querySelectorAll('.modal-back').forEach((m) => m.remove()); ocManualDialog(o); } }, 'Editar / anular') : '') : null,
    h('h3', null, 'Líneas'), h('p', { class: 'mute' }, 'La cuenta, el ítem y el mes de cada producto se toman de la factura asociada en el flujo (se cambian en la factura, no aquí).'),
    (() => { const cf = Core.cuentaOCSegunFactura(M, o); const cel = cf.estado === 'Según factura' ? h('span', null, cf.item || '', h('small', { class: 'mute' }, ' ' + cf.cuenta + (cf.tipo ? ' · ' + cf.tipo : ''))) : badge(cf.txt, cf.estado === 'Varias' ? 'warn' : 'bad');
      return h('div', { class: 'scroll' }, h('table', { class: 'data mini' }, h('thead', null, h('tr', null, ['Línea', 'Producto', 'Descripción', 'Cant.', 'P. unit.', 'Neto', 'Ítem y cuenta (según factura)', 'Mes del flujo'].map((t) => h('th', null, t)))),
      h('tbody', null, o.lineas.map((l) => h('tr', null, h('td', null, l.l), h('td', null, l.cod), h('td', null, l.desc), h('td', { class: 'num' }, l.cant), h('td', { class: 'num' }, fmt(l.pu)), h('td', { class: 'num' }, fmt(l.neto)), h('td', null, cel.cloneNode(true)), h('td', null, cf.meses.map(Core.mesLabel).join(' / ')))))));
    })(),
    h('h3', null, 'Facturas asociadas'),
    o.facts.length ? h('table', { class: 'data mini' }, h('thead', null, h('tr', null, ['Documento', 'Fecha', 'Libro', 'Monto asignado', 'Estado pago', 'Origen', ''].map((t) => h('th', null, t)))),
      h('tbody', null, o.facts.map((a) => { const f = M.facts[a.fact]; return h('tr', null, h('td', null, docTxt(f)), h('td', null, fdate(f.fDoc)), h('td', null, Core.mesLabel(f.periodo)), h('td', { class: 'num' }, fmt(a.monto)), h('td', null, badge(f.estadoPago)), h('td', null, a.origen), h('td', null, S.puedeEditar ? h('button', { class: 'sm danger', onclick: () => deshacerAsoc(a) }, 'Quitar') : '')); }))) : h('p', { class: 'mute' }, o.nula ? 'OC anulada: se mantiene como respaldo y no cuenta como compromiso.' : 'Sin facturas asociadas.')), [], { wide: true, cancel: 'Cerrar' });
}
/** Corrección manual de emergencia de la cuenta de una línea de OC. No cambia el archivo cargado ni el maestro de productos. */
function editarLineaOC(o, l) {
  const key = o.num + '|' + l.l;
  const ed = S.edits.linea[key] || {};
  const cuenta = selCuenta(ed.cuenta || ''), item = selItem(ed.item || ''), motivo = h('input', { value: ed.motivo || '', placeholder: 'Ej.: producto mal clasificado en Softland' });
  const tipoC = h('select', null, [['', 'Según el plan'], ['Fijo', 'Fijo'], ['Variable', 'Variable']].map(([v, t]) => h('option', { value: v, selected: v === (ed.tipo || '') }, t)));
  const cerrar = () => document.querySelectorAll('.modal-back').forEach((m) => m.remove());
  modal(`OC ${o.num} · línea ${l.l}`, h('div', null,
    h('p', null, `${l.cod} · ${l.desc} · neto ${fmt(l.neto)}`),
    h('p', { class: 'sub' }, `Cuenta según el maestro: ${(l.manual ? l.cuentaOriginal : l.cuenta) || 'sin cuenta'}. La corrección cambia el compromiso de esta OC y lo facturado contra ella, y queda en el historial. Para corregir todas las OC de un producto, cambie el producto en Productos y cuentas.`),
    h('div', { class: 'row' }, campo('Cuenta contable', cuenta), campo('Ítem presupuestario', item), campo('Tipo de costo', tipoC)), campo('Motivo', motivo)),
  [ed.cuenta || ed.item ? { label: 'Volver a la del maestro', onClick: async () => { await guardarEdits('linea', [{ key, value: null }], { mod: 'Órdenes de compra', acc: 'Quita cuenta manual de línea', clave: `OC ${o.num} línea ${l.l}`, antes: ed.cuenta || ed.item }); cerrar(); } } : null,
    { label: 'Guardar', primary: true, onClick: async () => {
      const value = { cuenta: cuenta.value.trim(), item: item.value, tipo: tipoC.value, motivo: motivo.value.trim(), t: ahora(), u: S.uid };
      if (!value.cuenta && !value.item) { toast('Indique una cuenta o un ítem.', 'bad'); return false; }
      await guardarEdits('linea', [{ key, value }], { mod: 'Órdenes de compra', acc: 'Cuenta manual en línea de OC', clave: `OC ${o.num} línea ${l.l} ${l.cod}`, antes: l.cuenta, despues: value.cuenta || value.item });
      cerrar();
    } }].filter(Boolean));
}
async function deshacerAsoc(a) {
  const f = S.M.facts[a.fact];
  if (!(await confirmar('Quitar asociación', `Se quitará la asociación de ${f ? docTxt(f) + ' ' + f.razon : a.fact} con la OC ${a.oc} por $ ${fmt(a.monto)}. El documento volverá a pendientes. Queda en el historial.`, 'Quitar asociación', true))) return;
  document.querySelectorAll('.modal-back').forEach((m) => m.remove());
  await guardarEdits('assoc', [{ key: a.id, value: Object.assign({}, a, { anulada: true, anuladaT: ahora(), anuladaU: S.uid }) }], { mod: 'Conciliación', acc: 'Quita asociación', clave: (f ? docTxt(f) + ' ' : '') + '→ OC ' + a.oc, antes: fmt(a.monto) });
}
function vistaAsoc() {
  const M = S.M;
  resolverNombres(M.assocs.map((a) => a.u));
  const rows = M.assocs.concat(M.assocsHuerfanas);
  return tabla([
    { t: 'Documento', v: (a) => (M.facts[a.fact] ? docTxt(M.facts[a.fact]) : a.fact) }, { t: 'Proveedor', v: (a) => (M.facts[a.fact] ? M.facts[a.fact].razon : '') }, { t: 'OC', v: (a) => Number(a.oc) || a.oc },
    { t: 'Monto', v: (a) => a.monto, num: true, sum: true }, { t: 'Origen', v: (a) => a.origen }, { t: 'Fecha', v: (a) => a.t || '' }, { t: 'Usuario', v: (a) => S.nombres[a.u] || '' },
    { t: 'Observación', v: (a) => (!M.ocs[a.oc] ? 'OC no está en las cargas' : !M.facts[a.fact] ? 'Documento no está en las cargas' : (a.avisos || []).join(' · ')) },
    { t: '', v: () => '', r: (a) => (S.puedeEditar ? h('button', { class: 'sm danger', onclick: () => deshacerAsoc(a) }, 'Quitar') : '') },
  ], rows, { id: 'asoc', totales: true });
}
function vistaDocs() {
  const M = S.M;
  const fil = S.f.docFil || 'todos';
  const rows = Object.values(M.facts).filter((f) => fil === 'todos' || (fil === 'bh' && f.esBH) || (fil === 'excl' && !f.enFlujo) || (fil === 'imp' && (f.mesImput !== f.periodo || f.repartida)) || (fil === 'nc' && f.sg < 0) || (fil === 'sinoc' && f.sinOC));
  return tabla([
    { t: 'Documento', v: (f) => docTxt(f) }, { t: 'Proveedor', v: (f) => f.razon }, { t: 'Tipo prov.', v: (f) => f.clase }, { t: 'Fecha', v: (f) => f.fDoc, r: (f) => fdate(f.fDoc) }, { t: 'Libro', v: (f) => f.periodo, r: (f) => Core.mesLabel(f.periodo) },
    { t: 'Neto', v: (f) => f.netoDoc, num: true, sum: true }, { t: 'IVA', v: (f) => f.ivaDoc, num: true, sum: true }, { t: 'Total', v: (f) => f.totalDoc, num: true, sum: true },
    { t: 'Mes imputación', v: (f) => f.mesImput, r: (f) => (f.repartida ? h('button', { class: 'link', onclick: () => factDialog(f) }, 'Repartida (' + f.imputaciones.length + ' meses)') : S.puedeEditar ? selMes(f.mesImput, async (v) => {
      const ed = Object.assign({}, S.edits.fact[f.key] || {});
      if (v === f.periodo) delete ed.mes; else ed.mes = v;
      await guardarEdits('fact', [{ key: f.key, value: ed }], { mod: 'Documentos', acc: 'Cambia mes de imputación', clave: `${docTxt(f)} ${f.razon}`, antes: f.mesImput, despues: v });
    }, { 'aria-label': 'Mes de imputación', class: f.mesImput !== f.periodo ? 'cambiado' : '' }) : Core.mesLabel(f.mesImput)) },
    { t: 'OC', v: (f) => f.assocs.map((a) => a.oc).concat(f.ocExternas || []).join(' / ') || (f.sinOC ? 'No requiere' : '') }, { t: 'Pago', v: (f) => f.estadoPago, r: (f) => badge(f.estadoPago) }, { t: 'Flujo', v: (f) => (f.enFlujo ? 'Sí' : 'No – ' + f.exclMotivo), r: (f) => (f.enFlujo ? 'Sí' : badge('No – ' + f.exclMotivo, 'mute')) },
  ], rows, { id: 'docs', onRow: (f) => factDialog(f), totales: true, placeholder: 'Buscar proveedor, RUT o folio…',
    tools: h('select', { 'aria-label': 'Filtro', onchange: (e) => { S.f.docFil = e.target.value; render(); } }, [['todos', 'Todos'], ['imp', 'Con imputación distinta al libro'], ['bh', 'Boletas de honorarios'], ['nc', 'Notas de crédito'], ['sinoc', 'No requieren OC'], ['excl', 'Excluidos del flujo']].map(([v, t]) => h('option', { value: v, selected: v === fil }, t))) });
}

// ───────────────────────── PAGOS ─────────────────────────
V.pagos = () => {
  const M = S.M;
  const t = tabActual('pagos', 'facts');
  const facts = Object.values(M.facts).filter((f) => f.sg > 0);
  const cnt = (e) => facts.filter((f) => f.estadoPago === e).length;
  const pagos = Object.values(M.pagos);
  return h('section', null,
    titulo('Pagos', 'Relación por RUT, tipo de documento y folio. Una OC conciliada no significa que esté pagada: solo cuenta como pagada si el archivo de pagos lo respalda.'),
    M.pagosArchivo ? h('p', { class: 'sub' }, `Estado de pagos según "${M.pagosArchivo}" (cargado el ${fdate(String(M.pagosFecha).slice(0, 10))}).`) : h('div', { class: 'aviso warn' }, 'Aún no hay un Excel de pagos cargado.'),
    h('div', { class: 'kpis' }, kpi('Pagadas', fmt(cnt('Pagada'))), kpi('Parcialmente pagadas', fmt(cnt('Parcialmente pagada'))), kpi('Pendientes', fmt(cnt('Pendiente'))), kpi('Sin registro en pagos', fmt(cnt('Sin registro en pagos')), '', 'acc'),
      kpi('Pagado (archivo)', fmtP(pagos.reduce((t, p) => t + p.pagado, 0))), kpi('Saldo (archivo)', fmtP(pagos.reduce((t, p) => t + p.saldo, 0)))),
    tabs('pagos', [['facts', 'Documentos y estado de pago', facts.length], ['sinfact', 'Pagos sin documento en libros', M.pagosSinFactura.length], ['banco', 'Movimientos bancarios', M.banco.length]]),
    t === 'facts' ? vistaPagosFacts(facts) : t === 'sinfact' ? vistaPagosSinFact() : tabla([{ t: 'Banco', v: (b) => b.banco }, { t: 'Fecha', v: (b) => b.fecha, r: (b) => fdate(b.fecha) }, { t: 'Descripción', v: (b) => b.desc }, { t: 'Cargo', v: (b) => b.cargo, num: true }, { t: 'Abono', v: (b) => b.abono, num: true }, { t: 'Conciliado', v: (b) => b.conciliado }], M.banco, { id: 'banco', vacio: 'El archivo de pagos no trae hoja de conciliación bancaria.' }));
};
function vistaPagosFacts(facts) {
  const est = S.f.pagEst || 'Todos';
  const rows = facts.filter((f) => est === 'Todos' || f.estadoPago === est);
  return tabla([
    { t: 'Documento', v: (f) => docTxt(f) }, { t: 'Proveedor', v: (f) => f.razon }, { t: 'RUT', v: (f) => f.rut }, { t: 'Fecha', v: (f) => f.fDoc, r: (f) => fdate(f.fDoc) }, { t: 'Libro', v: (f) => Core.mesLabel(f.periodo) },
    { t: 'Total', v: (f) => f.total, num: true, sum: true }, { t: 'Pagado', v: (f) => (f.pago ? f.pagado : 0), num: true, sum: true }, { t: 'NC aplicada', v: (f) => (f.pago ? f.pago.nc : 0), num: true, sum: true }, { t: 'Saldo', v: (f) => f.saldo, num: true, sum: true },
    { t: 'Estado', v: (f) => f.estadoPago, r: (f) => badge(f.estadoPago) }, { t: 'Vencimiento', v: (f) => (f.pago ? f.pago.fVenc : ''), r: (f) => (f.pago ? fdate(f.pago.fVenc) : '') }, { t: 'Fecha pago', v: (f) => f.fechaPago, r: (f) => fdate(f.fechaPago) },
    { t: 'OC', v: (f) => f.assocs.map((a) => a.oc).join(' / ') },
  ], rows, { id: 'pagfacts', totales: true, onRow: (f) => factDialog(f),
    tools: h('select', { 'aria-label': 'Estado', onchange: (e) => { S.f.pagEst = e.target.value; render(); } }, ['Todos', 'Pagada', 'Parcialmente pagada', 'Pendiente', 'Sin registro en pagos', 'Cancelada con NC'].map((x) => h('option', { selected: x === est }, x))) });
}
function vistaPagosSinFact() {
  const M = S.M;
  return h('div', null, h('div', { class: 'aviso info' }, 'Documentos del archivo de pagos que no calzan exactamente con el libro (RUT + tipo + folio). Si hay candidatas del mismo RUT, puede relacionarlas manualmente.'),
    tabla([{ t: 'Proveedor', v: (p) => p.proveedor }, { t: 'RUT', v: (p) => p.rut }, { t: 'Tipo', v: (p) => p.tipoTxt }, { t: 'Folio', v: (p) => p.folio }, { t: 'Fecha', v: (p) => p.fDoc, r: (p) => fdate(p.fDoc) },
      { t: 'Total', v: (p) => p.total, num: true }, { t: 'Pagado', v: (p) => p.pagado, num: true }, { t: 'Saldo', v: (p) => p.saldo, num: true }, { t: 'Estado', v: (p) => p.estado },
      { t: 'Candidatas en libros', v: (p) => p.candidatas.length, r: (p) => (p.candidatas.length && S.puedeEditar ? h('button', { class: 'sm', onclick: () => relacionarPago(p) }, p.candidatas.length + ' posibles…') : '—') }],
    M.pagosSinFactura, { id: 'pagsin', vacio: 'Todos los documentos del archivo de pagos están en los libros cargados.' }));
}
function relacionarPago(p) {
  const M = S.M;
  let elegido = '';
  modal('Relacionar pago ' + p.tipoTxt + ' ' + p.folio, h('div', null, h('p', null, `${p.proveedor} · total ${fmt(p.total)} · ${p.estado}`),
    h('div', null, p.candidatas.map((k) => { const f = M.facts[k]; return h('label', { class: 'check' }, h('input', { type: 'radio', name: 'cand', onchange: () => (elegido = k) }), ` ${tipoDoc(f.tipo)} ${f.folio} · ${fdate(f.fDoc)} · total ${fmt(f.total)} · libro ${Core.mesLabel(f.periodo)}`); }))),
  [{ label: 'Relacionar', primary: true, onClick: async () => {
    if (!elegido) { toast('Elija un documento.', 'bad'); return false; }
    const f = M.facts[elegido];
    await guardarEdits('fact', [{ key: elegido, value: Object.assign({}, S.edits.fact[elegido] || {}, { pagoKey: p.key }) }], { mod: 'Pagos', acc: 'Relaciona pago manualmente', clave: `${docTxt(f)} ${f.razon}`, despues: p.tipoTxt + ' ' + p.folio });
  } }]);
}

// ───────────────────────── CONTROL PRESUPUESTARIO ─────────────────────────
const METRICAS = [['ejecutado', 'Ejecutado (facturado + saldo OC + manual)'], ['comprometido', 'Comprometido OC'], ['facturado', 'Facturado'], ['saldoOC', 'Saldo OC por facturar'], ['manual', 'Gasto manual'], ['pagadoNeto', 'Pagado (equiv. neto)'], ['porPagarNeto', 'Por pagar (equiv. neto)'], ['dif', 'Diferencia comprometido − facturado con OC']];
V.control = () => {
  const M = S.M;
  const meses = Core.mesesDisponibles(M);
  const st = (S.f.ctl = S.f.ctl || { desde: meses[0] || '', hasta: meses[meses.length - 1] || '', tipo: 'Todos', met: 'ejecutado', por: 'item' });
  const cp = Core.controlPresupuestario(M, { desde: st.desde, hasta: st.hasta, conOC: true });
  const rows = cp.rows.filter((r) => st.tipo === 'Todos' || r.tipo === st.tipo);
  const t = tabActual('control', 'matriz');
  const sinCla = Object.values(M.facts).filter((f) => f.enFlujo && Core.partesFactura(M, f).some((p) => p.cuenta === 'SIN CLASIFICAR') && Math.abs(f.netoDoc) > 0);
  const filtros = h('div', { class: 'row filtros' }, campo('Desde', selMes(st.desde, (v) => { st.desde = v; render(); })), campo('Hasta', selMes(st.hasta, (v) => { st.hasta = v; render(); })),
    campo('Tipo de costo', h('select', { onchange: (e) => { st.tipo = e.target.value; render(); } }, ['Todos', 'Fijo', 'Variable', 'Sin tipo'].map((x) => h('option', { selected: x === st.tipo }, x)))));
  const sum = (k) => rows.reduce((a, r) => a + r[k], 0);
  return h('section', null,
    titulo('Control presupuestario', 'La OC es compromiso, la factura gasto documentado y el pago obligación cancelada. Lo facturado contra una OC reemplaza su compromiso: nunca se suman como dos gastos.'),
    filtros,
    h('div', { class: 'kpis' }, kpi('Comprometido OC', fmtP(sum('comprometido'))), kpi('Facturado', fmtP(sum('facturado')), 'con OC ' + fmt(sum('factConOC')) + ' · sin OC ' + fmt(sum('factSinOC'))), kpi('Saldo OC por facturar', fmtP(sum('saldoOC'))), kpi('Gasto manual', fmtP(sum('manual'))), kpi('Ejecutado', fmtP(sum('ejecutado')), '', 'acc'), kpi('Pagado', fmtP(sum('pagadoNeto'))), kpi('Por pagar', fmtP(sum('porPagarNeto')))),
    tabs('control', [['matriz', 'Matriz por mes'], ['detalle', 'Detalle por cuenta', rows.length], ['pendfact', 'OC pendientes de facturación', cp.resumen.ocsPendFact], ['anuladas', 'OC anuladas', cp.resumen.anuladas.n], ['sincla', 'Gastos sin clasificación', sinCla.length], ['excl', 'Excluidos del flujo', cp.resumen.excluidas.n], ['manual', 'Gastos manuales', (M.manuales || []).length]]),
    t === 'matriz' ? matriz(rows, st) : t === 'detalle' ? detalleControl(rows) : t === 'pendfact' ? vistaPendFact(st) : t === 'anuladas' ? vistaAnuladas() : t === 'sincla' ? vistaSinCla(sinCla) : t === 'excl' ? vistaExcluidos() : vistaManuales());
};
function matriz(rows, st) {
  const meses = [...new Set(rows.map((r) => r.mes))].sort();
  const val = (r) => (st.met === 'dif' ? r.comprometido - r.factConOC : r[st.met]);
  const grupos = {};
  rows.forEach((r) => { const k = st.por === 'item' ? r.tipo + '|' + r.item : r.tipo + '|' + r.cuenta; (grupos[k] = grupos[k] || { tipo: r.tipo, label: st.por === 'item' ? r.item : r.cuenta + ' ' + r.descCuenta, cuenta: r.cuenta, item: r.item, rs: [] }).rs.push(r); });
  const orden = (g) => { const p = S.M.plan.find((x) => x.item === g.item) || S.M.planPorCuenta[g.cuenta]; return p ? p.orden : 99999; };
  const gs = Object.values(grupos).sort((a, b) => (a.tipo < b.tipo ? -1 : a.tipo > b.tipo ? 1 : orden(a) - orden(b)));
  const tipos = [...new Set(gs.map((g) => g.tipo))];
  const cell = (g, m) => g.rs.filter((r) => r.mes === m).reduce((t, r) => t + val(r), 0);
  const tbody = [];
  tipos.forEach((tp) => {
    const gt = gs.filter((g) => g.tipo === tp);
    gt.forEach((g) => tbody.push(h('tr', { class: g.cuenta === 'SIN CLASIFICAR' ? 'warnrow' : '' }, h('td', null, g.label), meses.map((m) => { const v = cell(g, m); return h('td', { class: 'num click', onclick: () => drill(g, m) }, v ? fmt(v) : '·'); }), h('td', { class: 'num b' }, fmt(meses.reduce((t, m) => t + cell(g, m), 0))))));
    tbody.push(h('tr', { class: 'sub' }, h('td', null, 'Total ' + tp), meses.map((m) => h('td', { class: 'num' }, fmt(gt.reduce((t, g) => t + cell(g, m), 0)))), h('td', { class: 'num' }, fmt(gt.reduce((t, g) => t + meses.reduce((a, m) => a + cell(g, m), 0), 0)))));
  });
  tbody.push(h('tr', { class: 'tot' }, h('td', null, 'TOTAL GENERAL'), meses.map((m) => h('td', { class: 'num' }, fmt(gs.reduce((t, g) => t + cell(g, m), 0)))), h('td', { class: 'num' }, fmt(gs.reduce((t, g) => t + meses.reduce((a, m) => a + cell(g, m), 0), 0)))));
  return h('div', null, h('div', { class: 'tbltools' }, h('select', { 'aria-label': 'Métrica', onchange: (e) => { st.met = e.target.value; render(); } }, METRICAS.map(([v, t]) => h('option', { value: v, selected: v === st.met }, t))),
    h('select', { 'aria-label': 'Agrupar', onchange: (e) => { st.por = e.target.value; render(); } }, [['item', 'Por ítem presupuestario'], ['cuenta', 'Por cuenta contable']].map(([v, t]) => h('option', { value: v, selected: v === st.por }, t))), h('small', { class: 'mute' }, 'Haga clic en un monto para ver los documentos que lo respaldan.')),
    rows.length ? h('div', { class: 'scroll' }, h('table', { class: 'data matriz' }, h('thead', null, h('tr', null, h('th', null, st.por === 'item' ? 'Ítem presupuestario' : 'Cuenta'), meses.map((m) => h('th', { class: 'num' }, Core.mesLabel(m))), h('th', { class: 'num' }, 'Total'))), h('tbody', null, tbody))) : h('p', { class: 'vacio' }, 'Sin datos en el rango.'));
}
/** Trazabilidad: documentos que respaldan un monto (grupo × mes). */
function drill(g, mes) {
  const M = S.M;
  const match = (cuenta, item, tipo) => (S.f.ctl.por === 'item' ? (item || (M.planPorCuenta[cuenta] || {}).item || (cuenta === 'SIN CLASIFICAR' ? 'Gastos sin clasificación' : 'Cuenta sin ítem asignado')) === g.item : cuenta === g.cuenta) && ((tipo || (M.planPorCuenta[cuenta] || {}).tipo || 'Sin tipo') === g.tipo);
  const docs = [];
  Object.values(M.facts).forEach((f) => { if (!f.enFlujo) return; f.imputaciones.forEach((imp) => { if (imp.mes !== mes) return; const k = f.netoDoc ? imp.monto / f.netoDoc : 0; Core.partesFactura(M, f).forEach((p) => { if (match(p.cuenta, p.item, p.tipo)) docs.push({ f, p, monto: p.monto * k }); }); }); });
  const mans = (M.manuales || []).filter((x) => x.mes === mes && match(x.cuenta, x.item, x.tipo));
  modal(`${g.label} · ${Core.mesLabel(mes)}`, h('div', null,
    h('h3', null, `Documentos imputados al mes (${docs.length})`),
    docs.length ? h('div', { class: 'scroll' }, h('table', { class: 'data mini' }, h('thead', null, h('tr', null, ['Documento', 'Proveedor', 'Libro SII', 'Mes del flujo', 'Monto', 'Origen', 'OC', 'Pago'].map((t) => h('th', null, t)))),
      h('tbody', null, docs.map((x) => h('tr', { class: 'click', onclick: () => factDialog(x.f) }, h('td', null, docTxt(x.f)), h('td', null, x.f.razon), h('td', null, Core.mesLabel(x.f.periodo)), h('td', null, Core.mesLabel(mes) + (x.f.periodo !== mes ? ' (elegido)' : '')), h('td', { class: 'num' }, fmt(x.monto)), h('td', null, x.p.origen), h('td', null, x.p.oc || ''), h('td', null, badge(x.f.estadoPago))))),
      h('tfoot', null, h('tr', null, h('td', { colspan: 4 }, 'Total'), h('td', { class: 'num' }, fmt(docs.reduce((t, x) => t + x.monto, 0))), h('td', { colspan: 3 }))))) : h('p', { class: 'mute' }, '—'),
    mans.length ? [h('h3', null, 'Gastos manuales'), h('ul', null, mans.map((x) => h('li', null, `${x.desc || x.item} · ${fmt(x.neto)}`)))] : null), [], { wide: true, cancel: 'Cerrar' });
}
function detalleControl(rows) {
  return tabla([
    { t: 'Mes', v: (r) => r.mes, r: (r) => Core.mesLabel(r.mes) }, { t: 'Tipo', v: (r) => r.tipo }, { t: 'Ítem', v: (r) => r.item }, { t: 'Cuenta', v: (r) => r.cuenta }, { t: 'Descripción', v: (r) => r.descCuenta },
    { t: 'Comprometido', v: (r) => r.comprometido, num: true, sum: true }, { t: 'Saldo OC', v: (r) => r.saldoOC, num: true, sum: true }, { t: 'Facturado', v: (r) => r.facturado, num: true, sum: true }, { t: 'Con OC', v: (r) => r.factConOC, num: true, sum: true }, { t: 'Sin OC', v: (r) => r.factSinOC, num: true, sum: true },
    { t: 'Manual', v: (r) => r.manual, num: true, sum: true }, { t: 'Ejecutado', v: (r) => r.ejecutado, num: true, sum: true }, { t: 'IVA', v: (r) => r.iva, num: true, sum: true }, { t: 'Total c/IVA', v: (r) => r.totalDoc, num: true, sum: true }, { t: 'Pagado', v: (r) => r.pagadoNeto, num: true, sum: true }, { t: 'Por pagar', v: (r) => r.porPagarNeto, num: true, sum: true },
  ], rows, { id: 'ctldet', totales: true, pagina: 200, onRow: (r) => drill({ label: r.item + ' · ' + r.cuenta, cuenta: r.cuenta, item: r.item, tipo: r.tipo }, r.mes) });
}
function vistaPendFact(st) {
  const M = S.M;
  const rows = Object.values(M.ocs).filter((o) => !o.nula && o.saldo > M.cfg.tolerancia && (!st.desde || o.mes >= st.desde) && (!st.hasta || o.mes <= st.hasta));
  return tabla([{ t: 'Nº OC', v: (o) => Number(o.num) }, { t: 'Emisión', v: (o) => o.fEmision, r: (o) => fdate(o.fEmision) }, { t: 'Proveedor', v: (o) => o.proveedor }, { t: 'Neto OC', v: (o) => o.netoOC, num: true, sum: true }, { t: 'Facturado', v: (o) => o.asignado, num: true, sum: true }, { t: 'Saldo', v: (o) => o.saldo, num: true, sum: true }, { t: 'Estado', v: (o) => o.estadoFact, r: (o) => badge(o.estadoFact) }], rows, { id: 'pendfact', totales: true, onRow: ocDialog });
}
function vistaAnuladas() {
  return tabla([{ t: 'Nº OC', v: (o) => Number(o.num) }, { t: 'Emisión', v: (o) => o.fEmision, r: (o) => fdate(o.fEmision) }, { t: 'Proveedor', v: (o) => o.proveedor }, { t: 'Neto', v: (o) => o.netoOC, num: true, sum: true }, { t: 'Total', v: (o) => o.total, num: true, sum: true }], Object.values(S.M.ocs).filter((o) => o.nula), { id: 'anul', totales: true, onRow: ocDialog, vacio: 'No hay OC anuladas.' });
}
function vistaSinCla(list) {
  const M = S.M;
  const sel = (S.f.sinclaSel = S.f.sinclaSel || selector((f) => f.key));
  const itemB = selItem('', { 'aria-label': 'Ítem para los seleccionados' });
  return h('div', null, h('div', { class: 'aviso info' }, 'Documentos (o la parte sin OC) que aún no tienen cuenta. Clasifíquelos uno a uno, por proveedor (Proveedores → Reglas) o en bloque con el ítem de abajo.'),
    tabla([{ t: 'Documento', v: (f) => docTxt(f) }, { t: 'Proveedor', v: (f) => f.razon }, { t: 'RUT', v: (f) => f.rut }, { t: 'Libro', v: (f) => Core.mesLabel(f.periodo) }, { t: 'Neto sin clasificar', v: (f) => f.netoDoc - f.asignado, num: true, sum: true },
      { t: 'Sugerencia por OC del proveedor', v: (f) => { const c = Core.cuentaSugeridaProveedor(M, f.rut); return c ? c.cuenta + ' (' + Math.round(c.share * 100) + '%)' : ''; } }],
    list, { id: 'sincla', sel, totales: true, onRow: factDialog,
      tools: S.puedeEditar ? [itemB, h('button', { class: 'primary', onclick: async () => {
        const fs = list.filter((f) => sel.set.has(f.key));
        if (!fs.length || !itemB.value) return toast('Seleccione documentos y un ítem.');
        if (!(await confirmar('Clasificar documentos', `${fs.length} documentos quedarán en el ítem "${itemB.value}".`))) return;
        await guardarEdits('fact', fs.map((f) => ({ key: f.key, value: Object.assign({}, S.edits.fact[f.key] || {}, { item: itemB.value }) })), { mod: 'Documentos', acc: 'Clasifica en bloque', despues: itemB.value + ' · ' + fs.length + ' documentos' });
        sel.set.clear();
      } }, 'Clasificar seleccionados')] : null }));
}
function vistaExcluidos() {
  return tabla([{ t: 'Documento', v: (f) => docTxt(f) }, { t: 'Proveedor', v: (f) => f.razon }, { t: 'Libro', v: (f) => Core.mesLabel(f.periodo) }, { t: 'Neto', v: (f) => f.netoDoc, num: true, sum: true }, { t: 'Total', v: (f) => f.totalDoc, num: true, sum: true }, { t: 'Motivo', v: (f) => f.exclMotivo }],
    Object.values(S.M.facts).filter((f) => !f.enFlujo), { id: 'excl', totales: true, onRow: factDialog, vacio: 'No hay documentos excluidos.' });
}
function vistaManuales() {
  const M = S.M;
  resolverNombres((M.manuales || []).map((g) => g.u));
  const manualItems = M.plan.filter((p) => p.manual).map((p) => p.item);
  return h('div', null,
    h('div', { class: 'aviso info' }, 'Gastos sin documento en el libro de compras que se ingresan a mano: mano de obra fija y variable, contribuciones, Microsoft, seguros. ', manualItems.length ? 'Ítems marcados como manuales: ' + manualItems.join(', ') + '.' : 'Puede marcar ítems como "manuales" en Productos y cuentas → Plan presupuestario.'),
    tabla([{ t: 'Mes', v: (g) => g.mes, r: (g) => Core.mesLabel(g.mes) }, { t: 'Tipo', v: (g) => g.tipo }, { t: 'Ítem', v: (g) => g.item || '' }, { t: 'Cuenta', v: (g) => g.cuenta }, { t: 'Descripción', v: (g) => g.desc || '' }, { t: 'Neto', v: (g) => g.neto, num: true, sum: true }, { t: 'Pagado', v: (g) => g.pagado, num: true, sum: true }, { t: 'Respaldo', v: (g) => g.respaldo || '' }, { t: 'Ingresado por', v: (g) => S.nombres[g.u] || '' }],
      M.manuales || [], { id: 'manuales', totales: true, onRow: (g) => editarManual(g), vacio: 'Aún no hay gastos manuales.',
        tools: S.puedeEditar ? [h('button', { class: 'primary', onclick: () => editarManual(null) }, 'Nuevo gasto manual'), h('label', { class: 'btn' }, 'Importar desde Excel', h('input', { type: 'file', accept: '.xlsx,.xls,.csv', class: 'sr', onchange: (e) => importarManuales(e.target.files[0]) }))] : null }));
}
function editarManual(g) {
  const mes = selMes(g ? g.mes : (S.f.ctl && S.f.ctl.hasta) || hoyISO().slice(0, 7), () => {});
  const item = selItem(g ? g.item : ''), desc = h('input', { value: g ? g.desc || '' : '' }), neto = h('input', { type: 'number', value: g ? g.neto : '', class: 'num' }), pagado = h('input', { type: 'number', value: g ? g.pagado : '', class: 'num' }), resp = h('input', { value: g ? g.respaldo || '' : '', placeholder: 'Ej.: Libro de remuneraciones nov-2026' });
  modal(g ? 'Gasto manual' : 'Nuevo gasto manual', h('div', null, h('div', { class: 'row' }, campo('Mes presupuestario', mes), campo('Ítem presupuestario', item)), campo('Descripción', desc), h('div', { class: 'row' }, campo('Monto neto', neto), campo('Pagado', pagado, 'Solo si tiene respaldo del pago.')), campo('Respaldo', resp)),
  S.puedeEditar ? [
    g ? { label: 'Eliminar', danger: true, onClick: async () => { if (!(await confirmar('Eliminar gasto manual', 'El gasto deja de contar en el control. Queda en el historial.', 'Eliminar', true))) return false; await guardarEdits('manual', [{ key: g.id, value: Object.assign({}, S.edits.manual[g.id], { anulado: true }) }], { mod: 'Gastos manuales', acc: 'Elimina gasto manual', clave: g.item + ' ' + g.mes, antes: fmt(g.neto) }); } } : null,
    { label: 'Guardar', primary: true, onClick: async () => {
      if (!item.value || !Number(neto.value)) { toast('Ítem y monto son obligatorios.', 'bad'); return false; }
      const id = g ? g.id : 'g' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
      const value = { id, mes: mes.value, item: item.value, desc: desc.value.trim(), neto: Number(neto.value), pagado: Number(pagado.value) || 0, respaldo: resp.value.trim(), t: ahora(), u: S.uid };
      await guardarEdits('manual', [{ key: id, value }], { mod: 'Gastos manuales', acc: g ? 'Edita gasto manual' : 'Ingresa gasto manual', clave: value.item + ' ' + value.mes, antes: g ? fmt(g.neto) : '', despues: fmt(value.neto) });
    } }].filter(Boolean) : []);
}
async function importarManuales(file) {
  if (!file) return;
  try {
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    const out = [];
    wb.SheetNames.forEach((n) => {
      const rows = Core.grid(XLSX, wb.Sheets[n]);
      const hi = rows.findIndex((r) => (r || []).map(Core.normName).some((x) => x === 'ITEM' || x === 'ITEM PRESUPUESTARIO'));
      if (hi < 0) return;
      const hd = rows[hi].map(Core.normName);
      const ci = (re) => hd.findIndex((x) => re.test(x));
      const cMes = ci(/^MES/), cItem = ci(/^ITEM/), cMonto = ci(/MONTO|NETO|IMPORTE/), cDesc = ci(/DESCRIP|DETALLE|GLOSA/), cPag = ci(/^PAGADO/), cAnio = ci(/^ANO$/);
      for (let i = hi + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        if (!r[cItem] || !Core.num(r[cMonto])) continue;
        let mes = Core.monthOf(Core.toISO(r[cMes]));
        if (!mes) { const m = Core.mesFromName(r[cMes]); const y = cAnio >= 0 ? Core.num(r[cAnio]) : new Date().getFullYear(); if (m) mes = y + '-' + String(m).padStart(2, '0'); }
        const pi = S.M.itemACuenta(String(r[cItem]));
        out.push({ mes, item: pi ? pi.item : String(r[cItem]).trim(), desc: cDesc >= 0 ? Core.s(r[cDesc]) : '', neto: Core.num(r[cMonto]), pagado: cPag >= 0 ? Core.num(r[cPag]) : 0, valido: !!mes && !!pi });
      }
    });
    if (!out.length) return toast('No se encontraron filas con columnas Mes, Ítem y Monto.', 'bad');
    modal('Importar gastos manuales', h('div', null, h('p', null, `${out.filter((x) => x.valido).length} filas válidas de ${out.length}. Las filas sin mes o con un ítem que no está en el plan se omiten.`),
      h('div', { class: 'scroll' }, h('table', { class: 'data mini' }, h('thead', null, h('tr', null, ['Mes', 'Ítem', 'Descripción', 'Monto', 'Válida'].map((t) => h('th', null, t)))), h('tbody', null, out.map((x) => h('tr', null, h('td', null, Core.mesLabel(x.mes)), h('td', null, x.item), h('td', null, x.desc), h('td', { class: 'num' }, fmt(x.neto)), h('td', null, badge(x.valido ? 'Sí' : 'No', x.valido ? 'ok' : 'bad')))))))),
    [{ label: 'Importar válidas', primary: true, onClick: async () => {
      const ok = out.filter((x) => x.valido);
      const base = Date.now().toString(36);
      await guardarEdits('manual', ok.map((x, i) => { const id = 'g' + base + i; return { key: id, value: Object.assign({ id, t: ahora(), u: S.uid, respaldo: file.name }, x) }; }), { mod: 'Gastos manuales', acc: 'Importa gastos manuales', clave: file.name, despues: ok.length + ' filas' });
    } }], { wide: true });
  } catch (e) { toast('No se pudo leer el archivo: ' + e.message, 'bad'); }
}

// ───────────────────────── GENERAR INFORME ─────────────────────────
V.informe = () => {
  const M = S.M;
  const meses = Core.mesesDisponibles(M);
  const anios = [...new Set(meses.map((m) => m.slice(0, 4)))];
  const st = (S.f.inf = S.f.inf || { anio: anios[anios.length - 1] || String(new Date().getFullYear()), hist: true });
  const delAnio = meses.filter((m) => m.startsWith(st.anio));
  if (!st.desde || !st.desde.startsWith(st.anio)) st.desde = delAnio[0] || st.anio + '-01';
  if (!st.hasta || !st.hasta.startsWith(st.anio)) st.hasta = delAnio[delAnio.length - 1] || st.anio + '-12';
  const ocs = Object.values(M.ocs).filter((o) => o.mes >= st.desde && o.mes <= st.hasta);
  const checks = [
    ['Facturas con OC sin cuenta contable (asignar en Facturas con y sin OC)', Object.values(M.facts).filter((f) => f.enFlujo && f.assocs.length && f.imputaciones.some((x) => x.mes >= st.desde && x.mes <= st.hasta) && Core.partesFactura(M, f).some((p) => p.cuenta === 'SIN CLASIFICAR')).length],
    ['Propuestas exactas sin confirmar', Object.values(M.propuestas).filter((p) => p.tipo === 'Exacta única').length],
    ['Facturas con varias OC posibles sin resolver', Object.values(M.propuestas).filter((p) => /Varias/.test(p.tipo)).length],
    ['Proveedores de OC sin RUT o por revisar', Object.values(M.provs).filter((p) => p.estado === 'Sin RUT' || p.estado === 'Revisar').length],
    ['Documentos sin OC sin clasificación', Object.values(M.facts).filter((f) => f.enFlujo && !f.assocs.length && f.imputaciones.some((x) => x.mes >= st.desde && x.mes <= st.hasta) && Core.partesFactura(M, f).some((p) => p.cuenta === 'SIN CLASIFICAR')).length],
    ['OC con diferencia por revisar', ocs.filter((o) => o.estadoControl === 'Diferencia por revisar').length],
  ];
  const hojas = ['FLUJO ORDENES DE COMPRA (facturas con OC por cuenta y mes del flujo, estado de pago y saldo OC sin factura)', 'FLUJO PRESUPUESTARIO', 'OC ' + st.anio, 'Detalle OC por Mes', 'LC <mes> (un libro por mes)', 'Equivalencias', 'PAGOS', 'BOLETAS HONORARIOS Y TERCEROS', 'GASTOS MANUALES', 'CONTROL PRESUPUESTARIO', 'Historial de cambios'];
  return h('section', null,
    titulo('Generar informe', 'Excel consolidado con la estructura de "informe oc.xlsx". Las fórmulas del flujo (SUMIFS, COUNTIFS) se conservan; asociaciones, estados e imputaciones van como valores con su respaldo.'),
    h('div', { class: 'card' }, h('div', { class: 'row' },
      campo('Año', h('input', { type: 'number', class: 'anio', step: 1, min: 1900, value: st.anio, onchange: (e) => { const y = Math.trunc(Number(e.target.value)); if (y >= 1900) { st.anio = String(y); st.desde = st.hasta = ''; } render(); } })),
      campo('Desde', selMes(st.desde, (v) => { st.desde = v; render(); })), campo('Hasta', selMes(st.hasta, (v) => { st.hasta = v; render(); }))),
      h('label', { class: 'check' }, h('input', { type: 'checkbox', checked: st.hist, onchange: (e) => (st.hist = e.target.checked) }), ' Incluir hoja con el historial de cambios'),
      h('h3', null, 'Revisión antes de generar'), h('ul', { class: 'pend' }, checks.map(([t, n]) => h('li', { class: n ? 'on' : 'okk' }, h('span', null, t), h('b', null, n ? fmt(n) : 'OK')))),
      h('p', { class: 'mute' }, 'Los pendientes no impiden generar: quedan visibles en el informe (no se ocultan diferencias ni se fuerzan cuadraturas).'),
      h('h3', null, 'Hojas del informe'), h('p', null, hojas.join(' · ')),
      h('div', { class: 'row' },
        h('button', { class: 'primary big', disabled: !S.imports.length, onclick: (e) => generarInforme(Object.assign({}, st, { gerencia: true }), e.currentTarget) }, 'Informe para gerencia y directorio'),
        h('button', { class: 'big', disabled: !S.imports.length, onclick: (e) => generarInforme(st, e.currentTarget) }, 'Informe completo (respaldo técnico)')),
      h('p', { class: 'mute' }, 'Gerencia y directorio: Resumen (con explicación de cada fila), Flujo presupuestario, Compras con OC, Compras sin OC y OC sin factura. El completo trae además libros de compras, OC con productos, pagos, equivalencias e historial.')));
};
async function generarInforme(st, btn) {
  if (!S.downloads) return toast('Las descargas no están disponibles en esta vista (abra la página en claude.ai).', 'bad');
  btn.disabled = true; const txt = btn.textContent; btn.textContent = 'Generando…';
  try {
    let log = [];
    if (st.hist) { await resolverNombres(S.log.map((e) => e.u)); log = S.log.map((e) => Object.assign({}, e, { u: S.nombres[e.u] || '' })); }
    const wb = st.gerencia ? Informe.construirInformeGerencia(ExcelJS, S.M, { desde: st.desde, hasta: st.hasta }) : Informe.construirInforme(ExcelJS, S.M, { anio: st.anio, desde: st.desde, hasta: st.hasta, log });
    const buf = await wb.xlsx.writeBuffer();
    if (st.gerencia) { await S.downloads.save({ filename: `Informe control presupuestario ${Core.mesLabel(st.desde)}${st.hasta !== st.desde ? ' a ' + Core.mesLabel(st.hasta) : ''}.xlsx`, data: new Blob([buf]) }); await registrar({ mod: 'Informe', acc: 'Genera informe gerencia', clave: `${st.desde} a ${st.hasta}` }); toast('Informe generado.', 'ok'); btn.disabled = false; btn.textContent = txt; return; }
    await S.downloads.save({ filename: `informe oc ${st.anio} (${Core.mesNombre(st.desde).toLowerCase()}-${Core.mesNombre(st.hasta).toLowerCase()}) generado ${hoyISO()}.xlsx`, data: new Blob([buf]) });
    await registrar({ mod: 'Informe', acc: 'Genera informe', clave: `${st.desde} a ${st.hasta}` });
    toast('Informe generado.', 'ok');
  } catch (e) { if (!e || e.code !== 'declined') { console.error(e); toast('No se pudo generar el informe: ' + (e.message || e.code), 'bad'); } }
  btn.disabled = false; btn.textContent = txt;
}

window.addEventListener('hashchange', rutaDesdeHash);
window.addEventListener('DOMContentLoaded', () => {
  S.modo = modoActual();
  armarNav();
  rutaDesdeHash();
  iniciar();
});
