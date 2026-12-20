/* Control presupuestario – vista simple, con la forma del Excel "CRUCE OC CON FC":
 * Flujo (por ítem y mes), Libro de compras (por mes, con Nº OC, cuenta y mes del flujo editables) y Órdenes de compra. */
'use strict';

const VIEWS_SIMPLE = [['flujo', 'Flujo presupuestario'], ['cuentas', 'Detalle por cuenta'], ['libro', 'Libro de compras'], ['cruce', 'Facturas con y sin OC'], ['ordenes', 'Órdenes de compra'], ['boletas', 'Boletas de honorarios'], ['cargar', 'Cargar archivos'], ['informe', 'Descargar Excel']];
const RUTAS_SIMPLE = new Set(VIEWS_SIMPLE.map((v) => v[0]));

function modoActual() { try { return localStorage.getItem('cp-modo') || 'simple'; } catch (e) { return 'simple'; } }
function cambiarModo(m) {
  try { localStorage.setItem('cp-modo', m); } catch (e) { /* sin almacenamiento local: solo esta sesión */ }
  S.modo = m;
  armarNav();
  go(m === 'simple' ? 'flujo' : 'inicio');
}
function armarNav() {
  S.modo = S.modo || modoActual();
  const lista = S.modo === 'simple' ? VIEWS_SIMPLE : VIEWS;
  $('#nav').replaceChildren(
    ...lista.map(([id, t], i) => h('a', { href: '#' + id }, h('span', { class: 'n' }, String(i + 1)), t)),
    h('a', { href: '#historial', class: 'sec' }, 'Historial de cambios'),
    h('button', { class: 'link modo', onclick: () => cambiarModo(S.modo === 'simple' ? 'completo' : 'simple') }, S.modo === 'simple' ? 'Ver todos los módulos →' : '← Volver a la vista simple'));
  render();
}

// ───────────────────────── FLUJO ─────────────────────────
const METRICAS_SIMPLE = [['gasto', 'Gasto del mes (cada factura y boleta en la cuenta y mes elegidos + ingreso manual)'], ['facturado', 'Solo facturado'], ['pagadoNeto', 'Pagado']];
V.flujo = () => {
  const M = S.M;
  const meses = Core.mesesDisponibles(M);
  const st = (S.f.ctl = S.f.ctl || { desde: meses[0] || '', hasta: meses[meses.length - 1] || '', tipo: 'Todos', met: 'ejecutado', por: 'item' });
  st.por = 'item';
  if (meses.length && !st.desde) st.desde = meses[0];
  if (meses.length && !st.hasta) st.hasta = meses[meses.length - 1];
  if (!st.metSimple) { st.met = 'gasto'; st.metSimple = true; }
  if (!METRICAS_SIMPLE.some(([v]) => v === st.met)) st.met = 'gasto';
  const cp = Core.controlPresupuestario(M, { desde: st.desde, hasta: st.hasta });
  const rows = cp.rows;
  const ms = [...new Set(rows.map((r) => r.mes))].sort();
  const val = (r) => r[st.met] || 0;
  // filas como el Excel: Tipo | Ítem | Cuenta | Descripción, en el orden del plan
  const grupos = {};
  rows.forEach((r) => { const k = r.tipo + '|' + r.item + '|' + r.cuenta; (grupos[k] = grupos[k] || { tipo: r.tipo, item: r.item, cuenta: r.cuenta, desc: r.descCuenta, label: r.item, rs: [] }).rs.push(r); });
  const orden = (g) => { const p = M.plan.find((x) => x.item === g.item && x.tipo === g.tipo) || M.plan.find((x) => x.cuenta === g.cuenta); return p ? p.orden : 99999; };
  const ordenTipo = { Fijo: 0, Variable: 1 };
  const gs = Object.values(grupos).filter((g) => g.rs.some((r) => Math.abs(val(r)) > 0.5)).sort((a, b) => (ordenTipo[a.tipo] ?? 2) - (ordenTipo[b.tipo] ?? 2) || orden(a) - orden(b));
  const cell = (g, m) => g.rs.filter((r) => r.mes === m).reduce((t, r) => t + val(r), 0);
  const totTipo = (tp, m) => gs.filter((g) => g.tipo === tp).reduce((t, g) => t + cell(g, m), 0);
  const tipos = [...new Set(gs.map((g) => g.tipo))];
  const tbody = [];
  tipos.forEach((tp) => {
    gs.filter((g) => g.tipo === tp).forEach((g) => tbody.push(h('tr', { class: g.cuenta === 'SIN CLASIFICAR' ? 'warnrow' : '' },
      h('td', null, g.tipo), h('td', null, g.item), h('td', null, g.cuenta), h('td', null, h('small', null, g.desc || '')),
      ms.map((m) => { const v = cell(g, m); return h('td', { class: 'num click', onclick: () => drill(g, m) }, v ? fmt(v) : '·'); }),
      h('td', { class: 'num b' }, fmt(ms.reduce((t, m) => t + cell(g, m), 0))))));
    tbody.push(h('tr', { class: 'sub' }, h('td', { colspan: 4 }, 'Total ' + (tp === 'Fijo' ? 'Costos Fijos' : tp === 'Variable' ? 'Costos Variables' : tp)), ms.map((m) => h('td', { class: 'num' }, fmt(totTipo(tp, m)))), h('td', { class: 'num' }, fmt(ms.reduce((t, m) => t + totTipo(tp, m), 0)))));
  });
  const totGen = (m) => gs.reduce((t, g) => t + cell(g, m), 0);
  tbody.push(h('tr', { class: 'tot' }, h('td', { colspan: 4 }, 'TOTAL GENERAL'), ms.map((m) => h('td', { class: 'num' }, fmt(totGen(m)))), h('td', { class: 'num' }, fmt(ms.reduce((t, m) => t + totGen(m), 0)))));

  // estado de pago de lo comprado con OC: mismas facturas, cuenta y mes del flujo que el informe "Con OC"
  const EPO = Core.estadoPagoOC(M, ms);
  const verDocs = (k, label, m) => {
    const c = EPO.get(k, m);
    if (k === 'sinfact') { modal(label + ' · ' + Core.mesLabel(m), tabla([{ t: 'Nº OC', v: (o) => Number(o.num) || o.num, num: true }, { t: 'Emisión', v: (o) => o.fEmision, r: (o) => fdate(o.fEmision) }, { t: 'Proveedor', v: (o) => o.proveedor }, { t: 'Neto OC', v: (o) => o.netoOC, num: true, sum: true }, { t: 'Facturado', v: (o) => o.asignado, num: true, sum: true }, { t: 'Saldo sin factura', v: (o) => o.saldo, num: true, sum: true }], c.docs.map((n) => M.ocs[n]), { id: 'epo-oc', totales: true, onRow: ocDialog }), [], { wide: true, cancel: 'Cerrar' }); return; }
    const fs = c.docs.map((x) => M.facts[x]);
    const monto = (f) => f.imputaciones.filter((i) => i.mes === m).reduce((t, i) => t + i.monto, 0);
    modal(label + ' · ' + Core.mesLabel(m), tabla([{ t: 'Documento', v: (f) => docTxt(f) }, { t: 'Proveedor', v: (f) => f.razon }, { t: 'Nº OC', v: (f) => f.assocs.map((a) => a.oc).join(', ') }, { t: 'Ítem presupuestario', v: (f) => itemDoc(M, f) }, { t: 'Neto en el mes', v: monto, num: true, sum: true }, { t: 'Estado pago', v: (f) => f.estadoPago, r: (f) => badge(f.estadoPago) }], fs, { id: 'epo-f', totales: true, onRow: factDialog }), [], { wide: true, cancel: 'Cerrar' });
  };

  return h('section', null,
    titulo('Flujo presupuestario', 'Montos netos por ítem del presupuesto y mes. Cada factura y boleta entra en la cuenta contable y el mes que usted eligió en el Libro de compras o en Boletas (pagada o no), más el ingreso manual. Haga clic en un monto para ver los documentos que lo forman.'),
    h('div', { class: 'row filtros' }, campo('Desde', selMes(st.desde, (v) => { st.desde = v; render(); })), campo('Hasta', selMes(st.hasta, (v) => { st.hasta = v; render(); })),
      campo('Qué mostrar', h('select', { onchange: (e) => { st.met = e.target.value; render(); } }, METRICAS_SIMPLE.map(([v, t]) => h('option', { value: v, selected: v === st.met }, t))))),
    h('div', { class: 'card' }, h('h2', null, 'Resumen por tipo de costo'),
      h('table', { class: 'data mini' }, h('thead', null, h('tr', null, h('th', null, ''), ms.map((m) => h('th', { class: 'num' }, Core.mesLabel(m))), h('th', { class: 'num' }, 'Total'))),
        h('tbody', null, ['Fijo', 'Variable'].filter((tp) => tipos.includes(tp)).map((tp) => h('tr', null, h('td', null, 'Total General ' + tp), ms.map((m) => h('td', { class: 'num' }, fmt(totTipo(tp, m)))), h('td', { class: 'num b' }, fmt(ms.reduce((t, m) => t + totTipo(tp, m), 0))))),
          tipos.some((tp) => tp !== 'Fijo' && tp !== 'Variable') ? h('tr', null, h('td', null, 'Sin tipo / sin clasificar'), ms.map((m) => h('td', { class: 'num' }, fmt(tipos.filter((tp) => tp !== 'Fijo' && tp !== 'Variable').reduce((t, tp) => t + totTipo(tp, m), 0)))), h('td', { class: 'num b' }, fmt(ms.reduce((t, m) => t + tipos.filter((tp) => tp !== 'Fijo' && tp !== 'Variable').reduce((a, tp) => a + totTipo(tp, m), 0), 0)))) : null,
          h('tr', { class: 'tot' }, h('td', null, 'TOTAL'), ms.map((m) => h('td', { class: 'num' }, fmt(totGen(m)))), h('td', { class: 'num' }, fmt(ms.reduce((t, m) => t + totGen(m), 0))))))),
    h('div', { class: 'card' }, h('h2', null, 'Estado de pago de las compras con OC'), h('p', { class: 'sub' }, 'Facturas con orden de compra en el mes del flujo que usted eligió, según su estado en la hoja de pagos (como el informe "Con OC"). Aparte, el saldo de las OC que aún no tiene factura, en su mes de emisión. Haga clic en un monto para ver el detalle.'),
      h('table', { class: 'data mini' }, h('thead', null, h('tr', null, h('th', null, 'Estado'), ms.map((m) => h('th', { class: 'num' }, Core.mesLabel(m))), h('th', { class: 'num' }, 'Total'), ms.map((m) => h('th', { class: 'num' }, 'Nº ' + Core.mesNombre(m).slice(0, 3))))),
        h('tbody', null, EPO.estados.map(([k, label]) => h('tr', null, h('td', null, label),
          ms.map((m) => h('td', { class: 'num click', title: 'Ver facturas', onclick: () => verDocs(k, label, m) }, fmt(EPO.get(k, m).monto))),
          h('td', { class: 'num b' }, fmt(ms.reduce((t, m) => t + EPO.get(k, m).monto, 0))),
          ms.map((m) => h('td', { class: 'num' }, fmt(EPO.get(k, m).docs.length))))),
          h('tr', { class: 'tot' }, h('td', null, 'Total facturas con OC'), ms.map((m) => h('td', { class: 'num' }, fmt(EPO.estados.reduce((t, [k]) => t + EPO.get(k, m).monto, 0)))), h('td', { class: 'num' }, fmt(ms.reduce((a, m) => a + EPO.estados.reduce((t, [k]) => t + EPO.get(k, m).monto, 0), 0))), ms.map((m) => h('td', { class: 'num' }, fmt(EPO.estados.reduce((t, [k]) => t + EPO.get(k, m).docs.length, 0))))),
          h('tr', null, h('td', null, EPO.sinFact), ms.map((m) => h('td', { class: 'num click', title: 'Ver OC', onclick: () => verDocs('sinfact', 'OC sin factura', m) }, fmt(EPO.get('sinfact', m).monto))), h('td', { class: 'num b' }, fmt(ms.reduce((t, m) => t + EPO.get('sinfact', m).monto, 0))), ms.map((m) => h('td', { class: 'num' }, fmt(EPO.get('sinfact', m).docs.length))))))),
    h('div', { class: 'card' }, h('h2', null, 'Flujo por ítem del presupuesto'),
      rows.length ? h('div', { class: 'scroll' }, h('table', { class: 'data matriz' }, h('thead', null, h('tr', null, ['Tipo de costo', 'Ítem presupuesto', 'Código cuenta', 'Descripción cuenta'].map((t) => h('th', null, t)), ms.map((m) => h('th', { class: 'num' }, Core.mesLabel(m))), h('th', { class: 'num' }, 'Total'))), h('tbody', null, tbody)))
        : h('p', { class: 'vacio' }, 'Sin datos. Cargue los archivos en "Cargar archivos".')));
};

// ───────────────────────── LIBRO DE COMPRAS ─────────────────────────
async function asignarOCSimple(f, texto, inp) {
  const M = S.M;
  const nuevos = [...new Set(String(texto || '').split(/[^0-9]+/).filter(Boolean))];
  const actuales = f.assocs.map((a) => a.oc);
  const quitar = f.assocs.filter((a) => !nuevos.includes(a.oc));
  const agregar = nuevos.filter((n) => !actuales.includes(n));
  const revertir = () => { inp.value = actuales.join(' / '); };
  if (!quitar.length && !agregar.length) return revertir();
  if (agregar.length > 1) { revertir(); toast('Para repartir una factura entre varias OC use "Asociar…" en la columna Nº OC.'); return asociarDialog(f); }
  if (quitar.length && !(await confirmar('Cambiar OC de la factura', `Se quitará la asociación de ${docTxt(f)} con la OC ${quitar.map((a) => a.oc).join(', ')}${agregar.length ? ` y se asociará a la OC ${agregar[0]}` : ''}. Queda en el historial.`, 'Cambiar'))) return revertir();
  const libre = f.netoDoc - f.assocs.filter((a) => nuevos.includes(a.oc)).reduce((t, a) => t + a.monto, 0);
  let nueva = null;
  if (agregar.length) {
    const v = Core.validarAsociacion(Object.assign({}, M, { facts: Object.assign({}, M.facts, { [f.key]: Object.assign({}, f, { assocs: f.assocs.filter((a) => nuevos.includes(a.oc)) }) }) }), f.key, [{ oc: agregar[0], monto: libre }]);
    if (v.errores.length) { revertir(); toast(v.errores.join(' '), 'bad'); return; }
    if (v.avisos.length && !(await confirmar('Revisar antes de asociar', v.avisos.join(' '), 'Asociar igual'))) return revertir();
    const id = 'm-' + f.key + '-' + agregar[0] + '-' + Date.now().toString(36);
    nueva = { key: id, value: { id, fact: f.key, oc: agregar[0], monto: libre, origen: 'Manual (libro de compras)', avisos: v.avisos, t: ahora(), u: S.uid } };
  }
  const cambios = quitar.map((a) => ({ key: a.id, value: Object.assign({}, S.edits.assoc[a.id] || a, { anulada: true, anuladaT: ahora(), anuladaU: S.uid }) }));
  if (nueva) cambios.push(nueva);
  await guardarEdits('assoc', cambios, { mod: 'Libro de compras', acc: 'Asigna Nº OC', clave: `${docTxt(f)} ${f.razon}`, antes: actuales.join(' / ') || 'Sin OC', despues: nuevos.join(' / ') || 'Sin OC' });
}
async function guardarCampoFact(f, cambio, accion, antes, despues) {
  const ed = Object.assign({}, S.edits.fact[f.key] || {});
  cambio(ed);
  await guardarEdits('fact', [{ key: f.key, value: ed }], { mod: 'Libro de compras', acc: accion, clave: `${docTxt(f)} ${f.razon}`, antes, despues });
}
/** Descripción libre de un documento: se guarda al salir del campo y sale en las descargas. */
function descInput(f) {
  if (!S.puedeEditar) return f.descripcion || '';
  return h('input', { class: 'desc', value: f.descripcion || '', placeholder: 'Agregar descripción…', 'aria-label': 'Descripción de ' + docTxt(f), title: f.descripcion || '',
    onkeydown: (e) => { if (e.key === 'Enter') e.target.blur(); },
    onchange: (e) => { const v = e.target.value.trim(); if (v === (f.descripcion || '')) return; guardarCampoFact(f, (ed) => { ed.desc = v; }, 'Agrega descripción', f.descripcion || '', v); } });
}
V.libro = () => vistaLibro(false);
V.boletas = () => vistaLibro(true);
function vistaLibro(bh) {
  const M = S.M;
  const delTipo = (f) => (bh ? !!f.esBH : !f.esBH);
  const libros = [...new Set(Object.values(M.facts).filter(delTipo).map((f) => f.periodo))].sort();
  const kst = bh ? 'boletas' : 'libro';
  const st = (S.f[kst] = S.f[kst] || { mes: libros[libros.length - 1] || '', fil: 'todas' });
  if (!libros.includes(st.mes)) st.mes = libros[libros.length - 1] || '';
  const fs = Object.values(M.facts).filter((f) => delTipo(f) && f.periodo === st.mes).sort((a, b) => (a.nro || 1e9) - (b.nro || 1e9) || (a.fDoc < b.fDoc ? -1 : 1));
  const info = (f) => { const ps = Core.partesFactura(M, f); return { ctas: [...new Set(ps.map((p) => p.cuenta))], items: [...new Set(ps.map((p) => p.item).filter(Boolean))] }; };
  const rows = fs.map((f) => Object.assign({ f }, info(f))).filter((r) => {
    const f = r.f;
    if (st.fil === 'sinoc') return f.enFlujo && !f.assocs.length && !f.sinOC && !(f.ocExternas || []).length && !f.anulada && f.sg > 0;
    if (st.fil === 'sincta') return f.enFlujo && r.ctas.includes('SIN CLASIFICAR');
    if (st.fil === 'pend') return /Pendiente|Parcial|Sin registro/.test(f.estadoPago);
    return true;
  });
  const n = (fil) => fs.filter((f) => fil(f)).length;
  const ocInput = (r) => {
    const f = r.f;
    if (!f.enFlujo) return h('small', { class: 'mute' }, f.enFlujo ? '' : 'Fuera del flujo');
    if (f.sinOC && !f.assocs.length && !bh) return h('small', { class: 'mute' }, 'No requiere OC');
    const actual = f.assocs.map((a) => a.oc).join(' / ');
    if (!S.puedeEditar) return actual || ((f.ocExternas || []).length ? 'OC ' + f.ocExternas.join(' / ') : 'Sin OC');
    const inp = h('input', { value: actual, class: 'oc' + (actual ? '' : ' falta'), inputmode: 'numeric', placeholder: (f.ocExternas || []).length ? f.ocExternas.join(' / ') + ' (no cargada)' : 'Nº OC', 'aria-label': 'Número de OC', title: 'Escriba el Nº de OC y salga del campo para guardar. Déjelo vacío para quitarla.' });
    inp.addEventListener('change', () => asignarOCSimple(f, inp.value, inp));
    const prop = M.propuestas[f.key];
    const cands = prop ? prop.exactas.concat(prop.aprox || []).map((x) => x.oc).filter((x) => x !== undefined).slice(0, 3) : [];
    return h('div', null, inp, !actual && cands.length ? h('div', null, h('small', { class: 'mute' }, 'Posibles: '), cands.map((c, i) => [i ? ', ' : '', h('button', { class: 'link', onclick: () => { inp.value = c; asignarOCSimple(f, c, inp); } }, c)])) : null);
  };
  const ctaInput = (r) => {
    const f = r.f;
    if (!f.enFlujo) return '';
    const manual = (S.edits.fact[f.key] || {}).cuenta || '';
    const actual = r.ctas.length === 1 && r.ctas[0] !== 'SIN CLASIFICAR' ? r.ctas[0] : '';
    if (!S.puedeEditar) return r.ctas.join(', ');
    const inp = selCuenta(manual || actual, { 'aria-label': 'Cuenta contable', class: 'cta' + (r.ctas.includes('SIN CLASIFICAR') ? ' falta' : '') + (manual ? ' cambiado' : ''), placeholder: r.ctas.length > 1 ? 'Varias' : 'Sin cuenta', title: r.items.join(' / ') });
    inp.addEventListener('change', () => {
      const v = inp.value.trim();
      if (v === (manual || actual)) return;
      guardarCampoFact(f, (ed) => { if (!v) { delete ed.cuenta; delete ed.item; delete ed.forzar; } else { ed.cuenta = v; ed.item = ''; ed.forzar = f.assocs.length > 0; } }, v ? 'Asigna cuenta contable' : 'Quita cuenta manual', r.ctas.join(', '), v || 'según reglas del proveedor');
    });
    return h('div', null, inp, r.items.length ? h('div', null, h('small', { class: 'mute' }, r.items.join(' / '))) : null);
  };
  const mesInput = (r) => {
    const f = r.f;
    if (!f.enFlujo) return '';
    if (f.repartida) return h('button', { class: 'link', onclick: () => factDialog(f) }, 'Repartida');
    if (!S.puedeEditar) return Core.mesLabel(f.mesImput);
    return selMes(f.mesImput, (v) => guardarCampoFact(f, (ed) => { if (v === f.periodo) delete ed.mes; else ed.mes = v; }, 'Cambia mes del flujo', f.mesImput, v), { 'aria-label': 'Mes del flujo', class: f.mesImput !== f.periodo ? 'cambiado' : '' });
  };
  return h('section', null,
    bh ? titulo('Boletas de honorarios', 'Boletas de honorarios recibidas y de terceros, por mes del informe del SII. Igual que las facturas: Nº de OC (si tiene), cuenta contable, descripción y mes en que entra al flujo (monto líquido, lo pagado); se guarda al salir del campo.')
      : titulo('Libro de compras', 'Como las hojas LC del Excel: una fila por documento del SII. Escriba el Nº de OC, la cuenta contable y el mes en que entra al flujo; se guarda al salir del campo.'),
    bh && S.puedeEditar ? h('div', { class: 'row subir-bh' }, [['bh', 'Subir boletas de honorarios (informe SII .xls o PDF)'], ['bte', 'Subir boletas de terceros (informe BTE PDF)']].map(([t, txt]) => {
      const inp = h('input', { type: 'file', accept: '.xls,.xlsx,.csv,.pdf', class: 'sr', onchange: async (e) => {
        const files = [...e.target.files]; if (!files.length) return;
        const st = (S.f.carga = S.f.carga || { tipo: '', periodo: '', pendientes: [] }); st.tipo = t; if (!st.periodo) st.periodo = hoyISO().slice(0, 7);
        toast('Leyendo ' + files.map((x) => x.name).join(', ') + '…');
        await procesarCarga(files); go('cargar');
      } });
      return h('label', { class: 'btn primary' }, inp, txt);
    })) : null,
    !libros.length ? h('p', { class: 'vacio' }, bh ? 'Aún no hay boletas cargadas. Súbalas con los botones de arriba o en Cargar archivos (pasos 4 y 4b).' : 'Aún no hay libros de compras cargados.') : null,
    h('div', { class: 'tabs', role: 'tablist' }, libros.map((m) => h('button', { role: 'tab', class: m === st.mes ? 'on' : '', 'aria-selected': m === st.mes ? 'true' : 'false', onclick: () => { st.mes = m; render(); } }, (bh ? 'BH ' : 'LC ') + Core.mesNombre(m) + (libros.some((x) => x.slice(0, 4) !== m.slice(0, 4)) ? ' ' + m.slice(0, 4) : ''), h('span', { class: 'cnt' }, fmt(Object.values(M.facts).filter((f) => delTipo(f) && f.periodo === m).length))))),
    h('div', { class: 'kpis small' }, kpi('Documentos', fmt(fs.length)), kpi(bh ? 'Bruto del mes' : 'Neto del libro', fmt(fs.reduce((t, f) => t + (bh ? f.total : f.netoDoc), 0))), bh ? kpi('Retenido', fmt(fs.reduce((t, f) => t + (f.retencion || 0), 0))) : null, kpi('Con OC', fmt(n((f) => f.assocs.length))), bh ? kpi('Líquido (va al flujo)', fmt(fs.reduce((t, f) => t + (f.liquido || 0), 0))) : kpi('Sin OC (deberían tener)', fmt(n((f) => f.enFlujo && !f.assocs.length && !f.sinOC && !(f.ocExternas || []).length && !f.anulada && f.sg > 0)), '', 'acc'), kpi('Fuera del flujo', fmt(n((f) => !f.enFlujo)))),
    tabla([
      { t: 'Nro', v: (r) => r.f.nro || '', num: true },
      { t: 'Tipo', v: (r) => docTxt(r.f).split(' ')[0] },
      { t: 'RUT', v: (r) => r.f.rut, r: (r) => h('span', { class: 'nw' }, r.f.rut) },
      { t: 'Razón social', v: (r) => r.f.razon, r: (r) => h('span', null, r.f.razon, r.f.clase === 'Contratista' ? [' ', badge('Contratista', 'warn')] : '', anulTxt(r.f)) },
      { t: 'Folio', v: (r) => String(r.f.folio), r: (r) => h('button', { class: 'link', onclick: () => factDialog(r.f) }, String(r.f.folio)) },
      { t: 'Fecha', v: (r) => r.f.fDoc, r: (r) => h('span', { class: 'nw' }, fdate(r.f.fDoc)) },
      { t: bh ? 'Bruto' : 'Neto', v: (r) => (bh ? r.f.total : r.f.netoDoc), num: true, sum: true },
      ...(bh ? [{ t: 'Retenido', v: (r) => r.f.retencion || 0, num: true, sum: true }, { t: 'Líquido', v: (r) => r.f.liquido || 0, num: true, sum: true }] : [{ t: 'Total', v: (r) => r.f.totalDoc, num: true, sum: true }]),
      { t: 'Nº OC', v: (r) => r.f.assocs.map((a) => a.oc).join(' / '), r: ocInput },
      { t: 'Estado pago', v: (r) => r.f.estadoPago, r: (r) => badge(r.f.estadoPago) },
      { t: 'Cuenta contable', v: (r) => r.ctas.join(', '), r: ctaInput },
      { t: 'Descripción', v: (r) => r.f.descripcion, r: (r) => descInput(r.f) },
      { t: 'Mes del flujo', v: (r) => r.f.mesImput, r: mesInput },
    ], rows, { id: kst + '-' + st.mes, totales: true, pagina: 100, placeholder: 'Buscar RUT, razón social, folio u OC…', vacio: 'No hay documentos con este filtro.', rowClass: (r) => (!r.f.enFlujo ? 'mute' : ''),
      tools: h('select', { 'aria-label': 'Filtro', onchange: (e) => { st.fil = e.target.value; render(); } }, [['todas', 'Todos los documentos']].concat(bh ? [] : [['sinoc', 'Sin OC (deberían tener)']], [['sincta', 'Sin cuenta contable'], ['pend', 'Pendientes de pago']]).map(([v, t]) => h('option', { value: v, selected: v === st.fil }, t))) }));
}

// ───────────────────────── ÓRDENES DE COMPRA ─────────────────────────
V.ordenes = () => {
  const M = S.M;
  const meses = [...new Set(Object.values(M.ocs).map((o) => o.mes))].sort();
  const est = S.f.ordEst || 'Todos';
  const mes = S.f.ordMes || '';
  // mismo estado de pago que el bloque "Estado de pago de las OC" del flujo
  const estPago = (o) => (o.estadoPago === 'Sin factura' ? 'No pagada (sin factura)' : o.estadoPago);
  const rows = Object.values(M.ocs).filter((o) => (est === 'Todos' || estPago(o) === est) && (!mes || o.mes === mes)).sort((a, b) => Number(a.num) - Number(b.num));
  const estados = ['Pagada contra factura', 'Parcialmente pagada contra factura', 'Pendiente de pago contra factura', 'No pagada (sin factura)', 'Anulada'];
  return h('section', null,
    titulo('Órdenes de compra', 'Como la hoja OC del Excel: cada OC con su neto, lo facturado contra ella, el saldo y su estado. Haga clic en una OC para ver sus líneas y facturas.'),
    tabla([
      { t: 'Nº OC', v: (o) => Number(o.num) || o.num, num: true },
      { t: 'Emisión', v: (o) => o.fEmision, r: (o) => h('span', { class: 'nw' }, fdate(o.fEmision)) },
      { t: 'Proveedor', v: (o) => o.proveedor },
      { t: 'Neto OC', v: (o) => o.netoOC, num: true, sum: true },
      { t: 'Facturado', v: (o) => o.asignado, num: true, sum: true },
      { t: 'Saldo', v: (o) => (o.nula ? 0 : o.saldo), num: true, sum: true },
      { t: 'Facturas', v: (o) => o.facts.map((a) => (M.facts[a.fact] ? docTxt(M.facts[a.fact]) : a.fact)).join(', '), r: (o) => h('small', null, o.facts.map((a) => (M.facts[a.fact] ? docTxt(M.facts[a.fact]) : a.fact)).join(', ')) },
      { t: 'Estado de pago', v: (o) => estPago(o), r: (o) => badge(estPago(o)) },
      { t: 'Facturación', v: (o) => o.estadoFact, r: (o) => h('small', { class: 'mute' }, o.estadoFact) },
    ], rows, { id: 'ordenes', onRow: ocDialog, totales: true, pagina: 100, placeholder: 'Buscar Nº OC, proveedor o factura…',
      tools: [h('select', { 'aria-label': 'Mes de emisión', onchange: (e) => { S.f.ordMes = e.target.value; render(); } }, h('option', { value: '' }, 'Todos los meses'), meses.map((m) => h('option', { value: m, selected: m === mes }, Core.mesLabel(m)))),
        h('select', { 'aria-label': 'Estado de pago', onchange: (e) => { S.f.ordEst = e.target.value; render(); } }, ['Todos'].concat(estados).map((x) => h('option', { selected: x === est }, x))),
        S.puedeEditar ? h('button', { class: 'primary', onclick: () => ocManualDialog(null) }, '+ OC manual') : null] }));
};

/** OC ingresada a mano (no viene de Softland). Se guarda aparte; el informe de Softland no se modifica. */
function ocManualDialog(o) {
  const M = S.M;
  const ed = o ? S.edits.ocman[o.num] || {} : {};
  const numIn = h('input', { value: o ? o.num : '', placeholder: 'Ej.: M-001 o el Nº que corresponda', disabled: !!o });
  const fecha = h('input', { type: 'date', value: ed.fEmision || hoyISO() });
  let dl = document.getElementById('dl-provs');
  if (!dl) { dl = h('datalist', { id: 'dl-provs' }); document.body.append(dl); }
  const provs = {};
  Object.values(M.facts).forEach((f) => { if (f.rut && !provs[f.rut]) provs[f.rut] = f.razon; });
  dl.replaceChildren(...Object.entries(provs).map(([r, n]) => h('option', { value: r }, n)));
  const rut = h('input', { list: 'dl-provs', value: ed.rut || '', placeholder: 'Ej.: 76240087-1', autocomplete: 'off' });
  const prov = h('input', { value: ed.proveedor || '', placeholder: 'Razón social' });
  rut.addEventListener('change', () => { const r = Core.normRut(rut.value); if (r) rut.value = r; if (provs[r] && !prov.value.trim()) prov.value = provs[r]; });
  const exenta = h('input', { type: 'checkbox', checked: !!ed.exenta });
  const nota = h('input', { value: ed.nota || '', placeholder: 'Ej.: OC acordada por correo, pendiente de ingresar en Softland' });
  const lineas = (ed.lineas || [{ desc: '', neto: '', cuenta: '' }]).map((x) => Object.assign({}, x));
  const cont = h('div');
  const pintar = () => cont.replaceChildren(h('table', { class: 'data mini' },
    h('thead', null, h('tr', null, ['Descripción', 'Neto', 'Cuenta contable', ''].map((t) => h('th', null, t)))),
    h('tbody', null, lineas.map((x, i) => {
      const cta = selCuenta(x.cuenta || '', { class: 'cta' }); cta.addEventListener('change', () => (x.cuenta = cta.value.trim()));
      return h('tr', null,
        h('td', null, h('input', { value: x.desc || '', oninput: (e) => (x.desc = e.target.value) })),
        h('td', null, h('input', { type: 'number', class: 'num', value: x.neto, oninput: (e) => (x.neto = e.target.value) })),
        h('td', null, cta),
        h('td', null, lineas.length > 1 ? h('button', { class: 'sm', onclick: () => { lineas.splice(i, 1); pintar(); } }, 'Quitar') : ''));
    }))), h('button', { class: 'sm', onclick: () => { lineas.push({ desc: '', neto: '', cuenta: '' }); pintar(); } }, '+ Agregar línea'));
  pintar();
  const cerrar = () => document.querySelectorAll('.modal-back').forEach((m) => m.remove());
  modal(o ? 'OC manual ' + o.num : 'Nueva OC manual', h('div', null,
    h('p', { class: 'sub' }, 'Para OC que no vienen en el informe de Softland. Se cruza con las facturas igual que las demás (por RUT y monto, o asignando el Nº OC en el Libro de compras). Si después Softland trae el mismo número, vale la de Softland.'),
    h('div', { class: 'row' }, campo('Nº OC', numIn), campo('Fecha de emisión', fecha, 'Define el mes del compromiso.')),
    h('div', { class: 'row' }, campo('RUT proveedor', rut), campo('Proveedor', prov)),
    h('label', { class: 'chk' }, exenta, ' OC exenta (sin IVA)'),
    h('h3', null, 'Líneas (montos netos)'), cont,
    campo('Nota', nota)),
  [o ? { label: ed.anulada ? 'Reactivar' : 'Anular', danger: !ed.anulada, onClick: async () => {
      const value = Object.assign({}, ed, { anulada: !ed.anulada, t: ahora(), u: S.uid });
      await guardarEdits('ocman', [{ key: o.num, value }], { mod: 'Órdenes de compra', acc: value.anulada ? 'Anula OC manual' : 'Reactiva OC manual', clave: 'OC ' + o.num });
      cerrar(); } } : null,
    { label: 'Guardar', primary: true, onClick: async () => {
      const n = (o ? o.num : numIn.value.trim()).replace(/\.0$/, '');
      if (!n) { toast('Indique el Nº de OC.', 'bad'); return false; }
      if (!o && M.ocs[n]) { toast('La OC ' + n + ' ya existe' + (M.ocs[n].esManual ? ' como OC manual.' : ' en Softland.'), 'bad'); return false; }
      const r = Core.normRut(rut.value);
      if (!r || !Core.rutValido(r)) { toast('RUT del proveedor no válido.', 'bad'); return false; }
      const ls = lineas.filter((x) => Number(x.neto)).map((x) => ({ desc: (x.desc || '').trim(), neto: Number(x.neto), cuenta: (x.cuenta || '').trim() }));
      if (!ls.length) { toast('Ingrese al menos una línea con monto neto.', 'bad'); return false; }
      if (!fecha.value) { toast('Indique la fecha de emisión.', 'bad'); return false; }
      const value = { num: n, fEmision: fecha.value, rut: r, proveedor: prov.value.trim() || provs[r] || '', exenta: exenta.checked, lineas: ls, nota: nota.value.trim(), anulada: !!ed.anulada, t: ahora(), u: S.uid };
      await guardarEdits('ocman', [{ key: n, value }], { mod: 'Órdenes de compra', acc: o ? 'Edita OC manual' : 'Ingresa OC manual', clave: 'OC ' + n + ' ' + value.proveedor, despues: fmt(ls.reduce((t, x) => t + x.neto, 0)) });
      cerrar();
    } }].filter(Boolean), { wide: true });
}
