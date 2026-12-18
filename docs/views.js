/* Control presupuestario – vistas (módulos del menú). */
'use strict';

const VIEWS = [
  ['inicio', 'Inicio'], ['cargar', 'Cargar archivos'], ['proveedores', 'Proveedores y auxiliares'], ['productos', 'Productos y cuentas'],
  ['conciliacion', 'Conciliación'], ['pagos', 'Pagos'], ['control', 'Control presupuestario'], ['informe', 'Generar informe'],
];
const V = {};

function render() {
  const main = $('#main');
  if (!main) return;
  document.querySelectorAll('#nav a').forEach((a) => a.setAttribute('aria-current', a.getAttribute('href') === '#' + S.route ? 'page' : 'false'));
  const avisos = [];
  if (!S.cargando && !S.persist) avisos.push(h('div', { class: 'aviso bad' }, 'Almacenamiento no disponible en esta vista: lo que cargue o modifique se perderá al cerrar la página. Abra la página desde claude.ai con su cuenta para guardar los datos.'));
  if (!S.puedeEditar) avisos.push(h('div', { class: 'aviso warn' }, 'Tiene acceso de solo lectura: puede revisar y descargar, pero no cargar ni modificar.'));
  if (S.avisoCarga) avisos.push(h('div', { class: 'aviso warn' }, S.avisoCarga));
  if (S.cargando) { main.replaceChildren(...avisos, h('div', { class: 'cargando' }, h('div', { class: 'spin' }), h('p', null, 'Leyendo los datos guardados…'))); return; }
  const fn = V[S.route] || V.inicio;
  let vista;
  try { vista = fn(); } catch (e) { console.error(e); vista = h('div', { class: 'aviso bad' }, 'Error al mostrar este módulo: ' + e.message); }
  main.replaceChildren(...avisos, vista);
}
function rutaDesdeHash() {
  const r = location.hash.slice(1);
  const def = typeof modoActual === 'function' && (S.modo || modoActual()) === 'simple' ? 'flujo' : 'inicio';
  S.route = VIEWS.some((v) => v[0] === r) || r === 'historial' || (typeof RUTAS_SIMPLE !== 'undefined' && RUTAS_SIMPLE.has(r)) ? r : def;
  render();
  window.scrollTo(0, 0);
}
const titulo = (t, sub, extra) => h('header', { class: 'vhead' }, h('div', null, h('h1', null, t), sub ? h('p', { class: 'sub' }, sub) : null), extra || null);
const go = (r) => { location.hash = r; };
const kpi = (label, val, note, kind) => h('div', { class: 'kpi ' + (kind || '') }, h('span', null, label), h('b', null, val), note ? h('small', null, note) : null);
const docTxt = (f) => (f.esBH ? (f.tipo === 'BTE' ? 'BTE ' : 'BH ') : (f.sg < 0 ? 'NC ' : f.tipo === 56 ? 'ND ' : f.tipo === 34 ? 'FE ' : 'F ')) + f.folio;

// ───────────────────────── INICIO ─────────────────────────
V.inicio = () => {
  const M = S.M;
  if (!S.imports.length) {
    return h('section', null, titulo('Control presupuestario', 'Provagro Pack SpA · órdenes de compra, libro de compras SII y pagos en un solo control.'),
      h('div', { class: 'vacio-grande' },
        h('h2', null, 'Empiece cargando sus archivos'),
        h('ol', null, h('li', null, 'Informe consolidado anterior (informe oc.xlsx): trae OC, libros de compras, equivalencias, cuentas y la estructura del flujo.'),
          h('li', null, 'Maestro general Softland: productos y cuentas contables.'), h('li', null, 'OC mensual de Softland, libro de compras del SII, boletas de honorarios y Excel de pagos (CxP).')),
        h('button', { class: 'primary', onclick: () => go('cargar') }, 'Ir a Cargar archivos')));
  }
  const cp = Core.controlPresupuestario(M, { conOC: true });
  const meses = [...new Set(cp.rows.map((r) => r.mes))].sort();
  const porMes = meses.map((m) => { const rs = cp.rows.filter((r) => r.mes === m); const sum = (k) => rs.reduce((t, r) => t + r[k], 0); return { m, comp: sum('comprometido'), fact: sum('facturado'), saldo: sum('saldoOC'), man: sum('manual'), ejec: sum('ejecutado'), pag: sum('pagadoNeto'), pp: sum('porPagarNeto') }; });
  const sel = S.f.inicioMes && meses.includes(S.f.inicioMes) ? S.f.inicioMes : meses[meses.length - 1];
  const cur = porMes.find((x) => x.m === sel) || { comp: 0, fact: 0, ejec: 0, pag: 0, pp: 0, saldo: 0, man: 0 };
  const max = Math.max(1, ...porMes.map((x) => Math.max(x.comp, x.ejec)));
  const facts = Object.values(M.facts), ocs = Object.values(M.ocs);
  const pend = [
    ['Propuestas exactas por confirmar', Object.values(M.propuestas).filter((p) => p.tipo === 'Exacta única').length, () => { S.tab.conciliacion = 'propuestas'; go('conciliacion'); }],
    ['Facturas con varias OC posibles', Object.values(M.propuestas).filter((p) => /Varias/.test(p.tipo)).length, () => { S.tab.conciliacion = 'pendientes'; S.f.pendSit = 'Varias alternativas exactas'; go('conciliacion'); }],
    ['Facturas sin OC ni clasificación', facts.filter((f) => f.enFlujo && !f.conciliada && Core.clasificacionSinOC(M, f).cuenta === 'SIN CLASIFICAR' && Math.abs(f.netoDoc) > 0).length, () => { S.tab.control = 'sincla'; go('control'); }],
    ['OC con diferencias por revisar', ocs.filter((o) => o.estadoControl === 'Diferencia por revisar').length, () => { S.tab.conciliacion = 'oc'; S.f.ocEst = 'Diferencia por revisar'; go('conciliacion'); }],
    ['OC sin factura', ocs.filter((o) => o.estadoFact === 'Sin factura').length, () => { S.tab.conciliacion = 'oc'; S.f.ocEst = 'Sin factura'; go('conciliacion'); }],
    ['Proveedores por revisar (RUT)', Object.values(M.provs).filter((p) => p.estado === 'Revisar' || p.estado === 'Sin RUT').length, () => { S.tab.proveedores = 'equiv'; S.f.provEst = 'Por revisar'; go('proveedores'); }],
    ['Productos usados en OC sin cuenta', [...new Set(ocs.flatMap((o) => o.lineas.filter((l) => !l.cuenta).map((l) => l.cod)))].length, () => { S.tab.productos = 'prod'; S.f.prodFil = 'oc-sin'; go('productos'); }],
    ['Proveedores con gasto sin clasificar', Core.sugerirReglas(M).length, () => { S.tab.proveedores = 'reglas'; go('proveedores'); }],
    ['Documentos con imputación descuadrada', facts.filter((f) => f.splitDescuadre).length, () => { S.tab.conciliacion = 'docs'; go('conciliacion'); }],
  ];
  return h('section', null,
    titulo('Resumen presupuestario', 'Comprometido en OC, facturado según mes de imputación y pagado según el archivo de pagos. Montos netos.',
      h('label', { class: 'inline' }, 'Mes ', h('select', { onchange: (e) => { S.f.inicioMes = e.target.value; render(); } }, meses.map((m) => h('option', { value: m, selected: m === sel }, Core.mesLabel(m)))))),
    h('div', { class: 'kpis' }, kpi('Comprometido en OC', fmtP(cur.comp), 'OC emitidas en ' + Core.mesLabel(sel)), kpi('Facturado', fmtP(cur.fact), 'imputado a ' + Core.mesLabel(sel)),
      kpi('Ejecutado', fmtP(cur.ejec), 'facturado + saldo OC + manual', 'acc'), kpi('Pagado', fmtP(cur.pag), 'equivalente neto'), kpi('Por pagar', fmtP(cur.pp), 'equivalente neto')),
    h('div', { class: 'grid2' },
      h('div', { class: 'card' }, h('h2', null, 'Comprometido vs. ejecutado por mes'),
        h('div', { class: 'bars' }, porMes.map((x) => h('div', { class: 'barrow' + (x.m === sel ? ' sel' : ''), onclick: () => { S.f.inicioMes = x.m; render(); } },
          h('span', { class: 'bl' }, Core.mesLabel(x.m)),
          h('div', { class: 'bt' }, h('i', { class: 'b1', style: { width: (x.comp / max) * 100 + '%' }, title: 'Comprometido ' + fmt(x.comp) }), h('i', { class: 'b2', style: { width: (x.ejec / max) * 100 + '%' }, title: 'Ejecutado ' + fmt(x.ejec) })),
          h('span', { class: 'bv' }, fmt(x.comp), h('br'), h('em', null, fmt(x.ejec)))))),
        h('p', { class: 'leyenda' }, h('i', { class: 'b1' }), ' Comprometido OC  ', h('i', { class: 'b2' }), ' Ejecutado (facturado + saldo OC + manual)')),
      h('div', { class: 'card' }, h('h2', null, 'Pendientes de revisión'),
        h('ul', { class: 'pend' }, pend.map(([t, n, fn]) => h('li', { class: n ? 'on' : '' }, h('button', { class: 'link', onclick: fn, disabled: !n }, t), h('b', null, fmt(n))))))),
    h('div', { class: 'grid2' },
      h('div', { class: 'card' }, h('h2', null, 'Procedimiento mensual'), procedimiento()),
      h('div', { class: 'card' }, h('h2', null, 'Últimos cambios'), ultimosCambios(6), h('button', { class: 'link', onclick: () => go('historial') }, 'Ver historial completo'))),
    M.avisos.length ? h('details', { class: 'card' }, h('summary', null, `Avisos de las cargas (${M.avisos.length})`), h('ul', null, M.avisos.map((a) => h('li', null, h('b', null, a.tipo + ': '), a.texto)))) : null,
  );
};
function procedimiento() {
  const M = S.M, act = S.imports.filter((i) => i.estado === 'activa');
  const has = (t) => act.some((i) => (i.tipos || []).includes(t));
  const props = Object.values(M.propuestas);
  const pasos = [
    ['Cargar las OC mensuales', has('oc')], ['Cargar el libro de compras', has('lc')], ['Cargar el Excel de pagos', has('pagos')],
    ['Validar proveedores y auxiliares', !Object.values(M.provs).some((p) => p.estado === 'Sin RUT' || p.estado === 'Revisar')],
    ['Clasificar productos y cuentas', !Object.values(M.ocs).some((o) => o.lineas.some((l) => !l.cuenta))],
    ['Ejecutar la conciliación automática', !props.some((p) => p.tipo === 'Exacta única')], ['Resolver manualmente las diferencias', !props.some((p) => /Varias|aproximad/.test(p.tipo))],
    ['Seleccionar el mes presupuestario de cada factura', true, 'Por defecto, el mes del libro de compras'], ['Actualizar los estados de pago', has('pagos')],
    ['Revisar la cuadratura presupuestaria', !Object.values(M.facts).some((f) => f.enFlujo && !f.conciliada && Core.clasificacionSinOC(M, f).cuenta === 'SIN CLASIFICAR')], ['Generar el Excel consolidado', false, 'Módulo Generar informe'],
  ];
  return h('ol', { class: 'pasos' }, pasos.map(([t, ok, n]) => h('li', { class: ok ? 'ok' : '' }, h('span', null, t), n ? h('small', null, n) : null)));
}
function ultimosCambios(n) {
  const ls = S.log.slice(0, n);
  resolverNombres(ls.map((e) => e.u)).then(() => {});
  if (!ls.length) return h('p', { class: 'vacio' }, 'Sin cambios registrados.');
  return h('ul', { class: 'log' }, ls.map((e) => h('li', null, h('small', null, e.t), ' ', h('b', null, e.acc), e.clave ? ' · ' + e.clave : '', e.despues ? h('span', { class: 'mute' }, ' → ' + String(e.despues).slice(0, 80)) : '')));
}

// ───────────────────────── HISTORIAL ─────────────────────────
V.historial = () => {
  resolverNombres(S.log.map((e) => e.u)).then(() => { if (S.route === 'historial' && !S._histOk) { S._histOk = true; render(); } });
  return h('section', null, titulo('Historial de cambios', 'Cada carga, equivalencia, clasificación, asociación e imputación queda registrada con fecha y usuario. Los datos importados nunca se modifican.'),
    tabla([{ t: 'Fecha', v: (e) => e.t, w: '10em' }, { t: 'Usuario', v: (e) => S.nombres[e.u] || '' }, { t: 'Módulo', v: (e) => e.mod || '' }, { t: 'Acción', v: (e) => e.acc || '' }, { t: 'Documento / clave', v: (e) => e.clave || '' }, { t: 'Antes', v: (e) => String(e.antes ?? '').slice(0, 160) }, { t: 'Después', v: (e) => String(e.despues ?? '').slice(0, 160) }], S.log, { id: 'hist', pagina: 200 }));
};

// ───────────────────────── CARGAR ARCHIVOS ─────────────────────────
const TIPOS_CARGA = [['', 'Detectar automáticamente'], ['oc', 'Órdenes de compra Softland'], ['lc', 'Libro de compras SII'], ['bh', 'Boletas de honorarios'], ['bte', 'Boletas de terceros (BTE)'], ['pagos', 'Excel de pagos (CxP)'], ['productos', 'Maestro de servicios / productos (cuentas)'], ['auxiliares', 'Auxiliares Softland'], ['plan', 'Plan presupuestario (cuentas fijas y variables)'], ['informe', 'Informe consolidado anterior']];
/** Analiza archivos y los deja en la vista previa de "Cargar archivos" (se usa también desde Boletas de honorarios). */
async function procesarCarga(files) {
  const st = (S.f.carga = S.f.carga || { tipo: '', periodo: '', pendientes: [] });
  if (!files.length) return;
  for (const file of files) {
    try {
      const tipoArch = st.tipo === 'bte' ? 'bh' : st.tipo;
      const an = await analizarArchivo(file, Object.assign({ periodo: st.periodo || '', tipo: tipoArch || '' }, st.tipo === 'bte' ? { bhTipo: 'BTE' } : {}));
      if (st.tipo === 'plan') an.soloPlan = true;
      if (st.tipo && !an.parsed.tipos.includes(tipoArch)) an.parsed.warnings.unshift(`Se esperaba "${TIPOS_CARGA.find((t) => t[0] === st.tipo)[1]}" y no se reconoció ese contenido en el archivo.`);
      st.pendientes.push(an);
    } catch (e) { console.error(e); toast('No se pudo leer ' + file.name + ': ' + e.message, 'bad'); }
  }
  render();
}

V.cargar = () => {
  const st = (S.f.carga = S.f.carga || { tipo: '', periodo: '', pendientes: [] });
  const input = h('input', { type: 'file', multiple: true, accept: '.xlsx,.xls,.xlsm,.csv,.pdf', id: 'archivo', class: 'sr', onchange: (e) => procesar([...e.target.files]) });
  const procesar = procesarCarga;
  const drop = h('label', { for: 'archivo', class: 'drop', ondragover: (e) => { e.preventDefault(); e.currentTarget.classList.add('over'); }, ondragleave: (e) => e.currentTarget.classList.remove('over'), ondrop: (e) => { e.preventDefault(); procesar([...e.dataTransfer.files]); } },
    h('b', null, 'Arrastre aquí los Excel, CSV o PDF de boletas, o haga clic para elegirlos'), h('span', null, 'OC Softland · libro de compras SII · boletas de honorarios y de terceros (PDF SII) · pagos (CxP) · maestro Softland · informe anterior'), input);
  // carga mensual guiada: los 3 archivos del mes, como en el Excel
  const M = S.M, act = S.imports.filter((i) => i.estado === 'activa');
  const mesesDe = (t) => [...new Set(act.filter((i) => (i.tipos || []).includes(t)).flatMap((i) => i.periodos || []))].sort();
  const nBH = Object.values(M.facts).filter((f) => f.esBH && f.tipo !== 'BTE').length, nBT = Object.values(M.facts).filter((f) => f.esBH && f.tipo === 'BTE').length;
  const mesesOC = [...new Set(Object.values(M.ocs).map((o) => o.mes))].filter(Boolean).sort();
  const mesesLC = [...new Set(Object.values(M.facts).filter((f) => !f.esBH).map((f) => f.periodo))].sort();
  const ultPagos = act.filter((i) => (i.tipos || []).includes('pagos')).sort((a, b) => (a.fecha < b.fecha ? 1 : -1))[0];
  const elegir = (tipo) => { st.tipo = tipo; if (!st.periodo) st.periodo = hoyISO().slice(0, 7); const i = $('#archivo'); if (i) { i.value = ''; i.click(); } };
  const ultMaestro = S.imports.filter((i) => i.estado === 'activa' && (i.tipos || []).includes('productos')).slice(-1)[0];
  const prods = Object.values(S.M.productos || {}), nProd = prods.length, nProdCta = prods.filter((p) => p.cuenta).length;
  const paso = (n, tipo, titulo2, detalle, estado) => h('div', { class: 'paso' }, h('span', { class: 'n' }, n === 0 ? 'P' : String(n)), h('div', null, h('b', null, titulo2), h('small', null, detalle), h('small', { class: 'estado' }, estado)),
    S.puedeEditar ? h('button', { class: 'primary', onclick: () => elegir(tipo) }, 'Subir archivo') : null);
  const mensual = h('div', { class: 'card' }, h('h2', null, 'Carga del mes'),
    h('p', { class: 'sub' }, 'Suba los tres archivos de cada mes (y el maestro de servicios cuando cambie). Si vuelve a subir un mes que ya estaba, los documentos se actualizan sin duplicarse (OC por número; facturas por RUT, tipo y folio). Las asociaciones, cuentas y meses que asignó a mano se mantienen.'),
    h('div', { class: 'row' }, campo('Mes del libro de compras', selMes(st.periodo || hoyISO().slice(0, 7), (v) => (st.periodo = v)), 'El libro del SII no siempre trae el mes: se usa este.')),
    h('div', { class: 'pasos' },
      paso(0, 'plan', 'Plan presupuestario: cuentas fijas y variables', 'Excel con la hoja FLUJO (Tipo de costo / Ítem / Cuenta), por ejemplo "informe oc.xlsx". Solo se toma la estructura del plan, las equivalencias y las cuentas; no los documentos.', S.M.plan.length ? `Cargado: ${S.M.plan.filter((x) => /fij/i.test(x.tipo)).length} ítems fijos y ${S.M.plan.filter((x) => /variab/i.test(x.tipo)).length} variables` : 'Falta: sin esto el flujo no separa cuentas fijas y variables'),
      paso(1, 'oc', 'Informe mensual de órdenes de compra (Softland)', 'Excel "OC mensual" exportado de Softland, con encabezado y líneas de cada OC.', mesesOC.length ? 'Cargado: ' + mesesOC.map(Core.mesLabel).join(', ') : 'Aún no hay OC cargadas'),
      paso(2, 'lc', 'Libro de compras del SII', 'CSV o Excel del Registro de Compras (RCV) del mes.', mesesLC.length ? 'Cargado: ' + mesesLC.map(Core.mesLabel).join(', ') : 'Aún no hay libros cargados'),
      paso(3, 'pagos', 'Hoja de pagos (CxP)', 'Excel de cuentas por pagar con el estado de pago de cada documento.', ultPagos ? `Último: ${ultPagos.archivo} (${fdate(String(ultPagos.fecha).slice(0, 10))})` : 'Aún no hay pagos cargados'),
      paso(4, 'bh', 'Boletas de honorarios recibidas (informe mensual del SII)', 'Suba el informe mensual del SII tal como se descarga (archivo .xls "informeMensualREC") o su PDF. Van al flujo en el ítem "Boletas de honorarios", por el monto líquido (pagado), en el mes del informe.', nBH ? `Cargadas: ${nBH} boletas de honorarios` : 'Aún no hay boletas cargadas'),
      paso('4b', 'bte', 'Boletas de terceros emitidas (informe BTE del SII)', 'PDF del "Informe BTE\'s emitidas" del SII (también sirve impreso desde el navegador) o su planilla electrónica. Van al flujo en el ítem "Boletas de terceros", por el monto líquido (pagado). Revise los montos en la vista previa: un PDF impreso se lee como imagen.', nBT ? `Cargadas: ${nBT} boletas de terceros` : 'Aún no hay boletas de terceros cargadas'),
      paso(5, 'productos', 'Maestro de servicios y productos', 'Excel con código de producto o servicio y su cuenta contable (por ejemplo, la hoja "Cuentas Productos"). Cada línea de OC toma la cuenta de su código, como en el Excel. Súbalo cuando agregue servicios nuevos.', ultMaestro ? `Último: ${ultMaestro.archivo} (${fdate(String(ultMaestro.fecha).slice(0, 10))}) · ${nProdCta} de ${nProd} códigos con cuenta` : 'Aún no hay maestro cargado')),
    h('p', { class: 'sub' }, 'Después de cargar: en "Libro de compras" asigne el Nº de OC, la cuenta contable y el mes del flujo de cada factura; el "Flujo presupuestario" se actualiza solo.'));
  void mesesDe;
  return h('section', null,
    titulo('Cargar archivos', 'Cada archivo se valida antes de incorporarse. El original se conserva y una carga incorrecta se puede reemplazar sin duplicar registros.'),
    st.pendientes.length ? null : mensual,
    h('div', { class: 'card' }, h('h2', null, 'Otros archivos'),
      h('div', { class: 'row' }, campo('Tipo de archivo', h('select', { onchange: (e) => { st.tipo = e.target.value; } }, TIPOS_CARGA.map(([v, t]) => h('option', { value: v, selected: v === st.tipo }, t)))),
        campo('Mes del libro / boletas', selMes(st.periodo || hoyISO().slice(0, 7), (v) => (st.periodo = v)), 'Para libros del SII y boletas: mes al que corresponde el libro.')),
      S.puedeEditar ? drop : h('p', { class: 'vacio' }, 'Solo lectura.')),
    st.pendientes.map((an, i) => previaCarga(an, () => { st.pendientes.splice(i, 1); render(); })),
    h('div', { class: 'card' }, h('h2', null, 'Historial de cargas'), historialCargas()),
    window.__cpImportar && S.puedeEditar ? h('div', { class: 'card' }, h('h2', null, 'Traspasar datos de la versión anterior'),
      h('p', { class: 'sub' }, 'Suba el archivo de respaldo (.json). Se agregan las cargas, clasificaciones y el registro de cambios tal como estaban; no se borra nada de lo que ya exista aquí.'),
      h('input', { type: 'file', accept: '.json,application/json', onchange: async (e) => {
        const f = e.target.files[0]; if (!f) return;
        const msg = e.target.nextSibling; msg.textContent = 'Leyendo…';
        try { const n = await window.__cpImportar(await f.text(), (t) => (msg.textContent = t)); msg.textContent = 'Listo: ' + n + ' registros traspasados. Recargando…'; setTimeout(() => location.reload(), 1200); }
        catch (er) { msg.textContent = 'No se pudo traspasar: ' + (er.message || er); }
      } }), h('p', { class: 'sub' }, '')) : null);
};
function previaCarga(an, quitar) {
  const p = an.parsed, c = an.comp;
  const st = (an.st = an.st || { reemplaza: '', periodos: {} });
  p.lc.forEach((l) => { if (!st.periodos[l.hoja]) st.periodos[l.hoja] = l.periodo; });
  const candidatas = S.imports.filter((i) => i.estado === 'activa' && (i.tipos || []).some((t) => p.tipos.includes(t)));
  const sinNada = !p.tipos.length;
  return h('div', { class: 'card previa' },
    h('h2', null, an.file.name, ' ', h('small', null, (an.buf.byteLength / 1024).toFixed(0) + ' KB')),
    an.previa ? h('div', { class: 'aviso warn' }, `Este mismo archivo ya fue cargado el ${fdate(an.previa.fecha.slice(0, 10))}. Si lo confirma, use "Reemplaza a" para no duplicar.`) : null,
    sinNada ? h('div', { class: 'aviso bad' }, 'No se reconoció ningún contenido. Revise que sea un archivo de Softland, del SII o de pagos con sus encabezados originales.') : null,
    h('table', { class: 'data mini' }, h('thead', null, h('tr', null, h('th', null, 'Hoja'), h('th', null, 'Contenido'), h('th', { class: 'num' }, 'Registros'))),
      h('tbody', null, p.hojas.map((x) => h('tr', null, h('td', null, x.hoja), h('td', null, x.tipo), h('td', { class: 'num' }, fmt(x.filas)))))),
    h('div', { class: 'kpis small' },
      p.oc ? kpi('OC nuevas / cambian / iguales', `${c.ocNuevas} / ${c.ocCambian} / ${c.ocIguales}`, p.oc.desde ? `Período ${fdate(p.oc.desde)} a ${fdate(p.oc.hasta)}` : '') : null,
      p.lc.length || p.bh ? kpi('Documentos nuevos / cambian / iguales', `${c.factNuevas} / ${c.factCambian} / ${c.factIguales}`, c.factOtroLibro.length ? c.factOtroLibro.length + ' ya están en otro libro (no se duplican)' : '') : null,
      p.pagos ? kpi('Documentos en pagos', fmt(c.pagos), c.basePagos ? `${c.basePagos.agregados} nuevos · ${c.basePagos.actualizados} cambian de estado · ${c.basePagos.conservados} se conservan del registro anterior` : '') : null,
      c.baseProd ? kpi('Maestro: códigos nuevos', fmt(c.baseProd.nuevos.length), `${c.baseProd.cambios.length} códigos ya registrados traen otra cuenta`) : null),
    c.baseProd && c.baseProd.cambios.length ? h('div', { class: 'aviso' },
      h('p', null, `${c.baseProd.cambios.length} códigos que ya estaban registrados vienen con otra cuenta en este archivo. Por defecto se mantiene la cuenta registrada, para que lo ya ingresado no cambie.`),
      h('label', { class: 'chk' }, h('input', { type: 'checkbox', checked: !!an.actualizarCuentas, onchange: (e) => (an.actualizarCuentas = e.target.checked) }), ' Actualizar también esas cuentas (cambia lo ya registrado)'),
      h('details', null, h('summary', null, 'Ver códigos'), h('ul', null, c.baseProd.cambios.slice(0, 100).map((x) => h('li', null, `${x.cod} ${x.desc || ''}: ${x.antes} → ${x.despues}`))))) : null,
    p.pagos || c.baseProd ? h('p', { class: 'sub' }, 'El maestro y la hoja de pagos se acumulan en una base propia: después puede eliminar este archivo sin que cambie lo ya registrado.') : null,
    p.lc.length ? h('div', { class: 'row' }, p.lc.map((l) => campo('Mes del libro "' + l.hoja + '"', selMes(st.periodos[l.hoja], (v) => { st.periodos[l.hoja] = v; }), l.periodoConfirmado ? 'Tomado del nombre de la hoja' : 'Sugerido por la fecha de recepción: revíselo'))) : null,
    c.factOtroLibro.length ? h('details', null, h('summary', null, 'Documentos que ya estaban en otro libro'), h('ul', null, c.factOtroLibro.slice(0, 50).map((f) => h('li', null, `${tipoDoc(f.tipo)} ${f.folio} · ${f.razon} · ya en ${Core.mesLabel(S.M.facts[f.key].periodo)}`)))) : null,
    p.warnings.length ? h('details', null, h('summary', null, `Validaciones (${p.warnings.length})`), h('ul', null, p.warnings.slice(0, 300).map((w) => h('li', null, w)))) : h('p', { class: 'ok' }, 'Sin observaciones de validación.'),
    candidatas.length ? campo('Reemplaza a (opcional)', h('select', { onchange: (e) => (st.reemplaza = e.target.value) }, h('option', { value: '' }, 'No reemplaza: se agrega'), candidatas.map((i) => h('option', { value: i.id, selected: st.reemplaza === i.id }, `${i.archivo} · ${fdate(i.fecha.slice(0, 10))}`))), 'La carga reemplazada queda guardada como respaldo, pero deja de usarse.') : null,
    h('div', { class: 'acciones' },
      h('button', { class: 'primary', disabled: sinNada || !S.puedeEditar, onclick: async () => {
        p.lc.forEach((l) => { l.periodo = st.periodos[l.hoja]; l.recs.forEach((r) => (r.periodo = l.periodo)); });
        const ok = await confirmar('Confirmar carga', `Se incorporará "${an.file.name}"${st.reemplaza ? ' y la carga seleccionada quedará como reemplazada' : ''}. Los documentos repetidos no se duplican: se conserva una sola versión por documento.`, 'Guardar carga');
        if (!ok) return;
        quitar();
        await guardarCarga(an, st.reemplaza);
      } }, 'Confirmar carga'),
      h('button', { onclick: quitar }, 'Descartar')));
}
function historialCargas() {
  resolverNombres(S.imports.map((i) => i.u));
  const rows = S.imports.slice().reverse();
  return tabla([
    { t: 'Fecha', v: (i) => i.fecha, r: (i) => fdate(i.fecha.slice(0, 10)) + ' ' + i.fecha.slice(11, 16) },
    { t: 'Archivo', v: (i) => i.archivo },
    { t: 'Contenido', v: (i) => (i.tipos || []).join(', '), r: (i) => (i.tipos || []).map((t) => (TIPOS_CARGA.find((x) => x[0] === t) || [t, t])[1]).join(' · ') },
    { t: 'Períodos', v: (i) => (i.periodos || []).join(' '), r: (i) => (i.periodos || []).map(Core.mesLabel).join(', ') },
    { t: 'Registros', v: (i) => Object.values(i.resumen || {}).reduce((a, b) => a + b, 0), num: true },
    { t: 'Usuario', v: (i) => S.nombres[i.u] || '' },
    { t: 'Estado', v: (i) => i.estado, r: (i) => badge(i.estado) },
    { t: '', v: () => '', r: (i) => h('div', { class: 'acc' },
      i.asset ? h('button', { class: 'sm', onclick: () => descargarOriginal(i) }, 'Original') : null,
      i.avisos && i.avisos.length ? h('button', { class: 'sm', onclick: () => modal('Validaciones de ' + i.archivo, h('ul', null, i.avisos.map((a) => h('li', null, a))), []) }, 'Validaciones') : null,
      i.base ? h('small', { class: 'mute' }, 'Base acumulada: no se borra' + (i.ultimoArchivo ? ' · último: ' + i.ultimoArchivo : '')) : S.puedeEditar ? (i.estado === 'activa'
        ? h('button', { class: 'sm danger', onclick: async () => { if (await confirmar('Desactivar carga', `La carga "${i.archivo}" dejará de usarse en el control. Queda guardada y puede reactivarse.`, 'Desactivar', true)) await cambiarEstadoCarga(i.id, 'anulada'); } }, 'Desactivar')
        : h('button', { class: 'sm', onclick: async () => { if (await confirmar('Reactivar carga', `La carga "${i.archivo}" volverá a usarse. Si otra carga trae los mismos documentos, vale la más reciente.`, 'Reactivar')) await cambiarEstadoCarga(i.id, 'activa'); } }, 'Reactivar')) : null,
      S.puedeEditar && !i.base ? h('button', { class: 'sm danger', onclick: async () => { if (await confirmar('Eliminar archivo', `${(i.tipos || []).includes('plan') || /informe/i.test((i.tipos || []).join()) ? 'ATENCIÓN: este archivo trae el plan presupuestario (cuentas fijas y variables). Si lo elimina, el flujo queda sin esa estructura hasta que vuelva a cargarlo. ' : ''}${(i.tipos || []).some((t) => t === 'productos' || t === 'pagos') ? 'El maestro y los pagos ya quedaron en la base acumulada: eliminar este archivo no los cambia. ' : ''}Se eliminará la carga "${i.archivo}" y sus registros dejarán de usarse en el control. Las cuentas, meses y OC que asignó a mano se conservan y vuelven a aplicarse si sube el archivo de nuevo. Esta acción no se puede deshacer.`, 'Eliminar', true)) await eliminarCarga(i.id); } }, 'Eliminar') : null) },
  ], rows, { id: 'cargas', vacio: 'Aún no hay cargas.' });
}

// ───────────────────────── PROVEEDORES Y AUXILIARES ─────────────────────────
V.proveedores = () => {
  const M = S.M;
  const provs = Object.values(M.provs);
  const t = tabActual('proveedores', 'equiv');
  const sug = Core.sugerirReglas(M);
  return h('section', null,
    titulo('Proveedores y auxiliares', 'El RUT es el identificador tributario y el auxiliar el identificador interno de Softland. Si los RUT no coinciden, la equivalencia requiere revisión manual.'),
    tabs('proveedores', [['equiv', 'Equivalencias OC → SII', provs.filter((p) => p.estado === 'Revisar' || p.estado === 'Sin RUT').length], ['reglas', 'Reglas por proveedor', Object.keys(M.reglas).length], ['aux', 'Auxiliares Softland', M.aux.length], ['prob', 'Duplicados e inconsistencias', M.auxProblemas.length]]),
    t === 'equiv' ? vistaEquiv(provs) : t === 'reglas' ? vistaReglas(sug) : t === 'aux' ? vistaAux() : vistaAuxProb());
};
function vistaEquiv(provs) {
  const fil = S.f.provEst || 'Todos';
  const rows = provs.filter((p) => fil === 'Todos' || (fil === 'Por revisar' ? p.estado === 'Revisar' || p.estado === 'Sin RUT' : p.estado === fil));
  const sel = (S.f.provSel = S.f.provSel || selector((p) => p.k));
  return h('div', null,
    tabla([
      { t: 'Proveedor (Softland / OC)', v: (p) => p.nombre, w: '16em' }, { t: 'RUT', v: (p) => p.rut || '' }, { t: 'Razón social SII', v: (p) => p.razonSII },
      { t: 'Auxiliar', v: (p) => p.codAux }, { t: 'Fuente', v: (p) => p.fuente }, { t: 'Estado', v: (p) => p.estado, r: (p) => badge(p.estado) },
      { t: 'Observaciones', v: (p) => p.problemas.join(' · '), r: (p) => h('small', null, p.problemas.join(' · ')) },
    ], rows, { id: 'equiv', onRow: (p) => editarProv(p), sel, placeholder: 'Buscar por RUT, auxiliar o razón social…',
      tools: [h('select', { 'aria-label': 'Filtrar estado', onchange: (e) => { S.f.provEst = e.target.value; render(); } }, ['Todos', 'Por revisar', 'Automático', 'Confirmado', 'Revisar', 'Sin RUT'].map((x) => h('option', { selected: x === fil }, x))),
        S.puedeEditar ? h('button', { onclick: async () => {
          const ks = [...sel.set].map((k) => S.M.provs[k]).filter((p) => p && p.rut && p.estado === 'Automático');
          if (!ks.length) return toast('Seleccione equivalencias en estado Automático (con RUT) para confirmarlas.');
          if (!(await confirmar('Confirmar equivalencias', `Se confirmarán ${ks.length} equivalencias tal como están (nombre de OC → RUT). Las que tienen RUT distinto al del auxiliar deben revisarse una por una.`))) return;
          await guardarEdits('prov', ks.map((p) => ({ key: p.k, value: Object.assign({}, S.edits.prov[p.k] || {}, { nombre: p.nombre, rut: p.rut, codAux: p.codAux, estado: 'Confirmado' }) })), { mod: 'Proveedores', acc: 'Confirma equivalencias', despues: ks.length + ' proveedores' });
          sel.set.clear();
        } }, 'Confirmar seleccionadas') : null] }));
}
function editarProv(p) {
  const M = S.M;
  const cands = Object.entries(M.razonPorRut).map(([rut, rz]) => ({ rut, rz, s: Core.similitud(p.nombre, rz) })).filter((x) => x.s >= 0.3).sort((a, b) => b.s - a.s).slice(0, 8);
  const auxN = M.aux.filter((a) => Core.similitud(a.nom, p.nombre) >= 0.6).slice(0, 8);
  const rut = h('input', { value: p.rut, placeholder: '12345678-9', list: 'rutcands' });
  const cod = h('input', { value: p.codAux || '' });
  const alias = h('textarea', { rows: 3, placeholder: 'Un nombre por línea' }, (p.aliases || []).join('\n'));
  const nota = h('input', { value: (S.edits.prov[p.k] || {}).nota || '' });
  const chk = h('input', { type: 'checkbox' });
  const info = h('div');
  const check = () => {
    const r = Core.normRut(rut.value);
    const msgs = [];
    if (r && !Core.rutValido(r)) msgs.push(h('div', { class: 'aviso bad' }, 'El RUT ' + r + ' tiene dígito verificador inválido.'));
    const auxs = M.aux.filter((a) => a.cod === cod.value.trim());
    auxs.forEach((a) => { if (a.rut && r && a.rut !== r) msgs.push(h('div', { class: 'aviso warn' }, `El auxiliar ${a.cod} (${a.nom}) tiene RUT ${a.rut}, distinto de ${r}. Para guardar, confirme la revisión manual.`)); });
    if (r && M.razonPorRut[r]) msgs.push(h('p', { class: 'ok' }, 'Razón social en SII: ' + M.razonPorRut[r]));
    else if (r) msgs.push(h('p', { class: 'mute' }, 'Este RUT no aparece en los libros de compras cargados.'));
    info.replaceChildren(...msgs);
    return { r, conflicto: msgs.some((m) => m.classList && m.classList.contains('warn')), invalido: r && !Core.rutValido(r) };
  };
  rut.addEventListener('input', check); cod.addEventListener('input', check);
  check();
  modal('Equivalencia: ' + p.nombre, h('div', null,
    h('datalist', { id: 'rutcands' }, cands.map((c) => h('option', { value: c.rut }, c.rz + ' (' + Math.round(c.s * 100) + '%)'))),
    h('div', { class: 'row' }, campo('RUT (SII)', rut, 'Sugerencias por similitud de razón social en la lista.'), campo('Código auxiliar Softland', cod, auxN.length ? 'Auxiliares parecidos: ' + auxN.map((a) => a.cod + ' ' + a.nom + ' ' + a.rut).join(' · ') : '')),
    cands.length ? h('p', null, h('small', null, 'Razones sociales SII parecidas: ', cands.map((c) => h('button', { class: 'chip', onclick: () => { rut.value = c.rut; check(); } }, c.rz + ' · ' + c.rut)))) : null,
    campo('Otros nombres del mismo proveedor', alias, 'Se usan para reconocer el proveedor en futuras importaciones.'), campo('Nota', nota), info,
    h('label', { class: 'check' }, chk, ' Revisé manualmente la diferencia de RUT y confirmo la equivalencia')),
  S.puedeEditar ? [{ label: 'Guardar y confirmar', primary: true, onClick: async () => {
    const c = check();
    if (c.invalido) { toast('Corrija el RUT antes de guardar.', 'bad'); return false; }
    if (c.conflicto && !chk.checked) { toast('Hay diferencia de RUT: marque la confirmación de revisión manual.', 'bad'); return false; }
    const antes = S.edits.prov[p.k];
    const value = { nombre: p.nombre, rut: c.r, codAux: cod.value.trim(), aliases: alias.value.split('\n').map((x) => x.trim()).filter(Boolean), nota: nota.value.trim(), estado: 'Confirmado', rutDistintoRevisado: c.conflicto };
    await guardarEdits('prov', [{ key: p.k, value }], { mod: 'Proveedores', acc: 'Confirma/corrige equivalencia', clave: p.nombre, antes: antes ? antes.rut : p.rut + ' (' + p.fuente + ')', despues: c.r });
  } }] : []);
}
function vistaReglas(sug) {
  const M = S.M;
  const reglas = Object.entries(M.reglas).map(([rut, r]) => Object.assign({ rut }, r));
  const bancos = Object.values(M.facts).filter((f) => !f.enFlujo && /Banco/.test(f.exclMotivo));
  const bancosRut = [...new Set(bancos.map((f) => f.rut))].map((rut) => ({ rut, razon: M.razonPorRut[rut], n: bancos.filter((f) => f.rut === rut).length, neto: bancos.filter((f) => f.rut === rut).reduce((t, f) => t + f.netoDoc, 0) }));
  const sel = (S.f.reglaSel = S.f.reglaSel || selector((x) => x.rut));
  const itemSel = (S.f.reglaItem = S.f.reglaItem || {});
  const modoSel = (S.f.reglaModo = S.f.reglaModo || {});
  const claseSel = (S.f.reglaClase = S.f.reglaClase || {});
  const claseDe = (x) => claseSel[x.rut] || (x.motivo === 'Contratista' || /contratista/i.test(itemSel[x.rut] ?? x.itemSugerido ?? '') ? 'Contratista' : 'Proveedor');
  return h('div', null,
    h('div', { class: 'aviso info' }, 'Contratistas, combustible y TAG no llevan orden de compra: márquelos como "No requiere OC" con su ítem. Sus documentos entran al control por la regla y no quedan como pendientes de conciliación. Las facturas de bancos no se consideran en el flujo.'),
    h('div', { class: 'card' }, h('h2', null, 'Reglas vigentes'),
      tabla([{ t: 'RUT', v: (r) => r.rut }, { t: 'Razón social', v: (r) => M.razonPorRut[r.rut] || r.razon || '' }, { t: 'Regla', v: (r) => (r.excluir ? 'Excluido del flujo' : r.incluir ? 'Incluido en el flujo' : r.sinOC ? 'No requiere OC' : 'Clasificación por defecto'), r: (r) => badge(r.excluir ? 'Excluido del flujo' : r.sinOC ? 'No requiere OC' : r.incluir ? 'Incluido en el flujo' : 'Clasificación por defecto', r.excluir ? 'mute' : 'ok') },
        { t: 'Tipo', v: (r) => r.clase || 'Proveedor', r: (r) => badge(r.clase || 'Proveedor', r.clase === 'Contratista' ? 'warn' : 'mute') }, { t: 'Ítem', v: (r) => r.item || '' }, { t: 'Cuenta', v: (r) => r.cuenta || (r.item && M.itemACuenta(r.item) ? M.itemACuenta(r.item).cuenta : '') }, { t: 'Motivo / nota', v: (r) => r.motivo || r.nota || '' }],
      reglas, { id: 'reglas', onRow: (r) => editarRegla(r.rut), vacio: 'Sin reglas. Use las sugerencias de abajo o cree una.', tools: S.puedeEditar ? h('button', { onclick: () => editarRegla('') }, 'Nueva regla') : null })),
    h('div', { class: 'card' }, h('h2', null, 'Proveedores con gasto sin clasificar'),
      h('p', { class: 'sub' }, 'Ordenados por monto sin clasificar. La sugerencia de ítem es solo una propuesta: revise el ítem y la regla antes de aplicar. "No requiere OC" saca sus facturas de los pendientes de conciliación; "Solo clasificación" mantiene la conciliación con OC y clasifica lo que no tenga OC.'),
      tabla([{ t: 'RUT', v: (x) => x.rut }, { t: 'Razón social', v: (x) => x.razon }, { t: 'Docs', v: (x) => x.nSinCla, num: true }, { t: 'Sin clasificar', v: (x) => x.sinCla, num: true, sum: true }, { t: 'OC', v: (x) => x.nOC, num: true },
        { t: 'Sugerencia', v: (x) => x.fuente || x.motivo, r: (x) => (x.fuente ? h('small', null, x.fuente) : h('span', { class: 'mute' }, '—')) },
        { t: 'Ítem a aplicar', v: (x) => itemSel[x.rut] ?? x.itemSugerido, r: (x) => selItem(itemSel[x.rut] ?? x.itemSugerido, { onchange: (e) => (itemSel[x.rut] = e.target.value), 'aria-label': 'Ítem' }) },
        { t: 'Tipo', v: (x) => claseDe(x), r: (x) => h('select', { 'aria-label': 'Tipo de proveedor', onchange: (e) => (claseSel[x.rut] = e.target.value) }, ['Proveedor', 'Contratista'].map((v) => h('option', { selected: v === claseDe(x) }, v))) },
        { t: 'Regla', v: (x) => modoSel[x.rut] || x.modo, r: (x) => h('select', { 'aria-label': 'Regla', onchange: (e) => (modoSel[x.rut] = e.target.value) }, [['sinOC', 'No requiere OC'], ['clas', 'Solo clasificación']].map(([v, t]) => h('option', { value: v, selected: v === (modoSel[x.rut] || x.modo) }, t))) }],
      sug, { id: 'sugreglas', sel, totales: true, tools: S.puedeEditar ? h('button', { class: 'primary', onclick: async () => {
        const xs = sug.filter((x) => sel.set.has(x.rut));
        if (!xs.length) return toast('Seleccione proveedores.');
        const sinItem = xs.filter((x) => !(itemSel[x.rut] ?? x.itemSugerido));
        if (sinItem.length) return toast(`${sinItem.length} seleccionados no tienen ítem. Elija el ítem o quítelos de la selección.`, 'bad');
        const nSin = xs.filter((x) => (modoSel[x.rut] || x.modo) === 'sinOC').length;
        if (!(await confirmar('Aplicar reglas por proveedor', `${xs.length} proveedores: ${nSin} como "No requiere OC" y ${xs.length - nSin} como "Solo clasificación". Se puede deshacer eliminando la regla.`, 'Aplicar'))) return;
        await guardarEdits('reglas', xs.map((x) => { const modo = modoSel[x.rut] || x.modo; return { key: x.rut, value: { razon: x.razon, clase: claseDe(x), sinOC: modo === 'sinOC', item: itemSel[x.rut] ?? x.itemSugerido, motivo: x.motivo || (modo === 'sinOC' ? 'No requiere OC' : 'Clasificación por defecto') } }; }), { mod: 'Proveedores', acc: 'Aplica reglas por proveedor', despues: xs.map((x) => x.razon).join(', ').slice(0, 300) });
        sel.set.clear();
      } }, 'Aplicar a seleccionados') : null })),
    h('div', { class: 'card' }, h('h2', null, 'Excluidos automáticamente (bancos)'),
      tabla([{ t: 'RUT', v: (x) => x.rut }, { t: 'Razón social', v: (x) => x.razon }, { t: 'Docs', v: (x) => x.n, num: true }, { t: 'Neto', v: (x) => x.neto, num: true }], bancosRut, { id: 'bancos', buscar: false, onRow: (x) => editarRegla(x.rut), vacio: 'No hay documentos de bancos.' })));
}
function editarRegla(rut0) {
  const M = S.M, r = (rut0 && M.reglas[rut0]) || {};
  const rut = h('input', { value: rut0 || '', placeholder: 'RUT', list: 'rutsii', disabled: !!rut0 });
  const modo = h('select', null, [['sinOC', 'No requiere OC (contratistas, combustible, TAG…)'], ['clas', 'Solo clasificación por defecto (puede llevar OC)'], ['excluir', 'Excluir del flujo presupuestario'], ['incluir', 'Incluir en el flujo (anula la exclusión automática de bancos)']].map(([v, t]) => h('option', { value: v, selected: (r.excluir ? 'excluir' : r.incluir ? 'incluir' : r.sinOC ? 'sinOC' : rut0 && !r.sinOC && (r.item || r.cuenta) ? 'clas' : 'sinOC') === v }, t)));
  const item = selItem(r.item || '');
  const cuenta = selCuenta(r.cuenta || '');
  const motivo = h('input', { value: r.motivo || '' });
  const clase = h('select', null, ['Proveedor', 'Contratista'].map((v) => h('option', { selected: v === (r.clase || 'Proveedor') }, v)));
  modal(rut0 ? 'Regla: ' + (M.razonPorRut[rut0] || rut0) : 'Nueva regla por proveedor', h('div', null,
    h('datalist', { id: 'rutsii' }, Object.entries(M.razonPorRut).map(([k, v]) => h('option', { value: k }, v))),
    h('div', { class: 'row' }, campo('RUT', rut), campo('Tipo de proveedor', clase), campo('Regla', modo)), h('div', { class: 'row' }, campo('Ítem presupuestario', item, 'La cuenta se toma del ítem.'), campo('Cuenta (opcional, si no hay ítem)', cuenta)), campo('Motivo / nota', motivo)),
  S.puedeEditar ? [
    rut0 && M.reglas[rut0] ? { label: 'Eliminar regla', danger: true, onClick: async () => { if (!(await confirmar('Eliminar regla', 'Los documentos de este proveedor volverán a las reglas generales.', 'Eliminar', true))) return false; await guardarEdits('reglas', [{ key: rut0, value: null }], { mod: 'Proveedores', acc: 'Elimina regla', clave: rut0, antes: JSON.stringify(r) }); } } : null,
    { label: 'Guardar', primary: true, onClick: async () => {
      const k = rut0 || Core.normRut(rut.value);
      if (!Core.rutValido(k)) { toast('RUT inválido.', 'bad'); return false; }
      const m = modo.value;
      const value = { razon: M.razonPorRut[k] || '', clase: clase.value, sinOC: m === 'sinOC', excluir: m === 'excluir', incluir: m === 'incluir', item: item.value, cuenta: cuenta.value, motivo: motivo.value.trim() };
      await guardarEdits('reglas', [{ key: k, value }], { mod: 'Proveedores', acc: 'Guarda regla de proveedor', clave: k + ' ' + (value.razon || ''), antes: r ? JSON.stringify(r) : '', despues: JSON.stringify(value) });
    } }].filter(Boolean) : []);
}
function vistaAux() {
  const M = S.M;
  return tabla([{ t: 'CodAux', v: (a) => a.cod }, { t: 'NomAux', v: (a) => a.nom }, { t: 'RUT', v: (a) => a.rut }, { t: 'RUT válido', v: (a) => (a.rut ? (Core.rutValido(a.rut) ? 'Sí' : 'No') : ''), r: (a) => (a.rut ? badge(Core.rutValido(a.rut) ? 'Sí' : 'No', Core.rutValido(a.rut) ? 'ok' : 'bad') : '') }, { t: 'Origen', v: (a) => a.origen || '' }],
    M.aux, { id: 'aux', onRow: (a) => editarAux(a), placeholder: 'Buscar por auxiliar, nombre o RUT…', tools: S.puedeEditar ? h('button', { onclick: () => editarAux(null) }, 'Nuevo auxiliar') : null });
}
function editarAux(a) {
  const cod = h('input', { value: a ? a.cod : '', disabled: !!a }), nom = h('input', { value: a ? a.nom : '' }), rut = h('input', { value: a ? a.rut : '' });
  modal(a ? 'Auxiliar ' + a.cod : 'Nuevo auxiliar', h('div', null, h('div', { class: 'row' }, campo('Código auxiliar', cod), campo('RUT', rut)), campo('Nombre (NomAux)', nom),
    a && a.origen && a.origen.startsWith('Softland') ? h('p', { class: 'mute' }, 'Auxiliar importado de Softland: los cambios se guardan aparte y el archivo original no se modifica.') : null),
  S.puedeEditar ? [
    a ? { label: 'Quitar del maestro', danger: true, onClick: async () => { if (!(await confirmar('Quitar auxiliar', `El auxiliar ${a.cod} dejará de usarse en las equivalencias. Queda en el historial.`, 'Quitar', true))) return false; await guardarEdits('aux', [{ key: a.cod, value: { cod: a.cod, eliminado: true } }], { mod: 'Auxiliares', acc: 'Quita auxiliar', clave: a.cod, antes: a.nom + ' ' + a.rut }); } } : null,
    { label: 'Guardar', primary: true, onClick: async () => {
      const c = cod.value.trim(), r = Core.normRut(rut.value);
      if (!c) { toast('Ingrese el código.', 'bad'); return false; }
      if (r && !Core.rutValido(r)) { toast('RUT con dígito verificador inválido.', 'bad'); return false; }
      if (!a && S.M.aux.some((x) => x.cod === c)) { toast('Ese código auxiliar ya existe.', 'bad'); return false; }
      const dupRut = S.M.aux.filter((x) => x.rut === r && x.cod !== c);
      if (r && dupRut.length && !(await confirmar('RUT ya usado', `El RUT ${r} ya está en los auxiliares ${dupRut.map((x) => x.cod).join(', ')}. ¿Guardar de todas formas?`, 'Guardar'))) return false;
      await guardarEdits('aux', [{ key: c, value: { cod: c, nom: nom.value.trim(), rut: r } }], { mod: 'Auxiliares', acc: a ? 'Edita auxiliar' : 'Crea auxiliar', clave: c, antes: a ? a.nom + ' ' + a.rut : '', despues: nom.value.trim() + ' ' + r });
    } }].filter(Boolean) : []);
}
function vistaAuxProb() {
  return S.M.auxProblemas.length ? h('div', { class: 'card' }, h('ul', { class: 'lista' }, S.M.auxProblemas.map((p) => h('li', null, p.texto)))) : h('p', { class: 'ok' }, 'Sin auxiliares duplicados ni inconsistentes.');
}

// ───────────────────────── PRODUCTOS Y CUENTAS ─────────────────────────
V.productos = () => {
  const M = S.M;
  const t = tabActual('productos', 'prod');
  const prods = Object.values(M.productos);
  return h('section', null,
    titulo('Productos y cuentas', 'La clasificación es por línea de producto: una OC puede tener productos de distintas cuentas. Los códigos ya clasificados se reconocen solos en cada importación.'),
    tabs('productos', [['prod', 'Productos', prods.filter((p) => !p.clasificado).length], ['plan', 'Plan presupuestario (ítems)', M.plan.length], ['pcs', 'Plan de cuentas sugerido', M.planCuentas.length]]),
    t === 'prod' ? vistaProductos(prods) : t === 'plan' ? vistaPlan() : tabla([{ t: 'Descripción cuenta', v: (p) => p.descCuenta }, { t: 'Cuenta contable', v: (p) => p.cuenta }], M.planCuentas, { id: 'pcs' }));
};
function usoProductos() {
  const u = {};
  Object.values(S.M.ocs).forEach((o) => { if (!o.nula) o.lineas.forEach((l) => { u[l.cod] = u[l.cod] || { n: 0, neto: 0 }; u[l.cod].n++; u[l.cod].neto += l.neto; }); });
  return u;
}
function vistaProductos(prods) {
  const uso = usoProductos();
  const fil = S.f.prodFil || 'todos';
  const rows = prods.filter((p) => fil === 'todos' || (fil === 'sin' && !p.clasificado) || (fil === 'oc-sin' && !p.cuenta && uso[p.cod]) || (fil === 'edit' && p.editado) || (fil === 'oc' && uso[p.cod]));
  const sel = (S.f.prodSel = S.f.prodSel || selector((p) => p.cod));
  return tabla([
    { t: 'Código', v: (p) => p.cod }, { t: 'Descripción', v: (p) => p.desc, w: '16em' }, { t: 'Familia', v: (p) => p.familia || '' }, { t: 'Cuenta', v: (p) => p.cuenta || '' },
    { t: 'Descripción cuenta', v: (p) => p.descCuentaFinal || '' }, { t: 'Ítem presupuestario', v: (p) => p.itemFinal || '' }, { t: 'Tipo', v: (p) => p.tipoFinal || '' },
    { t: 'Origen', v: (p) => (p.editado ? 'Confirmado en la página' : p.origen || '') }, { t: 'Uso en OC', v: (p) => (uso[p.cod] ? uso[p.cod].n : 0), num: true },
    { t: 'Estado', v: (p) => (p.clasificado ? 'Clasificado' : 'Sin clasificar'), r: (p) => badge(p.clasificado ? 'Clasificado' : 'Sin clasificar') },
  ], rows, { id: 'prods', sel, onRow: (p) => editarProducto(p), placeholder: 'Buscar código, descripción o cuenta…',
    tools: [h('select', { 'aria-label': 'Filtro', onchange: (e) => { S.f.prodFil = e.target.value; render(); } }, [['todos', 'Todos'], ['sin', 'Sin clasificar'], ['oc-sin', 'Usados en OC sin cuenta'], ['oc', 'Usados en OC'], ['edit', 'Confirmados en la página']].map(([v, t]) => h('option', { value: v, selected: v === fil }, t))),
      S.puedeEditar ? h('button', { class: 'primary', onclick: () => sugerirClasificacion([...sel.set].map((c) => S.M.productos[c]).filter(Boolean)) }, 'Sugerir clasificación (seleccionados)') : null] });
}
function editarProducto(p) {
  const cuenta = selCuenta(p.cuenta || ''), desc = h('input', { value: p.descCuenta || p.descCuentaFinal || '' }), item = selItem(p.item || ''), tipo = h('select', null, [['', 'Según el plan (cuenta)'], ['Fijo', 'Fijo'], ['Variable', 'Variable']].map(([v, t]) => h('option', { value: v, selected: v === (p.tipoCosto || '') }, t)));
  const otra = h('input', { placeholder: 'Otra cuenta: 5-01-02-000' });
  const fam = h('input', { value: p.familia || '' });
  cuenta.addEventListener('change', () => { const d = S.M.descCuenta[cuenta.value]; if (d) desc.value = d; });
  modal('Producto ' + p.cod, h('div', null, h('p', null, h('b', null, p.desc)), h('p', { class: 'mute' }, 'Origen: ' + (p.origen || '') + (p.grupo ? ' · ' + p.grupo : '')),
    h('div', { class: 'row' }, campo('Cuenta contable', cuenta), campo('…o escriba una cuenta nueva', otra)), h('div', { class: 'row' }, campo('Descripción de la cuenta', desc), campo('Familia', fam)),
    h('div', { class: 'row' }, campo('Ítem presupuestario', item, 'Vacío = el ítem de la cuenta en el plan.'), campo('Tipo de costo', tipo))),
  S.puedeEditar ? [{ label: 'Guardar', primary: true, onClick: async () => {
    const c = otra.value.trim() || cuenta.value;
    if (c && !/^\d-\d{2}-\d{2}-\d{3}$/.test(c) && !(await confirmar('Formato de cuenta', `La cuenta "${c}" no tiene el formato 5-01-01-000. ¿Guardar igual?`, 'Guardar'))) return false;
    const value = { cuenta: c, descCuenta: desc.value.trim(), item: item.value, tipoCosto: tipo.value, familia: fam.value.trim(), desc: p.desc };
    await guardarEdits('prod', [{ key: p.cod, value }], { mod: 'Productos', acc: 'Clasifica producto', clave: p.cod + ' ' + p.desc, antes: [p.cuenta, p.itemFinal, p.tipoFinal].join(' · '), despues: [c, item.value, tipo.value].join(' · ') });
  } }] : []);
}
function prefijo(cod) { const m = /^([A-Z]+(?:-[A-Z]+)?)/i.exec(cod || ''); return m ? m[1].toUpperCase() : ''; }
/** Sugerencias: primero reglas (producto parecido / mismo prefijo); luego IA si está disponible. */
async function sugerirClasificacion(lista) {
  if (!lista.length) return toast('Seleccione productos en la tabla.');
  const M = S.M;
  const clas = Object.values(M.productos).filter((p) => p.cuenta);
  const props = lista.map((p) => {
    let best = null;
    clas.forEach((q) => { if (q.cod === p.cod) return; const s = Core.similitud(p.desc, q.desc) + (prefijo(q.cod) === prefijo(p.cod) ? 0.15 : 0); if (!best || s > best.s) best = { s, q }; });
    if (best && best.s >= 0.45) return { cod: p.cod, desc: p.desc, cuenta: best.q.cuenta, item: '', tipo: '', fuente: 'Producto similar: ' + best.q.cod + ' ' + best.q.desc, conf: best.s >= 0.75 ? 'alta' : 'media', ok: best.s >= 0.75 };
    return { cod: p.cod, desc: p.desc, cuenta: '', item: '', tipo: '', fuente: 'Sin coincidencia por reglas', conf: '', ok: false };
  });
  const pintar = (cont) => cont.replaceChildren(h('table', { class: 'data' }, h('thead', null, h('tr', null, ['Aceptar', 'Código', 'Descripción', 'Cuenta propuesta', 'Ítem', 'Tipo', 'Confianza', 'Fundamento'].map((t) => h('th', null, t)))),
    h('tbody', null, props.map((x) => h('tr', null, h('td', null, h('input', { type: 'checkbox', checked: x.ok, disabled: !x.cuenta, onchange: (e) => (x.ok = e.target.checked), 'aria-label': 'Aceptar' })), h('td', null, x.cod), h('td', null, x.desc),
      h('td', null, selCuenta(x.cuenta, { onchange: (e) => { x.cuenta = e.target.value; } })), h('td', null, selItem(x.item, { onchange: (e) => (x.item = e.target.value) })), h('td', null, x.tipo), h('td', null, x.conf), h('td', null, h('small', null, x.fuente)))))));
  const cont = h('div', { class: 'scroll' });
  pintar(cont);
  const iaBtn = S.sample ? h('button', { onclick: async (e) => {
    const b = e.currentTarget; b.disabled = true; b.textContent = 'Consultando a Claude…';
    try { await sugerirConIA(props.filter((x) => !x.ok)); pintar(cont); } catch (err) { toast(err.code === 'rate_limited' ? 'Límite de consultas alcanzado; intente más tarde.' : 'La IA no respondió: ' + (err.message || err.code), 'bad'); }
    b.textContent = 'Sugerir con IA (los no resueltos)'; b.disabled = false;
  } }, 'Sugerir con IA (los no resueltos)') : h('p', { class: 'mute' }, 'La sugerencia con IA no está disponible en esta vista.');
  modal('Propuestas de clasificación', h('div', null, h('p', { class: 'sub' }, 'Revise cada propuesta. Solo se guardan las que marque como aceptadas. La IA propone; no confirma nada por sí sola.'), iaBtn, cont),
    [{ label: 'Guardar aceptadas', primary: true, onClick: async () => {
      const acc = props.filter((x) => x.ok && x.cuenta);
      if (!acc.length) { toast('No hay propuestas aceptadas.'); return false; }
      await guardarEdits('prod', acc.map((x) => ({ key: x.cod, value: Object.assign({}, S.edits.prod[x.cod] || {}, { cuenta: x.cuenta, descCuenta: S.M.descCuenta[x.cuenta] || '', item: x.item, tipoCosto: x.tipo, desc: x.desc, fuente: x.fuente }) })), { mod: 'Productos', acc: 'Confirma clasificación sugerida', despues: acc.length + ' productos' });
    } }], { wide: true });
}
async function sugerirConIA(props) {
  if (!props.length) return;
  const M = S.M;
  const plan = M.plan.map((p) => `${p.cuenta} | ${p.descCuenta || M.descCuenta[p.cuenta] || ''} | ítem: ${p.item} | ${p.tipo}`).join('\n');
  const otras = cuentasConocidas().filter(([c]) => !M.planPorCuenta[c]).map(([c, d]) => `${c} | ${d}`).join('\n');
  for (let i = 0; i < props.length; i += 25) {
    const lote = props.slice(i, i + 25);
    const ejemplos = [];
    lote.forEach((x) => { Object.values(M.productos).filter((q) => q.cuenta && (prefijo(q.cod) === prefijo(x.cod) || Core.similitud(q.desc, x.desc) > 0.3)).slice(0, 6).forEach((q) => ejemplos.push(`${q.cod} | ${q.desc} | ${q.cuenta}`)); });
    const prompt = `Eres analista de control presupuestario de una empresa chilena de packing frutícola. Clasifica cada producto o servicio en UNA cuenta contable de las listas. No inventes cuentas. Si ninguna corresponde, deja "cuenta" vacía.
Cuentas del plan presupuestario (cuenta | descripción | ítem | tipo de costo):
${plan}
Otras cuentas existentes:
${otras}
Ejemplos ya clasificados (código | descripción | cuenta):
${[...new Set(ejemplos)].slice(0, 120).join('\n')}
Productos a clasificar (código | descripción):
${lote.map((x) => x.cod + ' | ' + x.desc).join('\n')}
Responde solo con un arreglo JSON: [{"codigo":"","cuenta":"","item":"","tipoCosto":"Fijo|Variable|","confianza":"alta|media|baja","motivo":"breve"}]`;
    const res = await S.sample.json(prompt, { modelTier: 'default' });
    const arr = Array.isArray(res) ? res : (res && res.items) || [];
    const validas = new Set(cuentasConocidas().map(([c]) => c));
    arr.forEach((r) => {
      const x = lote.find((y) => y.cod === String(r.codigo || '').trim());
      if (!x || !r.cuenta || !validas.has(String(r.cuenta).trim())) return;
      x.cuenta = String(r.cuenta).trim();
      x.item = M.plan.some((p) => p.item === r.item) ? r.item : '';
      x.tipo = /^(Fijo|Variable)$/.test(r.tipoCosto) ? r.tipoCosto : '';
      x.conf = String(r.confianza || '');
      x.fuente = 'IA (Claude): ' + String(r.motivo || '').slice(0, 160);
      x.ok = false;
    });
  }
}
function vistaPlan() {
  const M = S.M;
  const n = {};
  Object.values(M.productos).forEach((p) => { if (p.itemFinal) n[p.itemFinal] = (n[p.itemFinal] || 0) + 1; });
  return tabla([{ t: 'Tipo de costo', v: (p) => p.tipo }, { t: 'Ítem presupuestario', v: (p) => p.item, w: '18em' }, { t: 'Cuenta', v: (p) => p.cuenta }, { t: 'Descripción cuenta', v: (p) => p.descCuenta || M.descCuenta[p.cuenta] || '' },
    { t: 'Ingreso', v: (p) => (p.manual ? 'Manual' : ''), r: (p) => (p.manual ? badge('Manual', 'warn') : '') }, { t: 'Productos', v: (p) => n[p.item] || 0, num: true }, { t: 'Origen', v: (p) => (p.nueva ? 'Agregado en la página' : p.editado ? 'Editado' : 'Informe') }],
  itemsPlan(), { id: 'plan', onRow: (p) => editarItem(p), tools: S.puedeEditar ? h('button', { onclick: () => editarItem(null) }, 'Nuevo ítem') : null,
    placeholder: 'Buscar ítem o cuenta…' });
}
function editarItem(p) {
  const item = h('input', { value: p ? p.item : '' }), tipo = h('select', null, ['Fijo', 'Variable'].map((t) => h('option', { selected: p && p.tipo === t }, t))), cuenta = h('input', { value: p ? p.cuenta : '', list: 'ctas' }), desc = h('input', { value: p ? p.descCuenta || '' : '' });
  const manual = h('input', { type: 'checkbox', checked: p && p.manual });
  modal(p ? 'Ítem: ' + p.item : 'Nuevo ítem presupuestario', h('div', null, h('datalist', { id: 'ctas' }, cuentasConocidas().map(([c, d]) => h('option', { value: c }, d))),
    h('div', { class: 'row' }, campo('Tipo de costo', tipo), campo('Ítem', item)), h('div', { class: 'row' }, campo('Cuenta contable', cuenta), campo('Descripción cuenta', desc)),
    h('label', { class: 'check' }, manual, ' Se ingresa manualmente (mano de obra, contribuciones, Microsoft, seguros…)'),
    h('p', { class: 'mute' }, 'Si una cuenta aparece en varios ítems, el flujo del informe asigna lo de esa cuenta al primer ítem (igual que el informe original). Para separar, clasifique por producto o por proveedor.')),
  S.puedeEditar ? [
    p ? { label: 'Eliminar ítem', danger: true, onClick: async () => { if (!(await confirmar('Eliminar ítem', 'El ítem deja de aparecer en el plan. Los productos con ese ítem volverán al ítem de su cuenta.', 'Eliminar', true))) return false; await guardarEdits('cuentas', [{ key: p.item, value: { eliminado: true } }], { mod: 'Plan', acc: 'Elimina ítem', clave: p.item }); } } : null,
    { label: 'Guardar', primary: true, onClick: async () => {
      if (!item.value.trim() || !cuenta.value.trim()) { toast('Ítem y cuenta son obligatorios.', 'bad'); return false; }
      const key = p ? p.item : item.value.trim();
      const prevEdit = Object.keys(S.edits.cuentas).find((k) => Core.normName(S.edits.cuentas[k].item || k) === Core.normName(key));
      await guardarEdits('cuentas', [{ key: prevEdit || key, value: { item: item.value.trim(), tipo: tipo.value, cuenta: cuenta.value.trim(), descCuenta: desc.value.trim(), manual: manual.checked } }], { mod: 'Plan', acc: p ? 'Edita ítem' : 'Crea ítem', clave: item.value.trim(), antes: p ? [p.tipo, p.cuenta].join(' · ') : '', despues: [tipo.value, cuenta.value].join(' · ') });
    } }].filter(Boolean) : []);
}
