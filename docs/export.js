/* Generación del Excel consolidado con la estructura de "informe oc.xlsx".
 * Usa ExcelJS. Las fórmulas que el informe original calcula con funciones clásicas
 * (SUMIFS, COUNTIFS, SUM, IF) se conservan como fórmulas; los resultados de la
 * conciliación (asociaciones confirmadas, estados, imputaciones) se escriben como valores,
 * porque provienen de decisiones registradas en la aplicación.
 */
(function (root) {
  'use strict';
  const Core = (typeof module !== 'undefined' && module.exports) ? require('./core.js') : root.Core;
  const { MESES, mesLabel, TIPOS_DOC } = Core;

  const AZUL = 'FF1F4E78', AZUL2 = 'FF1F4E79', CELESTE = 'FFDDEBF7', AMARILLO = 'FFFFFF00', GRIS = 'FF808080';
  const FMT_NUM = '#,##0;(#,##0);-';
  const FMT_PESO = '"$"#,##0;("$"#,##0);-';
  const FMT_TOT = '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)';
  const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const dateOf = (ym) => (ym ? new Date(Date.UTC(Number(ym.slice(0, 4)), Number(ym.slice(5, 7)) - 1, 1)) : null);
  const dateISO = (iso) => (iso ? new Date(Date.UTC(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10)))) : null);
  const fmtRut = (r) => { const m = /^(\d+)-([\dK])$/.exec(r || ''); return m ? m[1].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + '-' + m[2] : r || ''; };
  const r0 = (n) => Math.round(n || 0);
  const ESTADO_OC_X = { 'Sin factura': 'No pagada (sin factura)' };

  function header(row, from, to, color = AZUL) {
    for (let c = from; c <= to; c++) {
      const cell = row.getCell(c);
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = fill(color);
      cell.alignment = { vertical: 'middle', wrapText: true };
    }
  }
  const colLetter = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

  /**
   * opts: { anio, desde:'AAAA-MM', hasta:'AAAA-MM', log:[...], generadoPor }
   * Devuelve un ExcelJS.Workbook listo para writeBuffer().
   */
  function construirInforme(ExcelJS, M, opts) {
    const anio = Number(opts.anio);
    const desde = opts.desde || anio + '-01', hasta = opts.hasta || anio + '-12';
    const enRango = (ym) => ym && ym >= desde && ym <= hasta;
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Control presupuestario – Provagro Pack SpA';
    wb.created = new Date();
    wb.calcProperties.fullCalcOnLoad = true;

    const ocs = Object.values(M.ocs).filter((o) => enRango(o.mes)).sort((a, b) => Number(a.num) - Number(b.num) || (a.num < b.num ? -1 : 1));
    const meses = [];
    for (let y = Number(desde.slice(0, 4)), m = Number(desde.slice(5, 7)); y * 100 + m <= Number(hasta.slice(0, 4)) * 100 + Number(hasta.slice(5, 7)); m === 12 ? (y++, m = 1) : m++) meses.push(y + '-' + String(m).padStart(2, '0'));
    const mesesConDatos = meses.filter((ym) => ocs.some((o) => o.mes === ym) || Object.values(M.facts).some((f) => f.periodo === ym || f.mesImput === ym));
    const MES_COLS = mesesConDatos.length ? mesesConDatos : meses.slice(-1);
    const OCS = 'OC ' + anio;
    const qs = `'${OCS}'`;
    const libros = [...new Set(Object.values(M.facts).filter((f) => !f.esBH && enRango(f.periodo)).map((f) => f.periodo))].sort();
    const imputTxt = (f) => (f.repartida ? 'Repartida: ' + f.imputaciones.map((x) => mesLabel(x.mes) + ' ' + Math.round(x.monto).toLocaleString('es-CL')).join(' / ') : null);
    const nombreLC = (ym) => 'LC ' + Core.mesNombre(ym) + (libros.some((x) => x.slice(0, 4) !== ym.slice(0, 4)) || ym.slice(0, 4) !== String(anio) ? ' ' + ym.slice(0, 4) : '') + ' ';

    // ─────────── FLUJO ORDENES DE COMPRA ───────────
    const wf = wb.addWorksheet('FLUJO ORDENES DE COMPRA ');
    // OC 2026 se escribe después, pero las fórmulas la referencian por nombre.
    const NMAX = Math.max(5000, ocs.reduce((t, o) => t + o.lineas.length + 4, 10) + 500);
    const E = 5; // primera columna de meses
    const lastMesCol = E + MES_COLS.length - 1;
    const cntCol = lastMesCol + 2;
    wf.getCell('A1').value = 'RESUMEN FLUJO COMPRAS CON ORDEN DE COMPRA (facturas con OC, montos netos, mes del flujo)';
    wf.getCell('A1').font = { bold: true, size: 14, color: { argb: AZUL } };
    // facturas con OC por cuenta y mes del flujo (cuenta y mes elegidos en la página; no se usan los códigos de producto de la OC)
    const sumMes = {};
    ocs.forEach((o) => { if (o.nula) return; o.lineas.forEach((l) => { sumMes[o.mes] = (sumMes[o.mes] || 0) + l.neto; }); });
    const cpOC = Core.controlPresupuestario(M, { desde: MES_COLS[0], hasta: MES_COLS[MES_COLS.length - 1] }).rows.filter((x) => Math.abs(x.factConOC) > 0.5);
    const conOCCuentaMes = {}, nFactOC = {};
    const kFila = (tipo, item, cuenta) => (tipo || 'Sin tipo') + '|' + (item || '') + '|' + cuenta;
    cpOC.forEach((x) => { const k = kFila(x.tipo, x.item, x.cuenta) + '|' + x.mes; conOCCuentaMes[k] = (conOCCuentaMes[k] || 0) + x.factConOC; });
    Object.values(M.facts).forEach((f) => { if (f.enFlujo && f.assocs.length) f.imputaciones.forEach((imp) => (nFactOC[imp.mes] = (nFactOC[imp.mes] || 0) + 1)); });

    const fijos = M.plan.filter((p) => p.tipo === 'Fijo').sort((a, b) => a.orden - b.orden);
    const variables = M.plan.filter((p) => p.tipo !== 'Fijo').sort((a, b) => a.orden - b.orden);
    const enPlan = new Set(M.plan.map((p) => kFila(p.tipo, p.item, p.cuenta)));
    const filasFuera = {};
    cpOC.forEach((x) => { const k = kFila(x.tipo, x.item, x.cuenta); if (!enPlan.has(k)) filasFuera[k] = { tipo: x.tipo, item: x.cuenta === 'SIN CLASIFICAR' ? '(Facturas con OC sin clasificar – asignar cuenta en la página)' : x.item, cuenta: x.cuenta, descCuenta: M.descCuenta[x.cuenta] || '', k }; });

    const ROW_HDR = 18;
    let r = ROW_HDR + 1;
    const filaFijoIni = r;
    const vistos = new Set();
    const lineaFlujo = (p) => {
      const row = wf.getRow(r);
      row.getCell(1).value = p.tipo || 'Sin tipo';
      row.getCell(2).value = p.item || '';
      row.getCell(3).value = p.cuenta;
      row.getCell(4).value = p.descCuenta || M.descCuenta[p.cuenta] || '';
      const k = p.k || kFila(p.tipo, p.item, p.cuenta);
      const dup = vistos.has(k);
      vistos.add(k);
      MES_COLS.forEach((ym, i) => {
        row.getCell(E + i).value = dup ? 0 : r0(conOCCuentaMes[k + '|' + ym] || 0);
        row.getCell(E + i).numFmt = FMT_NUM;
      });
      r++;
    };
    fijos.forEach(lineaFlujo);
    const filaFijoFin = r - 1;
    const filaTotFijo = r;
    const totRow = (row, label, ini, fin, color) => {
      row.getCell(1).value = label;
      for (let c = 1; c <= lastMesCol; c++) { row.getCell(c).fill = fill(color || CELESTE); row.getCell(c).font = { bold: true, color: color ? { argb: 'FFFFFFFF' } : undefined }; }
      MES_COLS.forEach((ym, i) => { const col = colLetter(E + i); row.getCell(E + i).value = { formula: `SUM(${col}${ini}:${col}${fin})` }; row.getCell(E + i).numFmt = FMT_TOT; });
    };
    totRow(wf.getRow(filaTotFijo), 'Total Costos Fijos', filaFijoIni, filaFijoFin);
    r += 2;
    const filaHdrVar = r;
    r++;
    const filaVarIni = r;
    variables.forEach(lineaFlujo);
    Object.values(filasFuera).sort((a, b) => (a.cuenta === 'SIN CLASIFICAR') - (b.cuenta === 'SIN CLASIFICAR') || (a.item < b.item ? -1 : 1)).forEach(lineaFlujo);
    const filaVarFin = r - 1;
    const filaTotVar = r;
    totRow(wf.getRow(filaTotVar), 'Total Costos Variables', filaVarIni, filaVarFin);
    const filaTotGen = r + 1;
    const rg = wf.getRow(filaTotGen);
    rg.getCell(1).value = 'TOTAL GENERAL';
    for (let c = 1; c <= lastMesCol; c++) { rg.getCell(c).fill = fill(AZUL2); rg.getCell(c).font = { bold: true, color: { argb: 'FFFFFFFF' } }; }
    MES_COLS.forEach((ym, i) => { const col = colLetter(E + i); rg.getCell(E + i).value = { formula: `${col}${filaTotFijo}+${col}${filaTotVar}` }; rg.getCell(E + i).numFmt = FMT_TOT; });
    const filaNoc = filaTotGen + 2;
    wf.getCell(filaNoc, 1).value = 'Nº facturas con OC';
    wf.getCell(filaNoc, 2).value = 'Facturas con OC en el mes del flujo';
    MES_COLS.forEach((ym, i) => (wf.getCell(filaNoc, E + i).value = nFactOC[ym] || 0));
    const filaCtl = filaNoc + 1;
    wf.getCell(filaCtl, 1).value = 'Control (fila 12 − Flujo)';
    wf.getCell(filaCtl, 2).value = 'Debe ser 0: "Total facturas con OC" del estado de pago menos TOTAL GENERAL.';
    MES_COLS.forEach((ym, i) => { const col = colLetter(E + i); wf.getCell(filaCtl, E + i).value = { formula: `${col}12-${col}${filaTotGen}` }; wf.getCell(filaCtl, E + i).numFmt = FMT_NUM; });
    [filaNoc, filaCtl].forEach((x) => (wf.getRow(x).font = { color: { argb: GRIS } }));

    // bloque resumen (filas 3–6) y estado de pago (8–14)
    const hdrMes = (row) => { MES_COLS.forEach((ym, i) => { row.getCell(E + i).value = { formula: `${colLetter(E + i)}$${ROW_HDR}` , result: Core.mesNombre(ym) }; }); };
    wf.getCell('A3').value = 'Resumen por tipo de costo'; hdrMes(wf.getRow(3)); header(wf.getRow(3), 1, lastMesCol);
    wf.getCell('A4').value = 'Total General Fijo'; wf.getCell('A5').value = 'Total General Variable'; wf.getCell('A6').value = 'TOTAL (Fijo + Variable)';
    MES_COLS.forEach((ym, i) => {
      const col = colLetter(E + i);
      wf.getCell(`${col}4`).value = { formula: `${col}${filaTotFijo}` };
      wf.getCell(`${col}5`).value = { formula: `${col}${filaTotVar}` };
      wf.getCell(`${col}6`).value = { formula: `${col}4+${col}5` };
      [4, 5, 6].forEach((x) => (wf.getCell(`${col}${x}`).numFmt = FMT_TOT));
    });
    wf.getCell('A6').font = { bold: true };
    wf.getCell('A8').value = 'Estado de pago de las compras con OC – facturas con OC en el mes del flujo (neto)';
    hdrMes(wf.getRow(8));
    MES_COLS.forEach((ym, i) => (wf.getCell(8, cntCol + i).value = 'Nº ' + Core.mesNombre(ym) + (ym.slice(0, 4) !== String(anio) ? ' ' + ym.slice(0, 4) : '')));
    header(wf.getRow(8), 1, lastMesCol); header(wf.getRow(8), cntCol, cntCol + MES_COLS.length - 1);
    {
      const EPO = Core.estadoPagoOC(M, MES_COLS);
      const filas = EPO.estados.map(([k, label]) => [k, label]).concat([['__tot', 'Total facturas con OC'], ['sinfact', EPO.sinFact]]);
      filas.forEach(([k, label], j) => {
        const rr = 9 + j;
        wf.getCell(rr, 1).value = label;
        MES_COLS.forEach((ym, i) => {
          const c = k === '__tot' ? EPO.estados.reduce((t, [kk]) => ({ monto: t.monto + EPO.get(kk, ym).monto, n: t.n + EPO.get(kk, ym).docs.length }), { monto: 0, n: 0 }) : { monto: EPO.get(k, ym).monto, n: EPO.get(k, ym).docs.length };
          wf.getCell(rr, E + i).value = r0(c.monto); wf.getCell(rr, E + i).numFmt = FMT_PESO;
          wf.getCell(rr, cntCol + i).value = c.n;
        });
      });
      wf.getRow(12).font = { bold: true };
    }
    wf.getCell('A15').value = 'Igual que la página: cada factura con OC en el mes del flujo elegido, según su estado en la hoja de pagos (pagada, parcialmente pagada o pendiente). La última fila es el saldo de las OC aún sin factura, en su mes de emisión.';
    wf.getCell('A15').font = { italic: true, color: { argb: GRIS } };
    wf.getCell('A16').value = 'Año'; wf.getCell('A16').font = { bold: true };
    wf.getCell('B16').value = anio;
    wf.getCell('C16').value = 'Monto neto de cada factura con OC, en la cuenta contable y el mes del flujo elegidos en la página (cruce factura–OC por monto y auxiliar; no se usan los códigos de producto de la OC). Anuladas y bancos excluidos.';
    MES_COLS.forEach((ym, i) => {
      const col = colLetter(E + i);
      const yearRef = ym.slice(0, 4) === String(anio) ? '$B$16' : ym.slice(0, 4);
      wf.getCell(`${col}17`).value = { formula: `DATE(${yearRef},MATCH(UPPER(TRIM(${col}$${ROW_HDR})),{"ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"},0),1)`, result: dateOf(ym) };
      wf.getCell(`${col}17`).numFmt = 'mmm-yy';
      wf.getCell(`${col}17`).font = { size: 8, color: { argb: GRIS } };
    });
    const hdrFlujo = (row) => { ['Tipo de costo', 'Ítem Presupuesto', 'Código Cuenta', 'Descripción cuenta'].forEach((t, i) => (row.getCell(i + 1).value = t)); MES_COLS.forEach((ym, i) => (row.getCell(E + i).value = Core.mesNombre(ym))); header(row, 1, lastMesCol, AZUL2); };
    hdrFlujo(wf.getRow(ROW_HDR)); hdrFlujo(wf.getRow(filaHdrVar));
    wf.getColumn(1).width = 16; wf.getColumn(2).width = 52; wf.getColumn(3).width = 12; wf.getColumn(4).width = 40;
    for (let c = E; c <= cntCol + MES_COLS.length; c++) wf.getColumn(c).width = 18;

    // ─────────── FLUJO PRESUPUESTARIO (igual que la página: facturas y boletas por mes del flujo + saldo OC + ingreso manual) ───────────
    {
      const wp2 = wb.addWorksheet('FLUJO PRESUPUESTARIO');
      wp2.getCell('A1').value = 'FLUJO PRESUPUESTARIO (montos netos, mes del flujo)'; wp2.getCell('A1').font = { bold: true, size: 14, color: { argb: AZUL } };
      wp2.getCell('A2').value = 'Gasto del mes = cada factura y boleta en la cuenta y el mes del flujo elegidos (pagadas o no) + ingresos manuales. Igual que "Flujo presupuestario" de la página.';
      const cp = Core.controlPresupuestario(M, { desde, hasta });
      const grupos = {};
      cp.rows.forEach((x) => { const k = x.tipo + '|' + x.item + '|' + x.cuenta; (grupos[k] = grupos[k] || { tipo: x.tipo, item: x.item, cuenta: x.cuenta, desc: x.descCuenta, m: {}, man: 0 }); grupos[k].m[x.mes] = (grupos[k].m[x.mes] || 0) + x.gasto; grupos[k].man += x.manual; });
      const ordenP = (g) => { const p = M.plan.find((x) => x.item === g.item && x.tipo === g.tipo) || M.plan.find((x) => x.cuenta === g.cuenta); return p ? p.orden : 99999; };
      const MS = [...new Set(cp.rows.map((x) => x.mes))].sort();
      const gs = Object.values(grupos).filter((g) => MS.some((m) => Math.abs(g.m[m] || 0) > 0.5));
      const hr = wp2.getRow(4);
      ['Tipo de costo', 'Ítem presupuesto', 'Código cuenta', 'Descripción cuenta'].concat(MS.map((m) => mesLabel(m)), ['Total', 'Incluye ingreso manual']).forEach((t, i) => (hr.getCell(i + 1).value = t));
      header(hr, 1, MS.length + 6);
      let rr = 5;
      const totFilas = [];
      ['Fijo', 'Variable', ''].forEach((tp) => {
        const sel = gs.filter((g) => (tp ? g.tipo === tp : g.tipo !== 'Fijo' && g.tipo !== 'Variable')).sort((a, b) => ordenP(a) - ordenP(b));
        if (!sel.length) return;
        const ini = rr;
        sel.forEach((g) => {
          const row = wp2.getRow(rr);
          [g.tipo || 'Sin tipo', g.item, g.cuenta, g.desc || M.descCuenta[g.cuenta] || ''].forEach((v, i) => (row.getCell(i + 1).value = v));
          MS.forEach((m, i) => { row.getCell(5 + i).value = r0(g.m[m] || 0); row.getCell(5 + i).numFmt = FMT_NUM; });
          const L1 = colLetter(5), L2 = colLetter(4 + MS.length);
          row.getCell(5 + MS.length).value = { formula: `SUM(${L1}${rr}:${L2}${rr})`, result: r0(MS.reduce((t, m) => t + (g.m[m] || 0), 0)) }; row.getCell(5 + MS.length).numFmt = FMT_NUM;
          row.getCell(6 + MS.length).value = g.man ? r0(g.man) : null; row.getCell(6 + MS.length).numFmt = FMT_NUM;
          rr++;
        });
        const tr = wp2.getRow(rr);
        tr.getCell(1).value = 'Total ' + (tp === 'Fijo' ? 'Costos Fijos' : tp === 'Variable' ? 'Costos Variables' : 'sin tipo / sin clasificar');
        for (let c = 1; c <= MS.length + 6; c++) { tr.getCell(c).fill = fill(CELESTE); tr.getCell(c).font = { bold: true }; }
        for (let i = 0; i <= MS.length; i++) { const L = colLetter(5 + i); tr.getCell(5 + i).value = { formula: `SUM(${L}${ini}:${L}${rr - 1})` }; tr.getCell(5 + i).numFmt = FMT_TOT; }
        totFilas.push(rr); rr += 2;
      });
      const tg = wp2.getRow(rr);
      tg.getCell(1).value = 'TOTAL GENERAL';
      for (let c = 1; c <= MS.length + 6; c++) { tg.getCell(c).fill = fill(AZUL2); tg.getCell(c).font = { bold: true, color: { argb: 'FFFFFFFF' } }; }
      for (let i = 0; i <= MS.length; i++) { const L = colLetter(5 + i); tg.getCell(5 + i).value = { formula: totFilas.map((x) => L + x).join('+') || '0' }; tg.getCell(5 + i).numFmt = FMT_TOT; }
      [12, 34, 14, 30].concat(MS.map(() => 15), [16, 14]).forEach((w, i) => (wp2.getColumn(i + 1).width = w));
    }

    // ─────────── OC <año> ───────────
    const wo = wb.addWorksheet(OCS);
    wo.getCell('A1').value = 'Infome de Ordenes de Compra con detalle de Productos';
    wo.getCell('A2').value = 'Valores en Moneda de Origen';
    const fechas = ocs.map((o) => o.fEmision).sort();
    const dmy = (iso) => (iso ? iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4) : '');
    wo.getCell('A3').value = `Desde ${dmy(fechas[0])} Hasta ${dmy(fechas[fechas.length - 1])}`;
    ['A1', 'A2', 'A3'].forEach((a) => (wo.getCell(a).font = { bold: true }));
    wo.getCell('AA3').value = 'Tolerancia cruce aproximado ($)';
    wo.getCell('AB3').value = M.cfg.tolerancia;
    wo.getCell('AB3').fill = fill(AMARILLO); wo.getCell('AB3').font = { color: { argb: 'FF0000FF' } }; wo.getCell('AB3').numFmt = '#,##0';
    wo.getCell('AA4').value = 'Diferencia bajo la cual el saldo de la OC se considera cero. Solo informativa: la conciliación automática usa coincidencias exactas.';
    const H7 = ['Nº Orden', 'Estado', 'Etapa', 'Fecha Emisión', 'Fecha Entrega', 'Proveedor', 'Area de Negocio', ' ', 'Total'];
    const EXTRA = { 17: 'Folios LC asociados', 19: 'RUT proveedor (equivalencia)', 23: 'Mes emisión (incl. nulas)', 24: 'Estado pago OC', 25: 'Neto OC (Sub Total)', 26: 'Libro(s) de compras', 27: 'Nº facturas con RUT + total exacto', 28: 'Nº facturas asociadas', 29: 'Neto facturado (asociado, neto + exento)', 30: 'Saldo OC por facturar', 31: 'Estado de facturación', 32: 'Estado de control', 33: 'Tipo de cruce', 34: 'Observaciones' };
    const LINEA_EXTRA = { 18: 'Cuenta contable (según factura)', 19: 'Descripción cuenta', 20: 'Mes (no nulas)', 21: 'Nº OC', 22: 'Proveedor', 34: 'Ítem presupuestario (según factura)', 35: 'Tipo de costo', 36: 'Mes del flujo de la factura' };
    let ro = 7;
    const hdr7 = wo.getRow(7);
    H7.forEach((t, i) => (hdr7.getCell(i + 1).value = t));
    Object.entries(EXTRA).forEach(([c, t]) => (hdr7.getCell(Number(c)).value = t));
    hdr7.font = { bold: true };
    const exactasPorOC = {};
    Object.values(M.propuestas).forEach((p) => p.exactas.forEach((e) => (exactasPorOC[e.oc] = (exactasPorOC[e.oc] || 0) + 1)));
    ro = 8;
    ocs.forEach((o, idx) => {
      if (idx > 0) {
        const h = wo.getRow(ro);
        H7.forEach((t, i) => (h.getCell(i + 1).value = t));
        h.font = { bold: true };
        ro++;
      }
      const row = wo.getRow(ro);
      [o.num, o.estado, o.etapa || ' ', dmy(o.fEmision), dmy(o.fEntrega), o.proveedor, o.area || null, o.moneda, o.total].forEach((v, i) => (row.getCell(i + 1).value = v));
      const facts = o.facts.map((a) => M.facts[a.fact]);
      row.getCell(17).value = facts.length ? facts.map((f) => f.folio).join(' / ') : 'Sin folio';
      row.getCell(19).value = o.rut || 'Sin RUT asignado';
      row.getCell(23).value = dateOf(o.mes); row.getCell(23).numFmt = 'mmm/yyyy';
      row.getCell(24).value = ESTADO_OC_X[o.estadoPago] || o.estadoPago;
      const ini = ro + 3, fin = ro + 2 + o.lineas.length;
      row.getCell(25).value = { formula: `SUMIFS($H$${ini}:$H$${fin},$U$${ini}:$U$${fin},A${ro})`, result: r0(o.netoOC) };
      row.getCell(26).value = [...new Set(facts.map((f) => mesLabel(f.periodo)))].join(' / ');
      row.getCell(27).value = exactasPorOC[o.num] || 0;
      row.getCell(28).value = o.facts.length;
      row.getCell(29).value = r0(o.asignado);
      row.getCell(30).value = { formula: `IF(B${ro}="Nula",0,IF(Y${ro}-AC${ro}<=$AB$3,0,Y${ro}-AC${ro}))`, result: o.nula ? 0 : (o.netoOC - o.asignado <= M.cfg.tolerancia ? 0 : r0(o.netoOC - o.asignado)) };
      row.getCell(31).value = o.estadoFact; row.getCell(32).value = o.estadoControl; row.getCell(33).value = o.tipoCruce || '';
      row.getCell(34).value = o.problemas.join(' | ');
      [9, 25, 29, 30].forEach((c) => (row.getCell(c).numFmt = FMT_NUM));
      if (o.nula) row.font = { color: { argb: GRIS }, strike: false };
      ro += 2;
      const lh = wo.getRow(ro);
      ['Línea', 'Producto', 'Descripción', 'U.Medida', 'Cantidad', 'P.Unitario', 'Sub Total', 'Desc 1', 'Desc 2', 'Desc 3', 'Desc 4', 'Desc 5', 'Total Desc', 'Fecha Entrega', 'Total Movimiento'].forEach((t, i) => (lh.getCell(i + 2).value = t));
      Object.entries(LINEA_EXTRA).forEach(([c, t]) => (lh.getCell(Number(c)).value = t));
      lh.font = { bold: true };
      ro++;
      const cfo = Core.cuentaOCSegunFactura(M, o);
      o.lineas.forEach((l) => {
        const lr = wo.getRow(ro);
        lr.getCell(18).value = cfo.estado === 'Según factura' || cfo.estado === 'Varias' ? cfo.cuenta : cfo.txt;
        lr.getCell(19).value = cfo.estado === 'Según factura' ? M.descCuenta[cfo.cuenta] || '' : null;
        lr.getCell(34).value = cfo.estado === 'Según factura' || cfo.estado === 'Varias' ? cfo.item : null; lr.getCell(35).value = cfo.tipo || null;
        lr.getCell(36).value = cfo.meses.map(mesLabel).join(' / ') || null;
        [l.l, l.cod, l.desc, l.um, l.cant, l.pu, l.neto, 0, 0, 0, 0, 0, 0, dmy(l.fEnt), l.neto].forEach((v, i) => (lr.getCell(i + 2).value = v));
        // Sub Total original se conserva cuando no hay descuentos; con descuentos, H = neto (Sub Total − descuentos) y N = descuento
        if (l.dsc) { lr.getCell(8).value = l.neto; lr.getCell(14).value = l.dsc; }
        lr.getCell(20).value = o.nula ? '' : dateOf(o.mes); lr.getCell(20).numFmt = 'mmm/yyyy';
        lr.getCell(21).value = o.num; lr.getCell(22).value = o.proveedor;
        [7, 8, 16].forEach((c) => (lr.getCell(c).numFmt = FMT_NUM));
        ro++;
      });
      ro++;
    });
    [9.4, 10.3, 14.4, 40, 13, 50, 15, 6, 12, 8, 6, 6, 6, 10, 13, 17, 21, 18, 30, 12, 10, 36, 12, 30, 14, 22, 10, 10, 16, 16, 24, 30, 22, 40, 12].forEach((w, i) => (wo.getColumn(i + 1).width = w));

    // ─────────── Detalle OC por Mes ───────────
    const wd = wb.addWorksheet('Detalle OC por Mes');
    wd.getCell('A1').value = 'Detalle de OC por mes de emisión – monto neto por producto';
    wd.getCell('A1').font = { bold: true, size: 14 };
    wd.getCell('A2').value = 'Monto neto = Sub Total de la línea. OC nulas excluidas. Generado desde la página de control presupuestario.';
    const hd = wd.getRow(4);
    ['Mes emisión', 'Nº OC', 'Proveedor', 'Producto', 'Descripción producto', 'Monto neto (Sub Total)', 'Estado de pago OC', 'Facturas asociadas', 'Ítem presupuestario (según factura)', 'Cuenta contable (según factura)', 'Mes del flujo de la factura'].forEach((t, i) => (hd.getCell(i + (i < 8 ? 1 : 9)).value = t));
    ['Mes emisión', 'Nº OC emitidas', 'Nº productos (líneas)', 'Monto neto total'].forEach((t, i) => (hd.getCell(12 + i).value = t));
    header(hd, 1, 8); header(hd, 12, 15); header(hd, 17, 19);
    let rd = 5;
    ocs.filter((o) => !o.nula).sort((a, b) => (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : Number(a.num) - Number(b.num))).forEach((o) => { const cfo = Core.cuentaOCSegunFactura(M, o); o.lineas.forEach((l) => {
      const row = wd.getRow(rd++);
      const okc = cfo.estado === 'Según factura' || cfo.estado === 'Varias';
      [okc ? cfo.item : cfo.txt, okc ? cfo.cuenta : null, cfo.meses.map(mesLabel).join(' / ') || null].forEach((v, i) => (row.getCell(17 + i).value = v));
      [dateOf(o.mes), o.num, o.proveedor, l.cod, l.desc, l.neto, ESTADO_OC_X[o.estadoPago] || o.estadoPago, o.facts.map((a) => M.facts[a.fact] && M.facts[a.fact].folio).filter(Boolean).join(' / ') || 'Sin factura'].forEach((v, i) => (row.getCell(i + 1).value = v));
      row.getCell(1).numFmt = 'mmmm yyyy'; row.getCell(6).numFmt = FMT_NUM;
    }); });
    MES_COLS.forEach((ym, i) => {
      const row = wd.getRow(5 + i);
      row.getCell(12).value = dateOf(ym); row.getCell(12).numFmt = 'mmmm yyyy';
      row.getCell(13).value = ocs.filter((o) => o.mes === ym && !o.nula).length;
      row.getCell(14).value = { formula: `COUNTIFS(${qs}!$T$1:$T$${NMAX},L${5 + i})` };
      row.getCell(15).value = { formula: `SUMIFS(${qs}!$H$1:$H$${NMAX},${qs}!$T$1:$T$${NMAX},L${5 + i})`, result: r0(sumMes[ym] || 0) };
      row.getCell(15).numFmt = FMT_NUM;
    });
    [14, 8, 40, 14, 50, 16, 24, 24, 2, 2, 2, 16, 14, 14, 18, 2, 40, 16, 16].forEach((w, i) => (wd.getColumn(i + 1).width = w));

    // ─────────── Libros de compras ───────────
    const LC_HDR = ['Nro', 'Tipo Doc', 'Tipo Compra', 'RUT Proveedor', 'Razon Social', 'Folio', 'Fecha Docto', 'Fecha Recepcion', 'Fecha Acuse', 'Monto Exento', 'Monto Neto', 'Monto IVA Recuperable', 'Monto Iva No Recuperable', 'Codigo IVA No Rec.', 'Monto Total',
      'Nº OC asignada', 'OC candidatas (exactas)', 'Estado Pago (manual / provisorio)', 'Nº OC manual', 'Estado en hoja PAGOS', 'Monto pagado', 'Saldo por pagar', 'Estado pago final', 'Tipo de cruce OC', 'Mes emisión OC',
      'Mes imputación presupuestaria', 'Cuenta contable', 'Ítem presupuestario', 'Tipo de costo', 'Neto asignado a OC', 'Neto sin OC', 'En flujo presupuestario', 'Fecha de pago', 'Tipo proveedor', 'Descripción', 'Observaciones'];
    libros.forEach((ym) => {
      const ws = wb.addWorksheet(nombreLC(ym));
      const h = ws.getRow(1);
      LC_HDR.forEach((t, i) => (h.getCell(i + 1).value = t));
      h.font = { bold: true };
      for (let c = 16; c <= LC_HDR.length; c++) h.getCell(c).fill = fill(CELESTE);
      ws.getCell(1, 26).fill = fill(AMARILLO);
      const fs = Object.values(M.facts).filter((f) => !f.esBH && f.periodo === ym).sort((a, b) => (a.nro || 1e9) - (b.nro || 1e9) || (a.fRecep < b.fRecep ? -1 : 1));
      fs.forEach((f, i) => {
        const row = ws.getRow(i + 2);
        const prop = M.propuestas[f.key];
        const ocsF = f.assocs.map((a) => a.oc).concat(f.ocExternas || []);
        const manual = f.assocs.filter((a) => /manual/i.test(a.origen)).map((a) => a.oc).concat(f.ocExternas || []);
        const partes = Core.partesFactura(M, f);
        const ctas = [...new Set(partes.map((p) => p.cuenta))];
        const items = [...new Set(partes.map((p) => p.item).filter(Boolean))];
        const tipos = [...new Set(partes.map((p) => p.tipo).filter(Boolean))];
        const mesOC = f.assocs.length ? M.ocs[f.assocs[0].oc].mes : '';
        const vals = [f.nro || i + 1, f.tipo, f.tipoCompra, f.rut, f.razon, isNaN(Number(f.folio)) ? f.folio : Number(f.folio), dateISO(f.fDoc), dateISO(f.fRecep), dateISO(f.fAcuse), f.exento, f.neto, f.iva, f.ivaNoRec || null, f.codIvaNoRec || null, f.total,
          ocsF.length ? ocsF.join(' / ') : 'Sin OC', prop ? prop.exactas.length : 0, f.estadoManual || null, manual.join(' / ') || null,
          f.pago ? f.pago.estado : 'Sin registro en PAGOS', f.pago ? f.pagado : 0, f.pago ? f.saldo : f.total, f.estadoPago,
          [...new Set(f.assocs.map((a) => a.origen))].join(' / ') || (f.ocExternas && f.ocExternas.length ? 'OC fuera de las cargas' : 'Sin OC'), dateOf(mesOC),
          dateOf(f.mesImput), ctas.length > 1 ? 'Varias: ' + ctas.join(', ') : ctas[0], items.join(' / '), tipos.join(' / '), r0(f.asignado), r0(f.netoDoc - f.asignado),
          f.enFlujo ? 'Sí' : 'No – ' + f.exclMotivo, dateISO(f.fechaPago), f.clase, f.descripcion || null, f.problemas.concat(f.nota ? [f.nota] : []).concat(imputTxt(f) ? [imputTxt(f)] : []).concat(f.sinOC && !f.conciliada ? ['No requiere OC (regla del proveedor)'] : []).join(' | ') || null];
        vals.forEach((v, j) => (row.getCell(j + 1).value = v === undefined ? null : v));
        [7, 8, 9, 33].forEach((c) => (row.getCell(c).numFmt = 'dd-mm-yyyy'));
        [25, 26].forEach((c) => (row.getCell(c).numFmt = 'mmm/yyyy'));
        [10, 11, 12, 13, 15, 21, 22, 30, 31].forEach((c) => (row.getCell(c).numFmt = FMT_NUM));
        if (!f.enFlujo) row.font = { color: { argb: GRIS } };
        if (f.mesImput !== f.periodo) row.getCell(26).font = { bold: true, color: { argb: 'FF0000FF' } };
      });
      [5, 8, 10, 13, 38, 11, 12, 12, 12, 12, 12, 12, 10, 8, 13, 16, 10, 14, 12, 18, 12, 12, 18, 22, 12, 14, 22, 30, 10, 14, 12, 24, 12, 13, 40, 40].forEach((w, i) => (ws.getColumn(i + 1).width = w));
      ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: LC_HDR.length } };
    });

    // ─────────── Equivalencias ───────────
    const we = wb.addWorksheet('Equivalencias');
    ['CodAux', 'NomAux', 'Rut', 'Rut sin punto ni guion', 'Proveedor (hoja oc)', 'RUT asignado', 'Razón social en libros', 'Similitud (cálculo inicial)', 'Estado', 'Cod aux asignado', 'Fuente', 'Observaciones'].forEach((t, i) => (we.getCell(1, i + 1).value = t));
    header(we.getRow(1), 5, 12); we.getCell(1, 1).font = we.getCell(1, 2).font = we.getCell(1, 3).font = we.getCell(1, 4).font = { bold: true };
    we.getCell('N1').value = 'El RUT de cada proveedor de OC se toma de la equivalencia confirmada en la página y, si no existe, del maestro de auxiliares Softland (NomAux → Rut). Las correcciones se hacen en la página (Proveedores y auxiliares) y quedan en el historial.';
    M.aux.forEach((a, i) => {
      const row = we.getRow(i + 2);
      row.getCell(1).value = a.cod; row.getCell(2).value = a.nom; row.getCell(3).value = fmtRut(a.rut);
      row.getCell(4).value = { formula: `SUBSTITUTE(SUBSTITUTE(C${i + 2},".",""),"-","")`, result: (a.rut || '').replace(/-/g, '') };
      row.getCell(1).numFmt = '@';
    });
    Object.values(M.provs).sort((a, b) => (a.nombre < b.nombre ? -1 : 1)).forEach((p, i) => {
      const row = we.getRow(i + 2);
      [p.nombre, p.rut || null, p.razonSII || (p.rut ? 'RUT no encontrado' : ''), Math.round(Core.similitud(p.nombre, p.razonSII) * 100) / 100, p.estado, p.codAux, p.fuente, p.problemas.join(' | ') || null].forEach((v, j) => (row.getCell(5 + j).value = v));
      if (p.estado === 'Revisar' || p.estado === 'Sin RUT') row.getCell(9).fill = fill('FFFCE4D6');
    });
    [10, 40, 13, 12, 44, 13, 40, 10, 14, 10, 30, 50].forEach((w, i) => (we.getColumn(i + 1).width = w));

    // ─────────── PAGOS ───────────
    const wpg = wb.addWorksheet('PAGOS ');
    ['Proveedor', 'RUT', 'Tipo', 'Folio', 'Fecha doc.', 'Vencimiento', 'Semana', 'Total', 'Pagado', 'NC aplicada', 'Saldo', 'Estado', 'Vencida', 'Días', 'Libro de Compras', 'Nº OC asociada', 'Estado (clasificado)'].forEach((t, i) => (wpg.getCell(1, i + 1).value = t));
    ['Resumen por estado', 'Nº docs', 'Total', 'Pagado', 'Saldo'].forEach((t, i) => (wpg.getCell(1, 19 + i).value = t));
    wpg.getRow(1).font = { bold: true };
    const pagos = Object.values(M.pagos).sort((a, b) => (a.fDoc < b.fDoc ? -1 : a.fDoc > b.fDoc ? 1 : 0));
    const NPG = pagos.length + 2;
    pagos.forEach((p, i) => {
      const row = wpg.getRow(i + 2), f = M.facts[p.key];
      [p.proveedor, p.rut, p.tipoTxt, isNaN(Number(p.folio)) ? p.folio : Number(p.folio), p.fDoc, p.fVenc, p.semana, p.total, p.pagado, p.nc, p.saldo, p.estado, p.vencida || null, p.dias,
        f ? mesLabel(f.periodo) : 'No está en LC', f ? (f.assocs.map((a) => a.oc).concat(f.ocExternas || []).join(' / ') || 'Sin OC') : null].forEach((v, j) => (row.getCell(j + 1).value = v));
      const est = /^(PAGADA|SOBREPAGO)$/i.test(p.estado) ? 'Pagada' : /^PARCIAL$/i.test(p.estado) ? 'Parcialmente pagada' : /^NC/i.test(p.estado) ? 'Nota de crédito' : 'Pendiente';
      row.getCell(17).value = { formula: `IF(B${i + 2}="","",IF(OR(L${i + 2}="Pagada",L${i + 2}="Sobrepago"),"Pagada",IF(L${i + 2}="Parcial","Parcialmente pagada",IF(LEFT(L${i + 2},2)="NC","Nota de crédito","Pendiente"))))`, result: est };
      [8, 9, 10, 11].forEach((c) => (row.getCell(c).numFmt = FMT_NUM));
    });
    ['Pagada', 'Parcialmente pagada', 'Pendiente', 'Nota de crédito'].forEach((st, i) => {
      const rr = i + 2;
      wpg.getCell(rr, 19).value = st;
      wpg.getCell(rr, 20).value = { formula: `COUNTIFS($Q$2:$Q$${NPG},$S${rr})` };
      wpg.getCell(rr, 21).value = { formula: `SUMIFS($H$2:$H$${NPG},$Q$2:$Q$${NPG},$S${rr})` };
      wpg.getCell(rr, 22).value = { formula: `SUMIFS($I$2:$I$${NPG},$Q$2:$Q$${NPG},$S${rr})` };
      wpg.getCell(rr, 23).value = { formula: `SUMIFS($K$2:$K$${NPG},$Q$2:$Q$${NPG},$S${rr})` };
      [21, 22, 23].forEach((c) => (wpg.getCell(rr, c).numFmt = FMT_NUM));
    });
    wpg.getCell(6, 19).value = 'Total';
    [20, 21, 22, 23].forEach((c) => { wpg.getCell(6, c).value = { formula: `SUM(${colLetter(c)}2:${colLetter(c)}5)` }; wpg.getCell(6, c).numFmt = FMT_NUM; });
    wpg.getRow(6).font = { bold: true };
    if (M.pagosArchivo) wpg.getCell(8, 19).value = `Fuente: ${M.pagosArchivo} (carga del ${String(M.pagosFecha).slice(0, 10)})`;
    [40, 13, 14, 12, 11, 11, 10, 13, 13, 12, 13, 12, 8, 6, 16, 16, 18, 2, 20, 9, 15, 15, 15].forEach((w, i) => (wpg.getColumn(i + 1).width = w));

    // ─────────── BOLETAS DE HONORARIOS ───────────
    const bhs = Object.values(M.facts).filter((f) => f.esBH && (f.imputaciones.some((x) => enRango(x.mes)) || enRango(f.periodo))).sort((a, b) => (a.periodo < b.periodo ? -1 : a.periodo > b.periodo ? 1 : a.rut < b.rut ? -1 : 1));
    const wb2 = wb.addWorksheet('BOLETAS HONORARIOS Y TERCEROS');
    ['RUT Proveedor', 'Razon Social', 'Folio', 'Fecha', 'Descripción', 'Monto bruto', 'Retención', 'Líquido', 'Mes del flujo', 'Monto al flujo (líquido)', 'Tipo de costo', 'Ítem', 'Cuenta', 'Nº OC', 'Estado pago', 'En flujo', 'Observaciones', 'Tipo de boleta'].forEach((t, i) => (wb2.getCell(1, i + 1).value = t));
    header(wb2.getRow(1), 1, 18);
    let rb = 2;
    bhs.forEach((f) => {
      const cl = Core.partesFactura(M, f);
      f.imputaciones.forEach((imp) => {
        const row = wb2.getRow(rb++);
        [f.rut, f.razon, isNaN(Number(f.folio)) ? f.folio : Number(f.folio), dateISO(f.fDoc), f.descripcion || null, f.total, f.retencion || null, f.liquido || null, dateOf(imp.mes), r0(imp.monto),
          [...new Set(cl.map((p) => p.tipo).filter(Boolean))].join(' / '), [...new Set(cl.map((p) => p.item).filter(Boolean))].join(' / '), [...new Set(cl.map((p) => p.cuenta))].join(' / '),
          f.assocs.map((a) => a.oc).join(' / ') || null, f.estadoPago, f.enFlujo ? 'Sí' : 'No – ' + f.exclMotivo, f.problemas.join(' | ') || null, f.tipo === 'BTE' ? 'Boleta de terceros' : 'Boleta de honorarios'].forEach((v, j) => (row.getCell(j + 1).value = v));
        row.getCell(4).numFmt = 'dd-mm-yyyy'; row.getCell(9).numFmt = 'mmm-yyyy';
        [6, 7, 8, 10].forEach((c) => (row.getCell(c).numFmt = FMT_NUM));
      });
    });
    if (rb > 2) { const tr = wb2.getRow(rb); tr.getCell(1).value = 'Total'; tr.getCell(10).value = { formula: `SUM(J2:J${rb - 1})` }; tr.getCell(10).numFmt = FMT_TOT; tr.font = { bold: true }; }
    [13, 36, 8, 11, 50, 13, 12, 12, 11, 15, 9, 40, 13, 9, 18, 10, 40, 20].forEach((w, i) => (wb2.getColumn(i + 1).width = w));

    // ─────────── GASTOS MANUALES ───────────
    const wm = wb.addWorksheet('GASTOS MANUALES');
    ['Mes', 'Tipo de costo', 'Ítem presupuestario', 'Cuenta', 'Descripción', 'Monto neto', 'Pagado', 'Respaldo', 'Ingresado por', 'Fecha ingreso'].forEach((t, i) => (wm.getCell(1, i + 1).value = t));
    header(wm.getRow(1), 1, 10);
    const mans = (M.manuales || []).filter((g) => enRango(g.mes)).sort((a, b) => (a.mes < b.mes ? -1 : 1));
    mans.forEach((g, i) => {
      const row = wm.getRow(i + 2);
      [dateOf(g.mes), g.tipo || null, g.item || null, g.cuenta, g.desc || null, r0(g.neto), r0(g.pagado), g.respaldo || null, g.u || null, g.t ? String(g.t).slice(0, 10) : null].forEach((v, j) => (row.getCell(j + 1).value = v));
      row.getCell(1).numFmt = 'mmm-yyyy'; [6, 7].forEach((c) => (row.getCell(c).numFmt = FMT_NUM));
    });
    if (mans.length) { const tr = wm.getRow(mans.length + 2); tr.getCell(1).value = 'Total'; tr.getCell(6).value = { formula: `SUM(F2:F${mans.length + 1})` }; tr.getCell(6).numFmt = FMT_TOT; tr.font = { bold: true }; }
    [11, 10, 44, 13, 40, 14, 14, 30, 18, 12].forEach((w, i) => (wm.getColumn(i + 1).width = w));

    // ─────────── CONTROL PRESUPUESTARIO ───────────
    const wk = wb.addWorksheet('CONTROL PRESUPUESTARIO');
    wk.getCell('A1').value = 'Control presupuestario: gasto del flujo (facturas, boletas y manuales) y pagado';
    wk.getCell('A1').font = { bold: true, size: 14, color: { argb: AZUL } };
    wk.getCell('A2').value = 'Igual que el flujo de la página: cada factura y boleta en la cuenta y el mes del flujo elegidos (boletas por monto líquido), más ingresos manuales. Montos netos; IVA y total aparte. Bancos y documentos anulados (factura y su NC) excluidos; las NC parciales restan. El saldo de OC sin factura va aparte en la hoja FLUJO ORDENES DE COMPRA (no tiene cuenta, porque no se usan los códigos de producto).';
    wk.getCell('A2').alignment = { wrapText: true }; wk.mergeCells('A2:P2'); wk.getRow(2).height = 32;
    const KH = ['Mes', 'Tipo de costo', 'Ítem presupuestario', 'Cuenta', 'Descripción cuenta', 'Facturado (neto)', 'Facturado con OC', 'Facturado sin OC', 'Boletas (líquido, incl. en facturado)', 'Gasto manual', 'Gasto del flujo (facturado + manual)', 'IVA facturado', 'Total facturado', 'Pagado (equiv. neto)', 'Por pagar (equiv. neto)', 'Nº documentos'];
    KH.forEach((t, i) => (wk.getCell(4, i + 1).value = t));
    header(wk.getRow(4), 1, KH.length);
    const cp = Core.controlPresupuestario(M, { desde, hasta });
    let rk = 5;
    const NUMS = ['facturado', 'factConOC', 'factSinOC', 'bh', 'manual', 'gasto', 'iva', 'totalDoc', 'pagadoNeto', 'porPagarNeto'];
    const NC_ = 5 + NUMS.length;
    [...new Set(cp.rows.map((x) => x.mes))].forEach((ym) => {
      const ini = rk;
      cp.rows.filter((x) => x.mes === ym).forEach((x) => {
        const row = wk.getRow(rk++);
        [dateOf(ym), x.tipo, x.item, x.cuenta, x.descCuenta].concat(NUMS.map((k) => r0(x[k]))).concat([x.facts.length]).forEach((v, j) => (row.getCell(j + 1).value = v));
        row.getCell(1).numFmt = 'mmm-yyyy';
        for (let c = 6; c <= NC_; c++) row.getCell(c).numFmt = FMT_NUM;
        if (x.cuenta === 'SIN CLASIFICAR') row.getCell(4).fill = fill('FFFCE4D6');
      });
      const tr = wk.getRow(rk);
      tr.getCell(1).value = 'Total ' + mesLabel(ym);
      for (let c = 6; c <= NC_; c++) { tr.getCell(c).value = { formula: `SUM(${colLetter(c)}${ini}:${colLetter(c)}${rk - 1})` }; tr.getCell(c).numFmt = FMT_TOT; }
      for (let c = 1; c <= KH.length; c++) { tr.getCell(c).fill = fill(CELESTE); tr.getCell(c).font = { bold: true }; }
      rk += 2;
    });
    const res = cp.resumen;
    const resumen = [['OC anuladas', res.anuladas.n, r0(res.anuladas.neto)], ['OC con saldo aún sin factura (todas las cargas)', res.ocsPendFact, r0(res.montoPendFact)], ['Documentos excluidos del flujo (bancos, anulados u otros)', res.excluidas.n, r0(res.excluidas.neto)], ['Gasto facturado sin clasificación', '', r0(res.sinClasificar)], ['Gastos ingresados manualmente', (M.manuales || []).length, r0(res.manual)]];
    wk.getCell(rk, 1).value = 'Resumen'; wk.getCell(rk, 1).font = { bold: true };
    resumen.forEach((x, i) => { wk.getCell(rk + 1 + i, 1).value = x[0]; wk.getCell(rk + 1 + i, 4).value = x[1]; wk.getCell(rk + 1 + i, 6).value = x[2]; wk.getCell(rk + 1 + i, 6).numFmt = FMT_NUM; });
    [12, 10, 40, 14, 34, 16, 16, 16, 16, 16, 18, 14, 16, 16, 16, 10].forEach((w, i) => (wk.getColumn(i + 1).width = w));

    // ─────────── Historial ───────────
    if (opts.log && opts.log.length) {
      const wl = wb.addWorksheet('Historial de cambios');
      ['Fecha', 'Usuario', 'Módulo', 'Acción', 'Documento / clave', 'Antes', 'Después'].forEach((t, i) => (wl.getCell(1, i + 1).value = t));
      header(wl.getRow(1), 1, 7);
      opts.log.forEach((e, i) => { [e.t, e.u || '', e.mod || '', e.acc || '', e.clave || '', e.antes || '', e.despues || ''].forEach((v, j) => (wl.getCell(i + 2, j + 1).value = typeof v === 'string' ? v : JSON.stringify(v))); });
      [20, 20, 18, 30, 30, 40, 40].forEach((w, i) => (wl.getColumn(i + 1).width = w));
    }
    return wb;
  }

  /**
   * Informe para gerencia: pocas hojas, ordenadas, sin paneles fijos, listo para imprimir.
   * Mismos datos y criterios que la página (flujo por cuenta y mes elegidos, boletas por líquido, anuladas y bancos fuera).
   */
  function construirInformeGerencia(ExcelJS, M, opts) {
    const desde = opts.desde, hasta = opts.hasta;
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Control presupuestario – Provagro Pack SpA'; wb.created = new Date();
    const FONT = 'Calibri';
    const OSC = 'FF1F3864', MED = 'FFD9E1F2', SUAVE = 'FFF2F2F2', BORDE = 'FFBFBFBF';
    const NUM = '#,##0;(#,##0);"–"';
    const thin = { style: 'thin', color: { argb: BORDE } };
    const meses = [];
    for (let y = Number(desde.slice(0, 4)), m = Number(desde.slice(5, 7)); y * 100 + m <= Number(hasta.slice(0, 4)) * 100 + Number(hasta.slice(5, 7)); m === 12 ? (y++, m = 1) : m++) meses.push(y + '-' + String(m).padStart(2, '0'));
    const mesCorto = (ym) => Core.mesNombre(ym).charAt(0) + Core.mesNombre(ym).slice(1, 3).toLowerCase() + ' ' + ym.slice(0, 4);
    const periodoTxt = mesLabel(desde) + (hasta !== desde ? ' a ' + mesLabel(hasta) : '');
    const hoy = new Date(); const hoyTxt = String(hoy.getDate()).padStart(2, '0') + '-' + String(hoy.getMonth() + 1).padStart(2, '0') + '-' + hoy.getFullYear();
    const docTxt = (f) => (f.esBH ? (f.tipo === 'BTE' ? 'Boleta de terceros' : 'Boleta de honorarios') : f.sg < 0 ? 'Nota de crédito' : (TIPOS_DOC[f.tipo] || 'Documento')) + ' ' + f.folio;
    const itemDe = (f) => [...new Set(Core.partesFactura(M, f).map((p) => (p.cuenta === 'SIN CLASIFICAR' ? 'En proceso de clasificación' : p.item || (M.planPorCuenta[p.cuenta] || {}).item || p.cuenta)))].join(' / ');
    const descOC = (o) => { const ds = [...new Set((o.lineas || []).map((l) => (l.desc || '').trim()).filter(Boolean))]; return ds.slice(0, 3).join('; ') + (ds.length > 3 ? ' y otros' : ''); };
    const descDoc = (f) => f.descripcion || (f.assocs.length ? f.assocs.map((a) => (M.ocs[a.oc] ? descOC(M.ocs[a.oc]) : '')).filter(Boolean).join('; ') : '') || '';
    const tipoDe = (f) => [...new Set(Core.partesFactura(M, f).map((p) => p.tipo || (M.planPorCuenta[p.cuenta] || {}).tipo).filter(Boolean))].join(' / ');

    const nueva = (nombre, titulo, anchos) => {
      const ws = wb.addWorksheet(nombre, { properties: { defaultRowHeight: 16 }, views: [{ showGridLines: false }], pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } } });
      ws.headerFooter.oddFooter = '&L' + 'Provagro Pack SpA – Control presupuestario' + '&RPágina &P de &N';
      anchos.forEach((w, i) => (ws.getColumn(i + 1).width = w));
      ws.getCell('A1').value = 'PROVAGRO PACK SpA'; ws.getCell('A1').font = { name: FONT, size: 10, bold: true, color: { argb: 'FF7F7F7F' } };
      ws.getCell('A2').value = titulo; ws.getCell('A2').font = { name: FONT, size: 16, bold: true, color: { argb: OSC } };
      ws.getCell('A3').value = 'Período: ' + periodoTxt + '   ·   Montos netos en pesos chilenos   ·   Generado el ' + hoyTxt;
      ws.getCell('A3').font = { name: FONT, size: 10, italic: true, color: { argb: 'FF595959' } };
      ws.__r = 5;
      return ws;
    };
    const seccion = (ws, txt, nCols) => {
      const r = ws.__r;
      ws.getCell(r, 1).value = txt; ws.getCell(r, 1).font = { name: FONT, size: 12, bold: true, color: { argb: OSC } };
      for (let c = 1; c <= nCols; c++) ws.getCell(r, c).border = { bottom: { style: 'medium', color: { argb: OSC } } };
      ws.__r = r + 2;
    };
    const encabezado = (ws, cols, numDesde) => {
      const row = ws.getRow(ws.__r);
      cols.forEach((t, i) => { const c = row.getCell(i + 1); c.value = t; c.font = { name: FONT, bold: true, color: { argb: 'FFFFFFFF' }, size: 10 }; c.fill = fill(OSC); c.alignment = { vertical: 'middle', horizontal: i + 1 >= numDesde && t !== 'Qué significa' ? 'right' : 'left', wrapText: true, indent: t === 'Qué significa' ? 1 : 0 }; c.border = { top: thin, bottom: thin, left: thin, right: thin }; });
      row.height = 30; ws.__r++;
    };
    const fila = (ws, vals, { numDesde = 99, estilo = '', fmtCols = {}, expl } = {}) => {
      const row = ws.getRow(ws.__r++);
      if (expl !== undefined) { const c = row.getCell(ws.__explCol || vals.length + 1); c.value = expl || null; c.font = { name: FONT, size: 9, italic: true, color: { argb: 'FF595959' } }; c.alignment = { wrapText: true, vertical: 'middle', indent: 1 }; c.border = { bottom: thin }; if (expl) row.height = Math.max(16, Math.ceil(expl.length / 70) * 13); }
      vals.forEach((v, i) => {
        const c = row.getCell(i + 1); c.value = v === undefined ? null : v;
        c.font = { name: FONT, size: 10, bold: estilo === 'total' || estilo === 'sub' || estilo === 'gran', color: estilo === 'gran' ? { argb: 'FFFFFFFF' } : estilo === 'nota' ? { argb: 'FF595959' } : undefined, italic: estilo === 'nota' };
        c.border = estilo === 'gran' || estilo === 'total' ? { top: { style: 'thin', color: { argb: 'FF000000' } }, bottom: { style: 'thin', color: { argb: 'FF000000' } } } : { bottom: thin };
        if (estilo === 'gran') c.fill = fill(OSC); else if (estilo === 'total') c.fill = fill(MED); else if (estilo === 'sub') c.fill = fill(SUAVE);
        if (fmtCols[i + 1]) c.numFmt = fmtCols[i + 1];
        else if (i + 1 >= numDesde && typeof v === 'number') c.numFmt = NUM;
        c.alignment = { vertical: 'middle', horizontal: i + 1 >= numDesde ? 'right' : 'left', wrapText: i + 1 < numDesde };
      });
      return row;
    };
    const vacio = (ws, txt, nCols) => {
      const r = ws.__r++; ws.mergeCells(r, 1, r, nCols);
      const c = ws.getCell(r, 1); c.value = '✓  ' + txt;
      c.font = { name: FONT, size: 11, bold: true, color: { argb: 'FF375623' } }; c.fill = fill('FFE2EFDA');
      c.alignment = { vertical: 'middle', horizontal: 'left', indent: 1, wrapText: true }; c.border = { top: thin, bottom: thin, left: thin, right: thin };
      ws.getRow(r).height = 30;
    };
    const nota = (ws, txt, nCols) => { const r = ws.__r++; ws.getCell(r, 1).value = txt; ws.getCell(r, 1).font = { name: FONT, size: 9, italic: true, color: { argb: 'FF595959' } }; ws.mergeCells(r, 1, r, nCols); ws.getCell(r, 1).alignment = { wrapText: true, vertical: 'top' }; ws.getRow(r).height = Math.max(16, Math.ceil(txt.length / (nCols * 14)) * 14); };

    // datos (los mismos de la página)
    const cp = Core.controlPresupuestario(M, { desde, hasta });
    const EPO = Core.estadoPagoOC(M, meses);
    const sum = (fn, ym) => cp.rows.filter((x) => (!ym || x.mes === ym)).reduce((t, x) => t + fn(x), 0);
    const tipoGrupo = (x) => (x.cuenta === 'SIN CLASIFICAR' ? 'Sin clasificar' : x.tipo === 'Fijo' ? 'Fijo' : x.tipo === 'Variable' ? 'Variable' : 'Sin tipo');
    const docsRango = Object.values(M.facts).filter((f) => f.enFlujo && f.imputaciones.some((x) => x.mes >= desde && x.mes <= hasta));
    const montoRango = (f) => f.imputaciones.filter((x) => x.mes >= desde && x.mes <= hasta).reduce((t, x) => t + x.monto, 0);
    const mesesDe = (f) => f.imputaciones.filter((x) => x.mes >= desde && x.mes <= hasta).map((x) => mesLabel(x.mes)).join(' / ');
    const nC = meses.length + 2;
    const colsMes = meses.map(mesCorto).concat(['Total período']);
    const porMes = (fn) => meses.map((ym) => r0(fn(ym))).concat([r0(meses.reduce((t, ym) => t + fn(ym), 0))]);

    // ── 1. Resumen ──
    {
      const ws = nueva('Resumen', 'Resumen del control presupuestario', [44].concat(meses.map(() => 15), [17, 62]));
      const X = (t) => ({ numDesde: 2, expl: t });
      ws.__explCol = nC + 1;

      seccion(ws, '1. Gasto del período por mes', nC + 1);
      encabezado(ws, ['Concepto'].concat(colsMes, ['Qué significa']), 2);
      const g = (k) => (ym) => sum((x) => (tipoGrupo(x) === k ? x.gasto : 0), ym);
      fila(ws, ['Costos fijos'].concat(porMes(g('Fijo'))), X('Gastos que se repiten todos los meses independiente del nivel de operación (servicios básicos, asesorías, arriendos, seguros, etc.).'));
      fila(ws, ['Costos variables'].concat(porMes(g('Variable'))), X('Gastos que dependen del nivel de operación de la temporada (insumos, fletes, mano de obra contratista, etc.).'));
      const otros = (ym) => g('Sin tipo')(ym) + g('Sin clasificar')(ym);
      if (meses.some((ym) => Math.abs(otros(ym)) > 0.5)) fila(ws, ['Otros gastos en proceso de clasificación'].concat(porMes(otros)), X('Gastos ya recibidos y considerados en el total, cuya asignación a un ítem del presupuesto se está completando.'));
      fila(ws, ['TOTAL GASTO DEL PERÍODO'].concat(porMes((ym) => sum((x) => x.gasto, ym))), { numDesde: 2, estilo: 'gran', expl: 'Suma de todos los documentos recibidos en el mes del flujo, estén pagados o no.' });
      ws.__r++;
      fila(ws, ['Composición del gasto'].concat(colsMes.map(() => null)), { estilo: 'sub', expl: 'El mismo total, separado según su origen.' });
      fila(ws, ['Facturas con orden de compra'].concat(porMes((ym) => sum((x) => x.factConOC, ym))), X('Compras autorizadas previamente con una OC emitida en Softland.'));
      fila(ws, ['Facturas sin orden de compra'].concat(porMes((ym) => sum((x) => x.factSinOC - x.bh, ym))), X('Gastos que por su naturaleza se facturan sin OC: servicios básicos, combustible, peajes, contratistas y otros servicios (detalle en la hoja "Compras sin OC").'));
      fila(ws, ['Boletas de honorarios y de terceros (líquido)'].concat(porMes((ym) => sum((x) => x.bh, ym))), X('Monto líquido pagado al prestador. La retención de impuesto no se incluye.'));
      fila(ws, ['Gastos ingresados manualmente'].concat(porMes((ym) => sum((x) => x.manual, ym))), X('Gastos sin documento tributario (por ejemplo remuneraciones), ingresados en la página con su respaldo.'));
      ws.__r++;
      fila(ws, ['Situación de pago'].concat(colsMes.map(() => null)), { estilo: 'sub', expl: 'El mismo total, según si ya se pagó.' });
      fila(ws, ['Pagado'].concat(porMes((ym) => sum((x) => x.pagadoNeto, ym))), X('Según la hoja de pagos (CxP). Montos netos, sin IVA.'));
      fila(ws, ['Por pagar'].concat(porMes((ym) => sum((x) => x.porPagarNeto, ym))), X('Documentos recibidos que aún no se pagan (o se pagaron en parte). Montos netos, sin IVA.'));
      ws.__r++;

      seccion(ws, '2. Compras con orden de compra: estado de pago', nC + 1);
      encabezado(ws, ['Estado'].concat(colsMes, ['Qué significa']), 2);
      const EXP = { pagada: 'Facturas con OC ya pagadas completamente.', parcial: 'Facturas con OC con un abono, pero con saldo pendiente.', pendiente: 'Facturas con OC recibidas y aún no pagadas.' };
      EPO.estados.filter(([k]) => meses.some((ym) => Math.abs(EPO.get(k, ym).monto) > 0.5)).forEach(([k, label]) => fila(ws, [label].concat(porMes((ym) => EPO.get(k, ym).monto)), X(EXP[k])));
      fila(ws, ['TOTAL FACTURAS CON OC'].concat(porMes((ym) => EPO.estados.reduce((t, [k]) => t + EPO.get(k, ym).monto, 0))), { numDesde: 2, estilo: 'total', expl: 'Igual a "Facturas con orden de compra" del punto 1.' });
      ws.__r++;
      fila(ws, ['Saldo de OC emitidas aún sin factura'].concat(porMes((ym) => EPO.get('sinfact', ym).monto)), X('Compromiso de compra: OC emitidas cuya factura aún no llega (por mes de emisión de la OC). Todavía no es gasto y no está sumado en el total del período.'));
      ws.__r++;

      seccion(ws, 'Criterios', nC + 1);
      ['Cada documento se registra en el ítem presupuestario y el mes que le corresponden.',
        'Boletas de honorarios y de terceros: se considera el monto líquido (lo pagado).',
        'Las notas de crédito se descuentan del gasto; los documentos anulados no se consideran.',
        'Los cargos bancarios no forman parte de este flujo.',
        'Estado de pago según la hoja de pagos (CxP) cargada en la página.'].forEach((t) => nota(ws, '•  ' + t, nC));
    }

    // ── 2. Flujo presupuestario ──
    {
      const ws = nueva('Flujo presupuestario', 'Flujo presupuestario por ítem y mes', [11, 46, 13].concat(meses.map(() => 14), [16]));
      const N = 3 + meses.length + 1;
      encabezado(ws, ['Tipo de costo', 'Ítem presupuestario', 'Cuenta'].concat(colsMes), 4);
      const grupos = {};
      cp.rows.forEach((x) => { let tg = tipoGrupo(x); if (tg === 'Sin tipo' || tg === 'Sin clasificar') tg = 'Otros'; const k = tg + '|' + x.item + '|' + x.cuenta; (grupos[k] = grupos[k] || { tg, item: x.cuenta === 'SIN CLASIFICAR' ? 'Gastos en proceso de clasificación' : x.item, cuenta: x.cuenta === 'SIN CLASIFICAR' ? '' : x.cuenta, desc: x.cuenta === 'SIN CLASIFICAR' ? 'Gastos ya recibidos cuya asignación a un ítem del presupuesto se está completando.' : M.descCuenta[x.cuenta] || x.descCuenta || '', m: {} }); grupos[k].m[x.mes] = (grupos[k].m[x.mes] || 0) + x.gasto; });
      const ordenP = (g) => { const p = M.plan.find((x) => x.item === g.item && x.cuenta === g.cuenta) || M.planPorCuenta[g.cuenta]; return p ? p.orden : 99999; };
      const totales = [];
      [['Fijo', 'Total costos fijos'], ['Variable', 'Total costos variables'], ['Otros', 'Total otros gastos en proceso de clasificación']].forEach(([tg, lbl]) => {
        const sel = Object.values(grupos).filter((g) => g.tg === tg && meses.some((ym) => Math.abs(g.m[ym] || 0) > 0.5)).sort((a, b) => ordenP(a) - ordenP(b) || (a.item < b.item ? -1 : 1));
        if (!sel.length) return;
        sel.forEach((g) => fila(ws, [tg === 'Otros' ? 'Otros' : tg, g.item, g.cuenta].concat(porMes((ym) => g.m[ym] || 0)), { numDesde: 4 }));
        const t = porMes((ym) => sel.reduce((s, g) => s + (g.m[ym] || 0), 0));
        totales.push(t);
        fila(ws, ['', lbl, ''].concat(t), { numDesde: 4, estilo: 'total' });
        ws.__r++;
      });
      if (!totales.length) { vacio(ws, 'No hay gastos registrados en el período seleccionado.', N); ws.__r++; }
      else fila(ws, ['', 'TOTAL GENERAL', ''].concat(totales.length ? totales[0].map((_, i) => totales.reduce((s, t) => s + t[i], 0)) : colsMes.map(() => 0)), { numDesde: 4, estilo: 'gran' });
      ws.__r++;
      nota(ws, 'Incluye facturas (con y sin orden de compra), boletas de honorarios y de terceros por su monto líquido y gastos ingresados manualmente, en el ítem y el mes que les corresponden.', N);
    }

    // ── 2b. Gastos en proceso de clasificación ──
    {
      const ws = nueva('En clasificación', 'Gastos en proceso de clasificación', [13, 36, 24, 12, 48, 15, 20]);
      encabezado(ws, ['Mes', 'Proveedor', 'Documento', 'Nº OC', 'Descripción', 'Neto', 'Estado de pago'], 6);
      const enCla = (f) => Core.partesFactura(M, f).filter((p) => p.cuenta === 'SIN CLASIFICAR' || !(p.tipo || (M.planPorCuenta[p.cuenta] || {}).tipo) || !/^(Fijo|Variable)$/.test(p.tipo || (M.planPorCuenta[p.cuenta] || {}).tipo));
      const monto = (f) => { const ps = enCla(f); const k = f.netoDoc ? ps.reduce((t, p) => t + p.monto, 0) / f.netoDoc : 0; return montoRango(f) * k; };
      const fs = docsRango.filter((f) => enCla(f).length && Math.abs(monto(f)) > 0.5).sort((a, b) => (a.mesImput < b.mesImput ? -1 : a.mesImput > b.mesImput ? 1 : a.razon < b.razon ? -1 : 1));
      fs.forEach((f) => fila(ws, [mesesDe(f), f.razon, docTxt(f), f.assocs.map((a) => a.oc).join(', ') || '–', descDoc(f), r0(monto(f)), f.estadoPago], { numDesde: 6 }));
      if (!fs.length) vacio(ws, 'No hay gastos en proceso de clasificación: todos los documentos del período están asignados a un ítem del presupuesto.', 7);
      else fila(ws, ['TOTAL', fs.length + ' documentos', '', '', '', r0(fs.reduce((t, f) => t + monto(f), 0)), ''], { numDesde: 6, estilo: 'gran' });
      ws.__r++;
      nota(ws, 'Gastos ya recibidos y considerados en el total del período, cuya asignación a un ítem del presupuesto se está completando. Corresponde a la fila "Otros gastos en proceso de clasificación" del Resumen y del Flujo presupuestario.', 7);
      ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5, column: 7 } };
    }

    // ── 3. Compras con OC ──
    {
      const ws = nueva('Compras con OC', 'Facturas con orden de compra', [13, 36, 24, 10, 32, 44, 15, 20]);
      encabezado(ws, ['Mes', 'Proveedor', 'Documento', 'Nº OC', 'Ítem presupuestario', 'Descripción', 'Neto', 'Estado de pago'], 7);
      const fs = docsRango.filter((f) => f.assocs.length).sort((a, b) => (a.mesImput < b.mesImput ? -1 : a.mesImput > b.mesImput ? 1 : a.razon < b.razon ? -1 : 1));
      fs.forEach((f) => fila(ws, [mesesDe(f), f.razon, docTxt(f), f.assocs.map((a) => a.oc).join(', '), itemDe(f), descDoc(f), r0(montoRango(f)), f.estadoPago], { numDesde: 7 }));
      if (!fs.length) vacio(ws, 'No se registraron facturas con orden de compra en el período seleccionado.', 8);
      else fila(ws, ['TOTAL', fs.length + ' documentos', '', '', '', '', r0(fs.reduce((t, f) => t + montoRango(f), 0)), ''], { numDesde: 7, estilo: 'gran' });
      ws.__r++;
      nota(ws, 'Compras autorizadas previamente con una orden de compra. Neto sin IVA, en el mes que corresponde al gasto. Descripción: la registrada para el documento o, si no tiene, los productos de su orden de compra.', 8);
      ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5, column: 8 } };
    }

    // ── 4. Compras sin OC ──
    {
      const ws = nueva('Compras sin OC', 'Documentos sin orden de compra', [13, 38, 26, 32, 44, 15, 20]);
      encabezado(ws, ['Mes', 'Proveedor', 'Documento', 'Ítem presupuestario', 'Descripción', 'Neto', 'Estado de pago'], 6);
      const fs = docsRango.filter((f) => !f.assocs.length).sort((a, b) => (a.mesImput < b.mesImput ? -1 : a.mesImput > b.mesImput ? 1 : a.razon < b.razon ? -1 : 1));
      fs.forEach((f) => fila(ws, [mesesDe(f), f.razon, docTxt(f), itemDe(f), descDoc(f), r0(montoRango(f)), f.estadoPago], { numDesde: 6 }));
      if (!fs.length) vacio(ws, 'No se registraron documentos sin orden de compra en el período seleccionado.', 7);
      else fila(ws, ['TOTAL', fs.length + ' documentos', '', '', '', r0(fs.reduce((t, f) => t + montoRango(f), 0)), ''], { numDesde: 6, estilo: 'gran' });
      ws.__r++;
      nota(ws, 'Gastos que se facturan sin orden de compra: servicios básicos, combustible y peajes, contratistas, boletas de honorarios y otros servicios. Neto sin IVA (boletas por su monto líquido), en el mes que corresponde al gasto.', 7);
      ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5, column: 7 } };
    }

    // ── 5. OC sin factura ──
    {
      const ws = nueva('OC sin factura', 'Órdenes de compra con saldo aún sin factura', [13, 10, 38, 48, 16, 16, 16]);
      encabezado(ws, ['Mes de emisión', 'Nº OC', 'Proveedor', 'Descripción', 'Neto OC', 'Facturado', 'Saldo sin factura'], 5);
      const os = Object.values(M.ocs).filter((o) => !o.nula && o.mes >= desde && o.mes <= hasta && o.saldo > M.cfg.tolerancia).sort((a, b) => (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : Number(a.num) - Number(b.num)));
      os.forEach((o) => fila(ws, [mesLabel(o.mes), o.num, o.proveedor, descOC(o), r0(o.netoOC), r0(o.asignado), r0(o.saldo)], { numDesde: 5 }));
      if (!os.length) vacio(ws, 'Todas las órdenes de compra del período tienen su factura: no hay compromisos pendientes.', 7);
      else fila(ws, ['TOTAL', os.length + ' OC', '', '', r0(os.reduce((t, o) => t + o.netoOC, 0)), r0(os.reduce((t, o) => t + o.asignado, 0)), r0(os.reduce((t, o) => t + o.saldo, 0))], { numDesde: 5, estilo: 'gran' });
      ws.__r++;
      nota(ws, 'Compromisos de compra ya autorizados cuya factura aún no se recibe. Se convertirán en gasto cuando llegue la factura; no forman parte del gasto del período.', 7);
    }
    // ── 6. Anexo: detalle por cuenta del presupuesto (tabla plana, con filtros) ──
    {
      const ws = nueva('Anexo – Detalle por cuenta', 'Anexo: detalle por cuenta del presupuesto', [12, 36, 13, 15, 34, 26, 11, 10, 40, 15, 18]);
      const NCOL = 11;
      const fd = (iso) => (iso ? iso.slice(8, 10) + '-' + iso.slice(5, 7) + '-' + iso.slice(0, 4) : '');
      const filas = [];
      const add = (tipo, item, cuenta, x) => {
        const pl = M.planPorCuenta[cuenta] || {};
        const tp = cuenta === 'SIN CLASIFICAR' ? '' : tipo || pl.tipo || '';
        const tg = /^(Fijo|Variable)$/.test(tp) ? tp : 'Otros';
        filas.push(Object.assign({ tg, item: cuenta === 'SIN CLASIFICAR' ? 'Gastos en proceso de clasificación' : item || pl.item || cuenta, cuenta: cuenta === 'SIN CLASIFICAR' ? '' : cuenta }, x));
      };
      docsRango.forEach((f) => {
        const ps = Core.partesFactura(M, f);
        f.imputaciones.filter((x) => x.mes >= desde && x.mes <= hasta).forEach((imp) => {
          const k = f.netoDoc ? imp.monto / f.netoDoc : 0;
          ps.forEach((p) => { const v = p.monto * k; if (Math.abs(v) < 0.5) return; add(p.tipo, p.item, p.cuenta, { mes: imp.mes, prov: f.razon, doc: docTxt(f), fecha: fd(f.fDoc), oc: f.assocs.map((a) => a.oc).join(', ') || '–', desc: descDoc(f), v, est: f.estadoPago }); });
        });
      });
      (M.manuales || []).filter((g) => g.mes >= desde && g.mes <= hasta && Math.abs(g.neto) > 0.5).forEach((g) => add(g.tipo, g.item, g.cuenta, { mes: g.mes, prov: 'Ingreso manual', doc: g.respaldo || 'Sin documento tributario', fecha: '', oc: '–', desc: g.desc || '', v: g.neto, est: Math.abs(g.neto - (g.pagado || 0)) < 1 ? 'Pagada' : g.pagado ? 'Parcialmente pagada' : 'Pendiente' }));
      const ordTipo = { Fijo: 0, Variable: 1, Otros: 2 };
      const ordenP = (x) => { const p = M.plan.find((q) => q.item === x.item && q.cuenta === x.cuenta) || M.planPorCuenta[x.cuenta]; return p ? p.orden : 99999; };
      filas.sort((a, b) => ordTipo[a.tg] - ordTipo[b.tg] || ordenP(a) - ordenP(b) || (a.item < b.item ? -1 : a.item > b.item ? 1 : 0) || (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : 0) || (a.prov < b.prov ? -1 : 1));
      const total = filas.reduce((t, x) => t + x.v, 0);
      // cómo usar + total según filtro
      nota(ws, 'Use las flechas de los encabezados para filtrar, por ejemplo por Mes, Tipo de costo o Ítem presupuestario. El "Total según filtro" se recalcula con lo que esté visible.', NCOL);
      ws.__r++;
      const rTot = ws.__r;
      encabezado(ws, ['Tipo de costo', 'Ítem presupuestario', 'Cuenta', 'Mes', 'Proveedor', 'Documento', 'Fecha', 'Nº OC', 'Descripción', 'Neto', 'Estado de pago'], 10);
      const rHdr = rTot;
      ws.getCell(rHdr, 11).alignment = { horizontal: 'left', vertical: 'middle', indent: 1, wrapText: true };
      const ini = ws.__r;
      let banda = false, prevItem = null;
      filas.forEach((x) => {
        if (x.item + '|' + x.cuenta !== prevItem) { banda = !banda; prevItem = x.item + '|' + x.cuenta; }
        const r = fila(ws, [x.tg === 'Otros' ? 'Otros' : x.tg, x.item, x.cuenta, mesLabel(x.mes), x.prov, x.doc, x.fecha, x.oc, x.desc, r0(x.v), x.est], { numDesde: 10 });
        r.getCell(11).alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
        if (banda) for (let c = 1; c <= NCOL; c++) r.getCell(c).fill = fill('FFF7F9FC');
      });
      const fin = ws.__r - 1;
      if (!filas.length) vacio(ws, 'No hay documentos registrados en el período seleccionado.', NCOL);
      else {
        const rt = fila(ws, ['', 'TOTAL SEGÚN FILTRO', '', '', '', '', '', '', filas.length + ' registros en total', { formula: `SUBTOTAL(9,J${ini}:J${fin})`, result: r0(total) }, ''], { numDesde: 10, estilo: 'gran' });
        rt.getCell(10).numFmt = NUM;
        ws.__r++;
        fila(ws, ['', 'Total general del período (sin filtro)', '', '', '', '', '', '', 'Igual al TOTAL GENERAL del Flujo presupuestario', r0(total), ''], { numDesde: 10, estilo: 'total' });
        ws.autoFilter = { from: { row: rHdr, column: 1 }, to: { row: fin, column: NCOL } };
      }
      ws.__r++;
      nota(ws, 'Anexo de respaldo del Flujo presupuestario: cada documento con el ítem del presupuesto al que corresponde. Neto sin IVA (boletas por su monto líquido; notas de crédito en negativo), en el mes que corresponde al gasto. Un documento repartido entre meses aparece una vez por mes.', NCOL);
      ws.pageSetup.printTitlesRow = rHdr + ':' + rHdr;
    }

    return wb;
  }

  const api = { construirInforme, construirInformeGerencia, fmtRut };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Informe = api;
})(typeof self !== 'undefined' ? self : this);
