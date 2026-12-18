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
    const wf = wb.addWorksheet('FLUJO ORDENES DE COMPRA ', { views: [{ state: 'frozen', xSplit: 4, ySplit: 18 }] });
    // OC 2026 se escribe después, pero las fórmulas la referencian por nombre.
    const NMAX = Math.max(5000, ocs.reduce((t, o) => t + o.lineas.length + 4, 10) + 500);
    const E = 5; // primera columna de meses
    const lastMesCol = E + MES_COLS.length - 1;
    const cntCol = lastMesCol + 2;
    wf.getCell('A1').value = 'RESUMEN FLUJO ÓRDENES DE COMPRA (montos netos)';
    wf.getCell('A1').font = { bold: true, size: 14, color: { argb: AZUL } };
    // datos de apoyo para resultados en caché
    const sumCuentaMes = {}, sumMes = {};
    ocs.forEach((o) => { if (o.nula) return; o.lineas.forEach((l) => { const k = (l.cuenta || 'Código no está en tabla') + '|' + o.mes; sumCuentaMes[k] = (sumCuentaMes[k] || 0) + l.neto; sumMes[o.mes] = (sumMes[o.mes] || 0) + l.neto; }); });

    const fijos = M.plan.filter((p) => p.tipo === 'Fijo').sort((a, b) => a.orden - b.orden);
    const variables = M.plan.filter((p) => p.tipo !== 'Fijo').sort((a, b) => a.orden - b.orden);
    const cuentasPlan = new Set(M.plan.map((p) => p.cuenta));
    const cuentasFuera = [...new Set(ocs.filter((o) => !o.nula).flatMap((o) => o.lineas.map((l) => l.cuenta)).filter((c) => c && !cuentasPlan.has(c)))].sort();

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
      const dup = vistos.has(p.cuenta);
      vistos.add(p.cuenta);
      MES_COLS.forEach((ym, i) => {
        const col = colLetter(E + i);
        row.getCell(E + i).value = { formula: `IF(COUNTIF($C$${ROW_HDR}:$C${r - 1},$C${r})>0,0,SUMIFS(${qs}!$H$1:$H$${NMAX},${qs}!$R$1:$R$${NMAX},$C${r},${qs}!$T$1:$T$${NMAX},${col}$17))`, result: dup ? 0 : r0(sumCuentaMes[p.cuenta + '|' + ym] || 0) };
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
    cuentasFuera.forEach((c) => lineaFlujo({ tipo: 'Sin tipo', item: '(Cuenta sin ítem presupuestario – asignar en la página)', cuenta: c, descCuenta: M.descCuenta[c] || '' }));
    const filaVarFin = r - 1;
    const filaTotVar = r;
    totRow(wf.getRow(filaTotVar), 'Total Costos Variables', filaVarIni, filaVarFin);
    const filaTotGen = r + 1;
    const rg = wf.getRow(filaTotGen);
    rg.getCell(1).value = 'TOTAL GENERAL';
    for (let c = 1; c <= lastMesCol; c++) { rg.getCell(c).fill = fill(AZUL2); rg.getCell(c).font = { bold: true, color: { argb: 'FFFFFFFF' } }; }
    MES_COLS.forEach((ym, i) => { const col = colLetter(E + i); rg.getCell(E + i).value = { formula: `${col}${filaTotFijo}+${col}${filaTotVar}` }; rg.getCell(E + i).numFmt = FMT_TOT; });
    const filaNoc = filaTotGen + 2;
    wf.getCell(filaNoc, 1).value = 'Nº OC emitidas';
    wf.getCell(filaNoc, 2).value = 'OC no nulas emitidas en el mes';
    MES_COLS.forEach((ym, i) => (wf.getCell(filaNoc, E + i).value = ocs.filter((o) => o.mes === ym && !o.nula).length));
    const filaCtl = filaNoc + 1;
    wf.getCell(filaCtl, 1).value = 'Control (OC − Flujo)';
    wf.getCell(filaCtl, 2).value = 'Debe ser 0: total neto OC del mes menos TOTAL GENERAL. Distinto de 0 = productos sin cuenta en "Cuentas Productos".';
    MES_COLS.forEach((ym, i) => { const col = colLetter(E + i); wf.getCell(filaCtl, E + i).value = { formula: `SUMIFS(${qs}!$H$1:$H$${NMAX},${qs}!$T$1:$T$${NMAX},${col}$17)-${col}${filaTotGen}` }; wf.getCell(filaCtl, E + i).numFmt = FMT_NUM; });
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
    wf.getCell('A8').value = 'Estado de pago de las OC – monto neto (por mes de emisión de la OC)';
    hdrMes(wf.getRow(8));
    MES_COLS.forEach((ym, i) => (wf.getCell(8, cntCol + i).value = 'Nº OC ' + Core.mesNombre(ym) + (ym.slice(0, 4) !== String(anio) ? ' ' + ym.slice(0, 4) : '')));
    header(wf.getRow(8), 1, lastMesCol); header(wf.getRow(8), cntCol, cntCol + MES_COLS.length - 1);
    const estados = ['Pagada contra factura', 'Parcialmente pagada contra factura', 'Pendiente de pago contra factura', 'No pagada (sin factura)', 'Anulada', 'Total OC'];
    // montos facturados por estado de pago de la factura, según mes de emisión de la OC
    const porEstado = {};
    ocs.forEach((o) => {
      if (o.nula) return;
      o.facts.forEach((a) => {
        const f = M.facts[a.fact];
        const st = f.estadoPago === 'Pagada' || f.estadoPago === 'Cancelada con NC' ? estados[0] : f.estadoPago === 'Parcialmente pagada' ? estados[1] : estados[2];
        const k = st + '|' + o.mes;
        porEstado[k] = (porEstado[k] || 0) + a.monto;
      });
    });
    estados.forEach((st, j) => {
      const rr = 9 + j;
      wf.getCell(rr, 1).value = st;
      MES_COLS.forEach((ym, i) => {
        const col = colLetter(E + i), cell = wf.getCell(rr, E + i);
        if (j < 3) cell.value = { formula: `SUMIFS(${qs}!$AC$1:$AC$${NMAX},${qs}!$X$1:$X$${NMAX},$A${rr},${qs}!$W$1:$W$${NMAX},${col}$17)`, result: r0(ocs.filter((o) => !o.nula && o.mes === ym && o.estadoPago === st).reduce((t, o) => t + o.asignado, 0)) };
        else if (j === 3) cell.value = { formula: `SUMIFS(${qs}!$Y$1:$Y$${NMAX},${qs}!$W$1:$W$${NMAX},${col}$17,${qs}!$X$1:$X$${NMAX},"<>Anulada")-SUM(${col}9:${col}11)` };
        else if (j === 4) cell.value = { formula: `SUMIFS(${qs}!$Y$1:$Y$${NMAX},${qs}!$X$1:$X$${NMAX},$A${rr},${qs}!$W$1:$W$${NMAX},${col}$17)` };
        else cell.value = { formula: `SUM(${col}9:${col}12)` };
        cell.numFmt = FMT_PESO;
        const cc = wf.getCell(rr, cntCol + i);
        cc.value = j < 5 ? { formula: `COUNTIFS(${qs}!$X$1:$X$${NMAX},$A${rr},${qs}!$W$1:$W$${NMAX},${col}$17)` } : { formula: `SUM(${colLetter(cntCol + i)}9:${colLetter(cntCol + i)}12)` };
      });
    });
    wf.getRow(14).font = { bold: true };
    wf.getCell('A15').value = 'Cada OC en su mes de emisión. Cada OC se clasifica una sola vez según el estado de pago de sus facturas (todas pagadas = Pagada; alguna pagada = Parcialmente pagada; ninguna = Pendiente). Monto de esas filas = neto facturado de las OC de ese estado. No pagada = neto OC − facturado (incluye el saldo de OC con facturación parcial). Así los montos suman el Total OC y los Nº OC suman el total de OC no anuladas. Facturas de bancos no se consideran en el flujo.';
    wf.getCell('A15').font = { italic: true, color: { argb: GRIS } };
    wf.getCell('A16').value = 'Año'; wf.getCell('A16').font = { bold: true };
    wf.getCell('B16').value = anio;
    wf.getCell('C16').value = 'Monto neto = Sub Total de cada producto de la OC (menos descuentos), según mes de emisión. OC nulas excluidas.';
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
      const wp2 = wb.addWorksheet('FLUJO PRESUPUESTARIO', { views: [{ state: 'frozen', xSplit: 4, ySplit: 4 }] });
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
    const LINEA_EXTRA = { 18: 'Cuenta contable', 19: 'Descripción cuenta', 20: 'Mes (no nulas)', 21: 'Nº OC', 22: 'Proveedor', 34: 'Ítem presupuestario', 35: 'Tipo de costo' };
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
      o.lineas.forEach((l) => {
        const lr = wo.getRow(ro);
        [l.l, l.cod, l.desc, l.um, l.cant, l.pu, l.neto, 0, 0, 0, 0, 0, 0, dmy(l.fEnt), l.neto].forEach((v, i) => (lr.getCell(i + 2).value = v));
        // Sub Total original se conserva cuando no hay descuentos; con descuentos, H = neto (Sub Total − descuentos) y N = descuento
        if (l.dsc) { lr.getCell(8).value = l.neto; lr.getCell(14).value = l.dsc; }
        lr.getCell(18).value = l.cuenta || 'Código no está en tabla';
        lr.getCell(19).value = l.descCuenta || '';
        lr.getCell(20).value = o.nula ? '' : dateOf(o.mes); lr.getCell(20).numFmt = 'mmm/yyyy';
        lr.getCell(21).value = o.num; lr.getCell(22).value = o.proveedor;
        lr.getCell(34).value = l.item || ''; lr.getCell(35).value = l.tipo || '';
        [7, 8, 16].forEach((c) => (lr.getCell(c).numFmt = FMT_NUM));
        ro++;
      });
      ro++;
    });
    [9.4, 10.3, 14.4, 40, 13, 50, 15, 6, 12, 8, 6, 6, 6, 10, 13, 17, 21, 18, 30, 12, 10, 36, 12, 30, 14, 22, 10, 10, 16, 16, 24, 30, 22, 40, 12].forEach((w, i) => (wo.getColumn(i + 1).width = w));

    // ─────────── Detalle OC por Mes ───────────
    const wd = wb.addWorksheet('Detalle OC por Mes');
    wd.getCell('A1').value = 'Detalle de OC por mes de emisión – monto neto por producto y cuenta contable';
    wd.getCell('A1').font = { bold: true, size: 14 };
    wd.getCell('A2').value = 'Monto neto = Sub Total de la línea. OC nulas excluidas. Generado desde la página de control presupuestario.';
    const hd = wd.getRow(4);
    ['Mes emisión', 'Nº OC', 'Proveedor', 'Producto', 'Descripción producto', 'Monto neto (Sub Total)', 'Cuenta contable', 'Descripción cuenta', 'Ítem presupuestario', 'Tipo de costo'].forEach((t, i) => (hd.getCell(i + 1).value = t));
    ['Mes emisión', 'Nº OC emitidas', 'Nº productos (líneas)', 'Monto neto total'].forEach((t, i) => (hd.getCell(12 + i).value = t));
    header(hd, 1, 10); header(hd, 12, 15);
    let rd = 5;
    ocs.filter((o) => !o.nula).sort((a, b) => (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : Number(a.num) - Number(b.num))).forEach((o) => o.lineas.forEach((l) => {
      const row = wd.getRow(rd++);
      [dateOf(o.mes), o.num, o.proveedor, l.cod, l.desc, l.neto, l.cuenta || 'Código no está en tabla', l.descCuenta, l.item, l.tipo].forEach((v, i) => (row.getCell(i + 1).value = v));
      row.getCell(1).numFmt = 'mmmm yyyy'; row.getCell(6).numFmt = FMT_NUM;
    }));
    MES_COLS.forEach((ym, i) => {
      const row = wd.getRow(5 + i);
      row.getCell(12).value = dateOf(ym); row.getCell(12).numFmt = 'mmmm yyyy';
      row.getCell(13).value = ocs.filter((o) => o.mes === ym && !o.nula).length;
      row.getCell(14).value = { formula: `COUNTIFS(${qs}!$T$1:$T$${NMAX},L${5 + i})` };
      row.getCell(15).value = { formula: `SUMIFS(${qs}!$H$1:$H$${NMAX},${qs}!$T$1:$T$${NMAX},L${5 + i})`, result: r0(sumMes[ym] || 0) };
      row.getCell(15).numFmt = FMT_NUM;
    });
    [14, 8, 40, 14, 50, 16, 13, 34, 34, 11, 2, 16, 14, 14, 18].forEach((w, i) => (wd.getColumn(i + 1).width = w));
    wd.views = [{ state: 'frozen', ySplit: 4 }];

    // ─────────── Libros de compras ───────────
    const LC_HDR = ['Nro', 'Tipo Doc', 'Tipo Compra', 'RUT Proveedor', 'Razon Social', 'Folio', 'Fecha Docto', 'Fecha Recepcion', 'Fecha Acuse', 'Monto Exento', 'Monto Neto', 'Monto IVA Recuperable', 'Monto Iva No Recuperable', 'Codigo IVA No Rec.', 'Monto Total',
      'Nº OC asignada', 'OC candidatas (exactas)', 'Estado Pago (manual / provisorio)', 'Nº OC manual', 'Estado en hoja PAGOS', 'Monto pagado', 'Saldo por pagar', 'Estado pago final', 'Tipo de cruce OC', 'Mes emisión OC',
      'Mes imputación presupuestaria', 'Cuenta contable', 'Ítem presupuestario', 'Tipo de costo', 'Neto asignado a OC', 'Neto sin OC', 'En flujo presupuestario', 'Fecha de pago', 'Tipo proveedor', 'Descripción', 'Observaciones'];
    libros.forEach((ym) => {
      const ws = wb.addWorksheet(nombreLC(ym), { views: [{ state: 'frozen', ySplit: 1, xSplit: 6 }] });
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
    const we = wb.addWorksheet('Equivalencias', { views: [{ state: 'frozen', ySplit: 1 }] });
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

    // ─────────── Cuentas Productos ───────────
    const wc = wb.addWorksheet('Cuentas Productos', { views: [{ state: 'frozen', ySplit: 1 }] });
    ['Código producto', 'Descripción', 'Familia', 'Cuenta contable sugerida', 'Descripción cuenta', 'Ítem presupuestario', 'Tipo de costo', 'Origen clasificación', 'Estado'].forEach((t, i) => (wc.getCell(1, i + 1).value = t));
    header(wc.getRow(1), 1, 9);
    wc.getCell('K1').value = 'Clasificación por línea de producto. Ítem y tipo de costo vienen del plan presupuestario (por cuenta) salvo que se hayan fijado por producto en la página.';
    const prods = Object.values(M.productos).sort((a, b) => (a.cod < b.cod ? -1 : 1));
    prods.forEach((p, i) => {
      const row = wc.getRow(i + 2);
      [p.cod, p.desc, p.familia, p.cuenta || null, p.descCuentaFinal || null, p.itemFinal || null, p.tipoFinal || null, p.editado ? 'Confirmado en la página' : p.origen, p.clasificado ? 'Clasificado' : 'Sin clasificar'].forEach((v, j) => (row.getCell(j + 1).value = v));
      row.getCell(1).font = { color: { argb: 'FF0000FF' } };
      row.getCell(5).fill = fill('FFFFF2CC');
    });
    [16, 50, 24, 14, 36, 40, 10, 26, 14].forEach((w, i) => (wc.getColumn(i + 1).width = w));

    // ─────────── Plan Cuentas Sugerido ───────────
    const wp = wb.addWorksheet('Plan Cuentas Sugerido', { views: [{ state: 'frozen', ySplit: 1 }] });
    ['Descripción cuenta', 'Cuenta contable', 'Nº productos asignados'].forEach((t, i) => (wp.getCell(1, i + 1).value = t));
    header(wp.getRow(1), 1, 3);
    wp.getCell('E1').value = 'Código de cuenta por descripción. Nº productos = productos de "Cuentas Productos" con esa descripción.';
    const NP = prods.length + 2;
    const plan = M.planCuentas.length ? M.planCuentas : [];
    plan.forEach((p, i) => {
      wp.getCell(i + 2, 1).value = p.descCuenta; wp.getCell(i + 2, 2).value = p.cuenta || null; wp.getCell(i + 2, 2).fill = fill('FFFFF2CC');
      wp.getCell(i + 2, 3).value = { formula: `COUNTIF('Cuentas Productos'!$E$2:$E$${NP},A${i + 2})`, result: prods.filter((x) => x.descCuentaFinal === p.descCuenta).length };
      wp.getCell(i + 2, 1).font = { color: { argb: 'FF0000FF' } };
    });
    [50, 16, 22].forEach((w, i) => (wp.getColumn(i + 1).width = w));

    // ─────────── PAGOS ───────────
    const wpg = wb.addWorksheet('PAGOS ', { views: [{ state: 'frozen', ySplit: 1 }] });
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
    const wb2 = wb.addWorksheet('BOLETAS HONORARIOS', { views: [{ state: 'frozen', ySplit: 1 }] });
    ['RUT Proveedor', 'Razon Social', 'Folio', 'Fecha', 'Descripción', 'Monto bruto', 'Retención', 'Líquido', 'Mes imputación', 'Monto imputado', 'Tipo de costo', 'Ítem', 'Cuenta', 'Nº OC', 'Estado pago', 'En flujo', 'Observaciones'].forEach((t, i) => (wb2.getCell(1, i + 1).value = t));
    header(wb2.getRow(1), 1, 17);
    let rb = 2;
    bhs.forEach((f) => {
      const cl = Core.partesFactura(M, f);
      f.imputaciones.forEach((imp) => {
        const row = wb2.getRow(rb++);
        [f.rut, f.razon, isNaN(Number(f.folio)) ? f.folio : Number(f.folio), dateISO(f.fDoc), f.descripcion || null, f.total, f.retencion || null, f.liquido || null, dateOf(imp.mes), r0(imp.monto),
          [...new Set(cl.map((p) => p.tipo).filter(Boolean))].join(' / '), [...new Set(cl.map((p) => p.item).filter(Boolean))].join(' / '), [...new Set(cl.map((p) => p.cuenta))].join(' / '),
          f.assocs.map((a) => a.oc).join(' / ') || null, f.estadoPago, f.enFlujo ? 'Sí' : 'No – ' + f.exclMotivo, f.problemas.join(' | ') || null].forEach((v, j) => (row.getCell(j + 1).value = v));
        row.getCell(4).numFmt = 'dd-mm-yyyy'; row.getCell(9).numFmt = 'mmm-yyyy';
        [6, 7, 8, 10].forEach((c) => (row.getCell(c).numFmt = FMT_NUM));
      });
    });
    if (rb > 2) { const tr = wb2.getRow(rb); tr.getCell(1).value = 'Total'; tr.getCell(10).value = { formula: `SUM(J2:J${rb - 1})` }; tr.getCell(10).numFmt = FMT_TOT; tr.font = { bold: true }; }
    [13, 36, 8, 11, 50, 13, 12, 12, 11, 13, 9, 40, 13, 9, 18, 10, 40].forEach((w, i) => (wb2.getColumn(i + 1).width = w));

    // ─────────── GASTOS MANUALES ───────────
    const wm = wb.addWorksheet('GASTOS MANUALES', { views: [{ state: 'frozen', ySplit: 1 }] });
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
    const wk = wb.addWorksheet('CONTROL PRESUPUESTARIO', { views: [{ state: 'frozen', ySplit: 4 }] });
    wk.getCell('A1').value = 'Control presupuestario: comprometido (OC), facturado (SII) y pagado';
    wk.getCell('A1').font = { bold: true, size: 14, color: { argb: AZUL } };
    wk.getCell('A2').value = 'Comprometido y saldo OC por mes de emisión de la OC. Facturado y pagado por mes de imputación presupuestaria de cada factura. Ejecutado = facturado + saldo de OC por facturar (la OC y su factura no se suman dos veces). Montos netos; IVA y total aparte. Facturas de bancos excluidas del flujo.';
    wk.getCell('A2').alignment = { wrapText: true }; wk.mergeCells('A2:P2'); wk.getRow(2).height = 32;
    const KH = ['Mes', 'Tipo de costo', 'Ítem presupuestario', 'Cuenta', 'Descripción cuenta', 'Comprometido OC (neto)', 'Saldo OC por facturar', 'Facturado (neto)', 'Facturado con OC', 'Facturado sin OC', 'Boletas de honorarios (incl. en facturado)', 'Gasto manual', 'Ejecutado (facturado + saldo OC + manual)', 'IVA facturado', 'Total facturado', 'Pagado (equiv. neto)', 'Por pagar (equiv. neto)', 'Nº OC', 'Nº documentos'];
    KH.forEach((t, i) => (wk.getCell(4, i + 1).value = t));
    header(wk.getRow(4), 1, KH.length);
    const cp = Core.controlPresupuestario(M, { desde, hasta, conOC: true });
    let rk = 5;
    const NUMS = ['comprometido', 'saldoOC', 'facturado', 'factConOC', 'factSinOC', 'bh', 'manual', 'ejecutado', 'iva', 'totalDoc', 'pagadoNeto', 'porPagarNeto'];
    [...new Set(cp.rows.map((x) => x.mes))].forEach((ym) => {
      const ini = rk;
      cp.rows.filter((x) => x.mes === ym).forEach((x) => {
        const row = wk.getRow(rk++);
        [dateOf(ym), x.tipo, x.item, x.cuenta, x.descCuenta].concat(NUMS.map((k) => r0(x[k]))).concat([x.ocs.length, x.facts.length]).forEach((v, j) => (row.getCell(j + 1).value = v));
        row.getCell(1).numFmt = 'mmm-yyyy';
        for (let c = 6; c <= 17; c++) row.getCell(c).numFmt = FMT_NUM;
        if (x.cuenta === 'SIN CLASIFICAR') row.getCell(4).fill = fill('FFFCE4D6');
      });
      const tr = wk.getRow(rk);
      tr.getCell(1).value = 'Total ' + mesLabel(ym);
      for (let c = 6; c <= 17; c++) { tr.getCell(c).value = { formula: `SUM(${colLetter(c)}${ini}:${colLetter(c)}${rk - 1})` }; tr.getCell(c).numFmt = FMT_TOT; }
      for (let c = 1; c <= KH.length; c++) { tr.getCell(c).fill = fill(CELESTE); tr.getCell(c).font = { bold: true }; }
      rk += 2;
    });
    const res = cp.resumen;
    const resumen = [['OC anuladas (excluidas de compromisos)', res.anuladas.n, r0(res.anuladas.neto)], ['OC pendientes de facturación', res.ocsPendFact, r0(res.montoPendFact)], ['Documentos excluidos del flujo (bancos u otros)', res.excluidas.n, r0(res.excluidas.neto)], ['Gasto facturado sin clasificación', '', r0(res.sinClasificar)], ['Gastos ingresados manualmente', (M.manuales || []).length, r0(res.manual)]];
    wk.getCell(rk, 1).value = 'Resumen'; wk.getCell(rk, 1).font = { bold: true };
    resumen.forEach((x, i) => { wk.getCell(rk + 1 + i, 1).value = x[0]; wk.getCell(rk + 1 + i, 4).value = x[1]; wk.getCell(rk + 1 + i, 6).value = x[2]; wk.getCell(rk + 1 + i, 6).numFmt = FMT_NUM; });
    [12, 10, 40, 14, 34, 16, 16, 16, 16, 16, 16, 16, 18, 14, 16, 16, 16, 8, 10].forEach((w, i) => (wk.getColumn(i + 1).width = w));

    // ─────────── Historial ───────────
    if (opts.log && opts.log.length) {
      const wl = wb.addWorksheet('Historial de cambios', { views: [{ state: 'frozen', ySplit: 1 }] });
      ['Fecha', 'Usuario', 'Módulo', 'Acción', 'Documento / clave', 'Antes', 'Después'].forEach((t, i) => (wl.getCell(1, i + 1).value = t));
      header(wl.getRow(1), 1, 7);
      opts.log.forEach((e, i) => { [e.t, e.u || '', e.mod || '', e.acc || '', e.clave || '', e.antes || '', e.despues || ''].forEach((v, j) => (wl.getCell(i + 2, j + 1).value = typeof v === 'string' ? v : JSON.stringify(v))); });
      [20, 20, 18, 30, 30, 40, 40].forEach((w, i) => (wl.getColumn(i + 1).width = w));
    }
    return wb;
  }

  const api = { construirInforme, fmtRut };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Informe = api;
})(typeof self !== 'undefined' ? self : this);
