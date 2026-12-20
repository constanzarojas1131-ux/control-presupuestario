/* Control presupuestario – motor de datos (sin interfaz).
 * Funciona en el navegador (window.Core) y en Node (module.exports).
 * Lee los Excel con SheetJS (XLSX), arma el modelo consolidado, concilia OC–factura,
 * calcula estados y el control presupuestario. No modifica nunca los datos importados:
 * todas las correcciones del usuario viven aparte, en "edits".
 */
(function (root) {
  'use strict';

  // ───────────────────────── utilidades ─────────────────────────
  const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
  const TIPOS_DOC = { BHE: 'Boleta de honorarios', 29: 'Factura de inicio', 30: 'Factura', 32: 'Factura exenta (papel)', 33: 'Factura electrónica', 34: 'Factura exenta electrónica', 45: 'Factura de compra', 46: 'Factura de compra electrónica', 55: 'Nota de débito', 56: 'Nota de débito electrónica', 60: 'Nota de crédito', 61: 'Nota de crédito electrónica', 914: 'Declaración de ingreso (DIN)' };
  const TIPOS_FACTURA = [29, 30, 32, 33, 34, 45, 46, 914];
  const TIPOS_NC = [60, 61];
  const TIPOS_ND = [55, 56];

  /** Repara texto UTF-8 leído como Windows-1252 (p. ej. "AGRÃ\u008dCOLA" → "AGRÍCOLA"), típico del CSV del SII abierto en Excel. */
  const CP1252 = { 0x20ac: 0x80, 0x201a: 0x82, 0x192: 0x83, 0x201e: 0x84, 0x2026: 0x85, 0x2020: 0x86, 0x2021: 0x87, 0x2c6: 0x88, 0x2030: 0x89, 0x160: 0x8a, 0x2039: 0x8b, 0x152: 0x8c, 0x17d: 0x8e, 0x2018: 0x91, 0x2019: 0x92, 0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x2dc: 0x98, 0x2122: 0x99, 0x161: 0x9a, 0x203a: 0x9b, 0x153: 0x9c, 0x17e: 0x9e, 0x178: 0x9f };
  const DEC = typeof TextDecoder !== 'undefined' ? new TextDecoder('utf-8', { fatal: true }) : null;
  function fixTexto(t) {
    if (!DEC || typeof t !== 'string' || !/[ÃÂ][\u0080-\u00ff\u0152-\u2122]/.test(t)) return t;
    const bytes = [];
    for (const ch of t) { const c = ch.codePointAt(0); if (c < 256) bytes.push(c); else if (CP1252[c]) bytes.push(CP1252[c]); else return t; }
    try { return DEC.decode(new Uint8Array(bytes)); } catch (e) { return t; }
  }
  const s = (v) => fixTexto((v === null || v === undefined ? '' : String(v)).trim());
  const num = (v) => {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    let t = String(v).trim().replace(/\$/g, '').replace(/\s/g, '');
    if (/^-?[\d.]+,\d+$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
    else if (/^-?\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, '');
    const n = Number(t);
    return isFinite(n) ? n : 0;
  };
  const round = (n) => Math.round(n);
  const normName = (v) => s(v).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[.,;:()"'´`\-_/&°º]/g, ' ').replace(/\bS\s*P\s*A\b/g, 'SPA').replace(/\s+/g, ' ').trim();

  function rutDV(body) {
    let sum = 0, mul = 2;
    for (let i = body.length - 1; i >= 0; i--) { sum += Number(body[i]) * mul; mul = mul === 7 ? 2 : mul + 1; }
    const r = 11 - (sum % 11);
    return r === 11 ? '0' : r === 10 ? 'K' : String(r);
  }
  /** Normaliza un RUT a "12345678-9". Devuelve '' si no parece RUT. */
  function normRut(v) {
    let t = s(v).toUpperCase().replace(/[^0-9K]/g, '');
    if (t.length < 2) return '';
    return t.slice(0, -1).replace(/^0+/, '') + '-' + t.slice(-1);
  }
  function rutValido(r) {
    const m = /^(\d{1,9})-([0-9K])$/.exec(r || '');
    return !!m && rutDV(m[1]) === m[2];
  }
  const pad = (n) => String(n).padStart(2, '0');
  /** Fecha → 'AAAA-MM-DD' (acepta Date, número Excel, 'dd/mm/aaaa', 'aaaa-mm-dd'). */
  function toISO(v) {
    if (v === null || v === undefined || v === '') return '';
    if (v instanceof Date && !isNaN(v)) {
      const d = new Date(v.getTime() + 30000);
      return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
    }
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      const d = new Date(Math.round((v - 25569) * 86400000));
      return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
    }
    const t = s(v);
    let m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/.exec(t);
    if (m) return m[3] + '-' + pad(m[2]) + '-' + pad(m[1]);
    m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
    if (m) return m[1] + '-' + pad(m[2]) + '-' + pad(m[3]);
    return '';
  }
  const monthOf = (iso) => (iso ? iso.slice(0, 7) : '');
  const mesNombre = (ym) => (ym ? MESES[Number(ym.slice(5, 7)) - 1] : '');
  const mesLabel = (ym) => (ym ? mesNombre(ym).charAt(0) + mesNombre(ym).slice(1).toLowerCase() + ' ' + ym.slice(0, 4) : '');
  const mesFromName = (name) => {
    const n = normName(name);
    const i = MESES.findIndex((m) => n.includes(m));
    return i < 0 ? 0 : i + 1;
  };
  function tipoFromText(t) {
    const x = normName(t);
    if (!x) return 0;
    if (/^\d+$/.test(x)) return Number(x);
    if (x.includes('CREDITO')) return 61;
    if (x.includes('DEBITO')) return 56;
    if (x.includes('EXENTA')) return 34;
    if (x.includes('COMPRA')) return 46;
    if (x.includes('FACTURA')) return 33;
    return 0;
  }
  const signo = (tipo) => (TIPOS_NC.includes(Number(tipo)) ? -1 : 1);
  const factKey = (rut, tipo, folio) => normRut(rut) + '|' + (isNaN(Number(tipo)) ? String(tipo) : Number(tipo)) + '|' + s(folio).replace(/^0+/, '');
  /** Similitud de nombres (0..1) por palabras compartidas. */
  function similitud(a, b) {
    const stop = new Set(['SPA', 'LTDA', 'LIMITADA', 'SA', 'S', 'A', 'Y', 'DE', 'LA', 'EL', 'LOS', 'LAS', 'CIA', 'COMPANIA', 'SOCIEDAD', 'EIRL', 'CHILE', 'COMERCIAL']);
    const ta = new Set(normName(a).split(' ').filter((w) => w.length > 1 && !stop.has(w)));
    const tb = new Set(normName(b).split(' ').filter((w) => w.length > 1 && !stop.has(w)));
    if (!ta.size || !tb.size) return normName(a) === normName(b) ? 1 : 0;
    let inter = 0;
    ta.forEach((w) => { if (tb.has(w)) inter++; });
    return inter / Math.max(ta.size, tb.size);
  }

  // ───────────────────────── lectura de hojas ─────────────────────────
  /** Hoja → matriz completa desde A1 (valores; fórmulas = último valor calculado). */
  function grid(XLSX, ws) {
    if (!ws || !ws['!ref']) return [];
    const rg = XLSX.utils.decode_range(ws['!ref']);
    const out = [];
    for (let r = 0; r <= rg.e.r; r++) {
      const row = new Array(rg.e.c + 1).fill(null);
      let any = false;
      for (let c = 0; c <= rg.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        if (cell && cell.v !== undefined && cell.v !== null && cell.v !== '') { row[c] = cell.v; any = true; }
      }
      out.push(any ? row : []);
    }
    return out;
  }
  const findHeader = (rows, must, maxRow = 30) => {
    for (let i = 0; i < Math.min(rows.length, maxRow); i++) {
      const names = (rows[i] || []).map(normName);
      if (must.every((m) => names.includes(normName(m)))) return i;
    }
    return -1;
  };
  const colIndex = (hdr) => {
    const m = {};
    (hdr || []).forEach((h, i) => { const k = normName(h); if (k && !(k in m)) m[k] = i; });
    return (name) => { const k = normName(name); return k in m ? m[k] : -1; };
  };

  /** Informe de OC de Softland (cabecera + líneas). */
  function parseOC(rows, warnings, hoja) {
    const ocs = [];
    let cur = null, inLines = false;
    const title = rows.slice(0, 6).map((r) => s(r && r[0])).join(' ');
    const rango = /Desde\s+(\d{2}\/\d{2}\/\d{4})\s+Hasta\s+(\d{2}\/\d{2}\/\d{4})/i.exec(title);
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i] || [];
      const a = s(r[0]);
      if (normName(a) === normName('Nº Orden') || normName(a) === 'N ORDEN' || normName(a) === 'NO ORDEN') {
        const d = rows[i + 1] || [];
        cur = {
          num: s(d[0]).replace(/\.0$/, ''), estado: s(d[1]), etapa: s(d[2]), fEmision: toISO(d[3]), fEntrega: toISO(d[4]),
          proveedor: s(d[5]), area: s(d[6]), moneda: s(d[7]) || '$', total: num(d[8]), lineas: [], fila: i + 2,
        };
        if (!cur.num) { warnings.push(`${hoja}: cabecera de OC sin número en fila ${i + 2}`); cur = null; continue; }
        ocs.push(cur); inLines = false; i++; continue;
      }
      if (normName(r[1]) === 'LINEA' && normName(r[2]) === 'PRODUCTO') { inLines = !!cur; continue; }
      if (inLines && cur && r[1] !== null && r[1] !== undefined && r[2] !== null && r[2] !== undefined && /^\d+$/.test(s(r[1]))) {
        const sub = num(r[7]), totDesc = num(r[13]);
        cur.lineas.push({
          l: Number(r[1]), cod: s(r[2]), desc: s(r[3]), um: s(r[4]), cant: num(r[5]), pu: num(r[6]), sub,
          dsc: totDesc, neto: r[15] !== null && r[15] !== undefined ? num(r[15]) : sub - totDesc, fEnt: toISO(r[14]),
        });
      } else if (!r.length) inLines = inLines && false;
    }
    // validaciones
    const seen = {};
    ocs.forEach((o) => {
      if (seen[o.num]) warnings.push(`${hoja}: la OC ${o.num} aparece dos veces en el mismo archivo; se conserva la última.`);
      seen[o.num] = 1;
      const neto = o.lineas.reduce((t, l) => t + l.neto, 0);
      o.neto = round(neto * 100) / 100;
      if (!o.lineas.length) warnings.push(`${hoja}: OC ${o.num} sin líneas de producto.`);
      else if (o.estado !== 'Nula' && Math.abs(o.total - neto * 1.19) > 2 && Math.abs(o.total - neto) > 2)
        warnings.push(`${hoja}: OC ${o.num}: total ${o.total} no cuadra con neto de líneas ${round(neto)} (ni con IVA ni exento).`);
      if (o.moneda && o.moneda !== '$') warnings.push(`${hoja}: OC ${o.num} en moneda ${o.moneda}: montos en moneda de origen.`);
    });
    const dedup = Object.values(ocs.reduce((m, o) => ((m[o.num] = o), m), {}));
    return { ocs: dedup, desde: rango ? toISO(rango[1]) : '', hasta: rango ? toISO(rango[2]) : '' };
  }

  const EXTRA_SII = ['MONTO NETO ACTIVO FIJO', 'IVA ACTIVO FIJO', 'IVA USO COMUN', 'IMPTO SIN DERECHO A CREDITO', 'IVA NO RETENIDO', 'TABACOS PUROS', 'TABACOS CIGARRILLOS', 'TABACOS ELABORADOS', 'NCE O NDE SOBRE FACT DE COMPRA', 'CODIGO OTRO IMPUESTO', 'VALOR OTRO IMPUESTO', 'TASA OTRO IMPUESTO'];
  /** Libro de compras SII (formato Registro de Compras y Ventas, CSV o Excel). */
  function parseLC(rows, warnings, hoja, periodo) {
    const h = findHeader(rows, ['RUT Proveedor', 'Folio', 'Monto Total']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const hdr = rows[h];
    const base = ['NRO', 'TIPO DOC', 'TIPO COMPRA', 'RUT PROVEEDOR', 'RAZON SOCIAL', 'FOLIO', 'FECHA DOCTO', 'FECHA RECEPCION', 'FECHA ACUSE', 'MONTO EXENTO', 'MONTO NETO', 'MONTO IVA RECUPERABLE', 'MONTO IVA NO RECUPERABLE', 'CODIGO IVA NO REC', 'MONTO TOTAL'];
    const recs = [];
    const keys = {};
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const rut = normRut(r[c('RUT Proveedor')]);
      if (!rut) continue;
      const tipo = num(r[c('Tipo Doc')]) || tipoFromText(r[c('Tipo Doc')]);
      const folio = s(r[c('Folio')]).replace(/\.0$/, '');
      const rec = {
        key: factKey(rut, tipo, folio), periodo, nro: num(r[c('Nro')]), tipo, tipoCompra: s(r[c('Tipo Compra')]), rut,
        razon: s(r[c('Razon Social')]), folio, fDoc: toISO(r[c('Fecha Docto')]), fRecep: toISO(r[c('Fecha Recepcion')]),
        fAcuse: toISO(r[c('Fecha Acuse')]), exento: num(r[c('Monto Exento')]), neto: num(r[c('Monto Neto')]),
        iva: num(r[c('Monto IVA Recuperable')]), ivaNoRec: num(r[c('Monto Iva No Recuperable')]),
        codIvaNoRec: s(r[c('Codigo IVA No Rec.')]), total: num(r[c('Monto Total')]), extra: {}, fila: i + 1,
      };
      hdr.forEach((hh, j) => {
        const k = normName(hh);
        if (k && EXTRA_SII.includes(k) && r[j] !== null && r[j] !== undefined && r[j] !== '' && r[j] !== 0) rec.extra[s(hh)] = r[j];
      });
      // columnas de control del informe (si existen)
      const om = c('Nº OC manual (opcional)');
      if (om >= 0 && s(r[om])) rec.ocManual = s(r[om]).replace(/\.0$/, '');
      const em = c('Estado Pago (manual / provisorio)');
      if (em >= 0 && s(r[em])) rec.estadoManual = s(r[em]);
      const fp = c('Fecha Pago');
      if (fp >= 0 && r[fp]) rec.fechaPagoManual = toISO(r[fp]);
      if (!rutValido(rut)) warnings.push(`${hoja}: fila ${i + 1}: RUT ${rut} con dígito verificador inválido.`);
      if (Math.abs(rec.exento + rec.neto + rec.iva + rec.ivaNoRec - rec.total) > 2 && !Object.keys(rec.extra).length)
        warnings.push(`${hoja}: folio ${folio} (${rut}): exento + neto + IVA ≠ total.`);
      const vacio = (x) => !x.total && !x.neto && !x.exento;
      if (keys[rec.key]) {
        const prev = keys[rec.key];
        warnings.push(`${hoja}: documento duplicado en el archivo: ${TIPOS_DOC[tipo] || tipo} ${folio} de ${rut} (filas ${prev.fila} y ${i + 1}). Se conserva una sola vez${vacio(rec) ? ' (la fila con montos)' : ''}.`);
        if (vacio(rec) || !vacio(prev)) continue;
      }
      if (vacio(rec) && !keys[rec.key]) warnings.push(`${hoja}: fila ${i + 1}: documento ${folio} de ${rut} sin montos.`);
      keys[rec.key] = rec;
    }
    Object.values(keys).forEach((r) => recs.push(r));
    let periodoSugerido = periodo;
    if (!periodoSugerido) {
      const cnt = {};
      recs.forEach((r) => { const m = monthOf(r.fRecep || r.fDoc); if (m) cnt[m] = (cnt[m] || 0) + 1; });
      periodoSugerido = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0] || '';
    }
    return { recs, periodoSugerido };
  }

  /** Excel de pagos / cuentas por pagar (hoja Documentos o PAGOS). */
  function parsePagos(rows, warnings, hoja) {
    const h = findHeader(rows, ['RUT', 'Folio', 'Total', 'Pagado', 'Saldo']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const out = {};
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const rut = normRut(r[c('RUT')]);
      if (!rut) continue;
      const tipoTxt = s(r[c('Tipo')]);
      const tipo = tipoFromText(tipoTxt);
      const folio = s(r[c('Folio')]).replace(/\.0$/, '');
      const p = {
        key: factKey(rut, tipo, folio), proveedor: s(r[c('Proveedor')]), rut, tipoTxt, tipo, folio,
        fDoc: toISO(r[c('Fecha doc.')]), fVenc: toISO(r[c('Vencimiento')]), semana: s(r[c('Semana')]),
        total: num(r[c('Total')]), pagado: num(r[c('Pagado')]), nc: num(r[c('NC aplicada')]), saldo: num(r[c('Saldo')]),
        estado: s(r[c('Estado')]), vencida: s(r[c('Vencida')]), dias: num(r[c('Días')]), fila: i + 1,
      };
      if (!tipo) warnings.push(`${hoja}: fila ${i + 1}: tipo de documento "${tipoTxt}" no reconocido.`);
      if (out[p.key]) warnings.push(`${hoja}: documento repetido ${tipoTxt} ${folio} de ${rut}; se conserva el último.`);
      if (Math.abs(p.total - p.pagado - p.nc - p.saldo) > 2 && !/NC|SOBRE/i.test(p.estado))
        warnings.push(`${hoja}: ${tipoTxt} ${folio} (${rut}): total − pagado − NC ≠ saldo.`);
      out[p.key] = p;
    }
    return Object.values(out);
  }
  function parseBanco(rows) {
    const h = findHeader(rows, ['Banco', 'Fecha', 'Cargo']);
    if (h < 0) return [];
    const c = colIndex(rows[h]);
    const out = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      if (!r.length) continue;
      out.push({ banco: s(r[c('Banco')]), fecha: toISO(r[c('Fecha')]), desc: s(r[c('Descripcion')]), cargo: num(r[c('Cargo')]), abono: num(r[c('Abono')]), conciliado: s(r[c('Conciliado')]) });
    }
    return out;
  }

  /**
   * Boletas de honorarios recibidas. Acepta el informe del SII (N° Boleta, Fecha, Estado, Rut emisor,
   * Nombre, Brutos, Retenido, Pagado) o una planilla propia (RUT, Razón social, Folio, Monto, Mes, Ítem).
   * Si una boleta aparece en varias filas con distinto mes, se guarda como imputación repartida.
   */
  function parseBH(rows, warnings, hoja, anio, tipoDoc) {
    tipoDoc = tipoDoc || 'BHE';
    let h = -1;
    for (let i = 0; i < Math.min(rows.length, 30); i++) {
      const n = (rows[i] || []).map(normName);
      const tieneRut = n.some((x) => x.startsWith('RUT'));
      const tieneFolio = n.some((x) => /^(N|NO|NRO|NUMERO)? ?(BOLETA|FOLIO)$|^FOLIO$|^N BOLETA$|^NRO BOLETA$|^N$|^NRO$/.test(x) || x === 'FOLIO');
      const tieneMonto = n.some((x) => /^(BRUTO|BRUTOS|MONTO|MONTO BRUTO|HONORARIO BRUTO|TOTAL HONORARIOS)$/.test(x));
      if (tieneRut && tieneFolio && tieneMonto && !n.includes('MONTO TOTAL')) { h = i; break; }
    }
    if (h < 0) return null;
    // BTE emitidas: sobre el encabezado vienen los grupos Emisión (la empresa) y Receptor (el prestador)
    if (h > 0) { const g = (rows[h - 1] || []).map(normName); if (g.some((x) => x === 'EMISION') && g.some((x) => x === 'RECEPTOR')) tipoDoc = 'BTE'; }
    const hdr = (rows[h] || []).map(normName);
    const find = (re) => hdr.findIndex((x) => re.test(x));
    const findLast = (re) => { for (let k = hdr.length - 1; k >= 0; k--) if (re.test(hdr[k])) return k; return -1; };
    // Boletas de terceros: el informe trae el RUT del emisor (la empresa) y el del receptor (el prestador); se usa el último.
    const cRut = findLast(/^RUT/), cNom = findLast(/NOMBRE|RAZON SOCIAL/), cFol = find(/BOLETA$|^FOLIO$|^N BOLETA$|^NRO BOLETA$|^N$|^NRO$/);
    const cFecha = find(/^FECHA( BOLETA| EMISION)?$/), cEst = find(/^ESTADO$/), cBruto = find(/^(BRUTO|BRUTOS|MONTO|MONTO BRUTO|HONORARIO BRUTO|TOTAL HONORARIOS)$/);
    const cRet = find(/RETENIDO|RETENCION/), cLiq = find(/^PAGADO$|LIQUIDO/), cMes = find(/^MES$/), cItem = find(/^ITEM$/), cTipo = find(/^TIPO DE COSTO$/), cDesc = find(/DESCRIPCION|GLOSA/);
    const out = {};
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const rut = normRut(r[cRut]);
      const folio = s(r[cFol]).replace(/\.0$/, '');
      if (!rut || !folio) continue;
      const estado = cEst >= 0 ? s(r[cEst]) : '';
      if (/NUL/i.test(estado)) { warnings.push(`${hoja}: boleta ${folio} de ${rut} está anulada; no se incorpora.`); continue; }
      const bruto = num(r[cBruto]);
      const key = factKey(rut, tipoDoc, folio);
      let mes = '';
      if (cMes >= 0 && s(r[cMes])) { const m = mesFromName(r[cMes]); const f = toISO(r[cFecha]); mes = m ? (f ? f.slice(0, 4) : String(anio || new Date().getFullYear())) + '-' + pad(m) : monthOf(toISO(r[cMes])); }
      const fecha = cFecha >= 0 ? toISO(r[cFecha]) : '';
      if (!out[key]) out[key] = { key, tipo: tipoDoc, rut, razon: s(r[cNom]).replace(/\s+/g, ' ').trim(), folio, fDoc: fecha, fRecep: fecha, exento: 0, neto: 0, iva: 0, ivaNoRec: 0, total: 0, retencion: 0, liquido: 0, extra: {}, split: [], itemSugerido: cItem >= 0 ? s(r[cItem]) : '', tipoSugerido: cTipo >= 0 ? s(r[cTipo]) : '', glosa: cDesc >= 0 ? s(r[cDesc]) : '', fila: i + 1 };
      const b = out[key];
      b.neto += bruto; b.total += bruto;
      b.retencion += cRet >= 0 ? num(r[cRet]) : 0;
      b.liquido += cLiq >= 0 ? num(r[cLiq]) : 0;
      if (mes) b.split.push({ mes, monto: bruto });
    }
    Object.values(out).forEach((b) => { if (b.split.length <= 1) { b.mesSugerido = b.split[0] ? b.split[0].mes : ''; b.split = []; } });
    return Object.values(out);
  }

  /** Maestro general Softland (productos y cuentas). */
  function parseMaestro(rows) {
    const h = findHeader(rows, ['Código', 'Descripción', 'Cuenta contable']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const out = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const cod = s(r[c('Código')]);
      if (!cod) continue;
      out.push({ cod, desc: s(r[c('Descripción')]), grupo: s(r[c('Grupo')]), familia: s(r[c('Subgrupo')]) || s(r[c('Categoría')]), categoria: s(r[c('Categoría')]), um: s(r[c('Unidad de medida')]), cuenta: s(r[c('Cuenta contable')]), descCuenta: s(r[c('Descripción cuenta')]), estado: s(r[c('Estado')]), origen: 'Maestro Softland' });
    }
    return out;
  }
  function parseCuentasProductos(rows) {
    const h = findHeader(rows, ['Código producto', 'Descripción']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const cc = c('Cuenta contable sugerida') >= 0 ? c('Cuenta contable sugerida') : c('Cuenta contable');
    const out = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const cod = s(r[c('Código producto')]);
      if (!cod) continue;
      out.push({ cod, desc: s(r[c('Descripción')]), familia: s(r[c('Familia')]), cuenta: s(r[cc]), descCuenta: s(r[c('Descripción cuenta')]), item: c('Ítem presupuestario') >= 0 ? s(r[c('Ítem presupuestario')]) : '', tipoCosto: c('Tipo de costo') >= 0 ? s(r[c('Tipo de costo')]) : '', origen: 'Cuentas Productos (informe)' });
    }
    return out;
  }
  /** Equivalencias: auxiliares Softland (A–D) y proveedor OC → RUT (E–I). */
  /** Maestro de servicios / productos con nombres de columna variables (Softland u hoja propia). */
  const ALIAS_MAESTRO = {
    cod: ['Código producto', 'Código servicio', 'Código', 'Codigo', 'Cod producto', 'Cod servicio', 'CodProd', 'Cod Prod', 'Cod'],
    desc: ['Descripción', 'Descripción producto', 'Descripción servicio', 'DesProd', 'Des Prod', 'Glosa', 'Nombre', 'Producto', 'Servicio'],
    cuenta: ['Cuenta contable', 'Cuenta contable sugerida', 'Cuenta', 'CtaCble', 'Cta Cble', 'Cta contable', 'Código cuenta', 'Cod cuenta', 'PCCODI'],
    descCuenta: ['Descripción cuenta', 'Nombre cuenta', 'Glosa cuenta', 'Desc cuenta', 'PCDESC'],
    familia: ['Familia', 'Subgrupo', 'Grupo', 'Categoría', 'Tipo'],
  };
  function headerMaestroFlex(rows) {
    for (let i = 0; i < Math.min(rows.length, 30); i++) {
      const names = (rows[i] || []).map(normName);
      const idx = (al) => { for (const a of al) { const j = names.indexOf(normName(a)); if (j >= 0) return j; } return -1; };
      const c = { cod: idx(ALIAS_MAESTRO.cod), desc: idx(ALIAS_MAESTRO.desc), cuenta: idx(ALIAS_MAESTRO.cuenta), descCuenta: idx(ALIAS_MAESTRO.descCuenta), familia: idx(ALIAS_MAESTRO.familia) };
      if (c.cod >= 0 && c.cuenta >= 0 && c.cod !== c.cuenta) return { h: i, c };
    }
    return null;
  }
  function parseMaestroFlex(rows) {
    const hd = headerMaestroFlex(rows);
    if (!hd) return null;
    const { h, c } = hd;
    const g = (r, k) => (c[k] >= 0 ? s(r[c[k]]) : '');
    const out = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const cod = g(r, 'cod');
      if (!cod) continue;
      out.push({ cod, desc: g(r, 'desc'), familia: g(r, 'familia'), cuenta: g(r, 'cuenta'), descCuenta: g(r, 'descCuenta'), origen: 'Maestro de servicios' });
    }
    return out;
  }

  function parseEquivalencias(rows) {
    const h = findHeader(rows, ['CodAux', 'NomAux', 'Rut']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const aux = [], eq = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      if (s(r[c('CodAux')]) || s(r[c('NomAux')])) aux.push({ cod: s(r[c('CodAux')]), nom: s(r[c('NomAux')]), rut: normRut(r[c('Rut')]) });
      const pe = c('Proveedor (hoja oc)');
      if (pe >= 0 && s(r[pe])) eq.push({ nombre: s(r[pe]), rut: normRut(r[c('RUT asignado')]), razonLibros: s(r[c('Razón social en libros')]), similitud: num(r[c('Similitud (cálculo inicial)')]), estado: s(r[c('Estado')]), codAux: c('Cod aux asignado') >= 0 ? s(r[c('Cod aux asignado')]) : '' });
    }
    return { aux, eq };
  }
  function parseAuxiliares(rows) {
    const h = findHeader(rows, ['CodAux', 'NomAux']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const out = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      if (!s(r[c('CodAux')]) && !s(r[c('NomAux')])) continue;
      out.push({ cod: s(r[c('CodAux')]), nom: s(r[c('NomAux')]), rut: normRut(r[c('Rut')] ?? r[c('RutAux')]) });
    }
    return out;
  }
  /** Estructura del flujo (Tipo de costo / Ítem / Cuenta) de la hoja FLUJO del informe. */
  function parseFlujo(rows) {
    const plan = [];
    let anio = 0, orden = 0;
    rows.forEach((r) => {
      if (normName(r && r[0]) === 'ANO' && num(r[1])) anio = num(r[1]);
      const t = s(r && r[0]);
      if ((t === 'Fijo' || t === 'Variable') && s(r[2])) plan.push({ tipo: t, item: s(r[1]), cuenta: s(r[2]), descCuenta: s(r[3]), orden: orden++ });
    });
    return { plan, anio };
  }
  function parsePlanCuentas(rows) {
    const h = findHeader(rows, ['Descripción cuenta', 'Cuenta contable']);
    if (h < 0) return null;
    const c = colIndex(rows[h]);
    const out = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      if (s(r[c('Descripción cuenta')])) out.push({ descCuenta: s(r[c('Descripción cuenta')]), cuenta: s(r[c('Cuenta contable')]) });
    }
    return out;
  }

  /**
   * Reconoce un libro Excel/CSV y devuelve lo que contiene.
   * opts.periodo: 'AAAA-MM' del libro de compras (si se conoce).
   */
  function parseWorkbook(XLSX, wb, fileName, opts = {}) {
    const warnings = [];
    const res = { tipos: [], oc: null, lc: [], bh: null, pagos: null, banco: [], productos: null, cuentasProductos: null, auxiliares: null, equivalencias: null, plan: null, planCuentas: null, anio: 0, warnings, hojas: [] };
    const names = wb.SheetNames;
    const byTrim = {};
    names.forEach((n) => (byTrim[normName(n)] = n));
    const esInforme = names.some((n) => /^FLUJO/i.test(n.trim())) && names.some((n) => /^OC \d{4}/i.test(n.trim()));
    let anio = 0;
    if (esInforme || (opts.tipo === 'plan' && names.some((n) => /^FLUJO/i.test(n.trim())))) {
      const f = parseFlujo(grid(XLSX, wb.Sheets[names.find((n) => /^FLUJO/i.test(n.trim()))]));
      res.plan = f.plan; anio = f.anio;
    }
    names.forEach((name) => {
      const ws = wb.Sheets[name];
      const rows = grid(XLSX, ws);
      const t = name.trim();
      if (!rows.length) return;
      const head = rows.slice(0, 12).map((r) => (r || []).map(s).join(' ')).join(' ');
      if (/Ordenes de Compra/i.test(head) && rows.some((r) => normName(r && r[0]) === normName('Nº Orden'))) {
        const p = parseOC(rows, warnings, t);
        if (!anio && p.hasta) anio = Number(p.hasta.slice(0, 4));
        res.oc = res.oc ? { ...p, ocs: res.oc.ocs.concat(p.ocs) } : p;
        res.hojas.push({ hoja: t, tipo: 'Órdenes de compra', filas: p.ocs.length });
        return;
      }
      if (opts.tipo !== 'lc' && opts.tipo !== 'pagos') {
        const p = parseBH(rows, warnings, t, opts.anio || anio, opts.bhTipo);
        if (p) {
          // mes del informe escrito en la hoja ("Informe correspondiente a Octubre del año 2026" o "al mes 10 del año 2026") manda sobre el mes elegido en pantalla
          const cab = normName(rows.slice(0, 15).map((r) => (r || []).join(' ')).join(' '));
          const m1 = /CORR?E?S?PONDIENTE AL MES (\d{1,2}) DEL ANO (\d{4})/.exec(cab), m2 = /CORR?E?S?PONDIENTE A (ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE) DEL ANO (\d{4})/.exec(cab);
          const perHoja = m1 ? m1[2] + '-' + pad(Number(m1[1])) : m2 ? m2[2] + '-' + pad(mesFromName(m2[1])) : '';
          p.forEach((b) => { if (!b.mesSugerido && !b.split.length) b.mesSugerido = perHoja || opts.periodo || monthOf(b.fDoc); }); res.bh = (res.bh || []).concat(p); res.hojas.push({ hoja: t, tipo: p.some((b) => b.tipo === 'BTE') ? 'Boletas de prestación de servicios de terceros' : 'Boletas de honorarios', filas: p.length }); return; }
      }
      if (/^LC\b/i.test(t) || /^LV COMPRAS/i.test(t) || findHeader(rows, ['RUT Proveedor', 'Folio', 'Monto Total']) >= 0) {
        let per = opts.periodo || '';
        const mm = mesFromName(t);
        if (/^LC\b/i.test(t) && mm && (anio || opts.anio)) per = (opts.anio || anio) + '-' + pad(mm);
        const p = parseLC(rows, warnings, t, per);
        if (p) { res.lc.push({ hoja: t, periodo: per || p.periodoSugerido, periodoSugerido: p.periodoSugerido, recs: p.recs, periodoConfirmado: !!per }); res.hojas.push({ hoja: t, tipo: 'Libro de compras SII', filas: p.recs.length }); return; }
      }
      if (/^(PAGOS|Documentos)$/i.test(t) || (findHeader(rows, ['RUT', 'Folio', 'Pagado', 'Saldo']) >= 0 && findHeader(rows, ['RUT Proveedor']) < 0)) {
        const p = parsePagos(rows, warnings, t);
        if (p) { res.pagos = p; res.hojas.push({ hoja: t, tipo: 'Pagos / cuentas por pagar', filas: p.length }); return; }
      }
      if (/^Conciliaci/i.test(t)) { res.banco = parseBanco(rows); res.hojas.push({ hoja: t, tipo: 'Movimientos bancarios', filas: res.banco.length }); return; }
      if (/^Equivalencias$/i.test(t)) {
        const p = parseEquivalencias(rows);
        if (p) { res.auxiliares = p.aux; res.equivalencias = p.eq; res.hojas.push({ hoja: t, tipo: 'Auxiliares y equivalencias', filas: p.aux.length + p.eq.length }); return; }
      }
      if (/^Cuentas Productos$/i.test(t)) { res.cuentasProductos = parseCuentasProductos(rows); res.hojas.push({ hoja: t, tipo: 'Cuentas por producto', filas: (res.cuentasProductos || []).length }); return; }
      if (/^Plan Cuentas/i.test(t)) { res.planCuentas = parsePlanCuentas(rows); res.hojas.push({ hoja: t, tipo: 'Plan de cuentas sugerido', filas: (res.planCuentas || []).length }); return; }
      if (findHeader(rows, ['Código', 'Descripción', 'Cuenta contable']) >= 0) { res.productos = parseMaestro(rows); res.hojas.push({ hoja: t, tipo: 'Maestro de productos', filas: (res.productos || []).length }); return; }
      if (findHeader(rows, ['Código producto', 'Descripción']) >= 0) { const p = (parseCuentasProductos(rows) || []).map((x) => Object.assign(x, { origen: 'Maestro de servicios' })); if (p.length) { res.productos = (res.productos || []).concat(p); res.hojas.push({ hoja: t, tipo: 'Maestro de servicios / productos', filas: p.length }); return; } }
      if (findHeader(rows, ['CodAux', 'NomAux']) < 0 && headerMaestroFlex(rows)) { const p = parseMaestroFlex(rows); if (p && p.length) { res.productos = (res.productos || []).concat(p); res.hojas.push({ hoja: t, tipo: 'Maestro de servicios / productos', filas: p.length }); return; } }
      if (findHeader(rows, ['CodAux', 'NomAux']) >= 0) { res.auxiliares = parseAuxiliares(rows); res.hojas.push({ hoja: t, tipo: 'Auxiliares Softland', filas: (res.auxiliares || []).length }); return; }
      if (/^FLUJO/i.test(t)) { res.hojas.push({ hoja: t, tipo: 'Estructura del flujo presupuestario', filas: (res.plan || []).length }); return; }
      res.hojas.push({ hoja: t, tipo: 'No reconocida (se conserva el archivo original)', filas: rows.length });
    });
    res.anio = anio;
    if (esInforme) res.tipos.push('informe');
    if (res.oc) res.tipos.push('oc');
    if (res.lc.length) res.tipos.push('lc');
    if (res.pagos) res.tipos.push('pagos');
    if (res.bh) res.tipos.push('bh');
    if (res.productos || res.cuentasProductos) res.tipos.push('productos');
    if (res.auxiliares || res.equivalencias) res.tipos.push('auxiliares');
    if (res.plan && res.plan.length) res.tipos.push('plan');
    res.fileName = fileName;
    return res;
  }
  function readFile(XLSX, data, fileName, opts) {
    let wb;
    if (/\.csv$/i.test(fileName) || typeof data === 'string') {
      const text = typeof data === 'string' ? data : new TextDecoder(guessEncoding(data)).decode(data);
      const first = text.split(/\r?\n/)[0] || '';
      const FS = (first.match(/;/g) || []).length > (first.match(/,/g) || []).length ? ';' : ',';
      wb = XLSX.read(text, { type: 'string', FS, raw: true, cellDates: true });
    } else if (esHTML(data)) {
      // Informes del SII que se descargan como .xls pero son una tabla HTML (p. ej. informe mensual de boletas de honorarios).
      let text = new TextDecoder(guessEncoding(data)).decode(data);
      text = text.replace(/&nbsp;/g, ' ').replace(/&deg;/g, '°').replace(/&([aeiouAEIOU])acute;/g, '$1\u0301').replace(/&([nN])tilde;/g, '$1\u0303').replace(/&amp;/g, '&').normalize('NFC');
      // algunos informes (p. ej. BTE emitidas) traen texto antes de la tabla: se lee desde la primera tabla
      const iTab = text.search(/<table[\s>]/i);
      if (/<x:WorksheetSource\s+HRef=/i.test(text) && !/<td/i.test(text.replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<!--[\s\S]*?-->/g, ''))) throw new Error('Este archivo es una "página web" de Excel y no trae los datos (quedan en una carpeta aparte). Ábralo en Excel y use Guardar como → "Libro de Excel (*.xlsx)", y suba ese archivo.');
      wb = XLSX.read(text.trim().startsWith('<') || iTab < 0 ? text : '<html><body>' + text.slice(iTab) + '</body></html>', { type: 'string', raw: true });
      const plano = normName(text.replace(/<[^>]*>/g, ' ').slice(0, 3000));
      const mm = /INFORME CORR?E?S?PONDIENTE AL MES (\d{1,2}) DEL ANO (\d{4})/.exec(plano);
      opts = Object.assign({}, opts || {});
      const mn = /INFORME CORR?E?S?PONDIENTE A (ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|SETIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE) DEL ANO (\d{4})/.exec(plano);
      if (mm) opts.periodo = mm[2] + '-' + pad(Number(mm[1]));
      else if (mn) opts.periodo = mn[2] + '-' + pad(mesFromName(mn[1] === 'SETIEMBRE' ? 'SEPTIEMBRE' : mn[1]));
      // BTE emitidas: la tabla trae Emisión (la empresa) y Receptor (el prestador)
      if (/\bEMISION\b/.test(plano) && /\bRECEPTOR\b/.test(plano)) opts.bhTipo = 'BTE';
      if (/TERCERO/.test(plano) || /TER\b|TERCERO/i.test(fileName.replace(/\.xls$/i, ''))) opts.bhTipo = 'BTE';
    } else wb = XLSX.read(data, { type: 'array', cellDates: true });
    return parseWorkbook(XLSX, wb, fileName, opts);
  }
  /**
   * Informe PDF del SII: "Boletas de honorarios electrónicas recibidas" o "Boletas de prestación de servicios de terceros".
   * lines: texto del PDF, una línea por renglón. Cada boleta: Nº, fecha, estado, RUT, nombre, brutos, retenido, pagado.
   */
  function readBHPdf(lines, fileName, opts) {
    opts = opts || {};
    lines = lines.slice();
    const warnings = [];
    const res = { tipos: [], oc: null, lc: [], bh: null, pagos: null, banco: [], productos: null, cuentasProductos: null, auxiliares: null, equivalencias: null, plan: null, planCuentas: null, anio: 0, warnings, hojas: [] };
    const cab = normName(lines.slice(0, 40).join(' '));
    const terceros = opts.bhTipo ? opts.bhTipo === 'BTE' : /TERCERO/.test(cab) || /TERCERO/.test(normName(fileName));
    const tipoDoc = terceros ? 'BTE' : 'BHE';
    const reRut = /(\d{1,2}\.?\d{3}\.?\d{3}\s?-\s?[\dkK])(?![\d])/, reFecha = /(\d{2})[\/-](\d{2})[\/-](\d{4})/, esNum = /^\$?-?\d{1,3}(\.\d{3})*$|^\$?-?\d+$/;
    const rows = [['Nº boleta', 'Estado', 'Fecha', 'RUT', 'Nombre', 'Brutos', 'Retenido', 'Pagado']];
    let ignoradas = 0;
    const ocr = lines[0] === '[OCR]';
    if (ocr) lines = lines.slice(1);
    const malas = [];
    let totales = null, vigentes = -1;
    lines.forEach((l) => {
      const mv = /VIGENTES\s*:?\s*(\d+)/i.exec(normName(l).replace(/\s+/g, ' ') + ' ' + l); if (mv) vigentes = Number(mv[1]);
      if (/TOTALES/i.test(l)) { const t = l.split(/\s+/).filter((x) => esNum.test(x)).slice(-3).map((x) => num(x.replace(/[$.]/g, ''))); if (t.length === 3) totales = t; }
    });
    lines.forEach((l) => {
      const ruts = [...l.matchAll(new RegExp(reRut.source, 'g'))], m = ruts[ruts.length - 1], fe = reFecha.exec(l);
      if (!m || !fe || /^\s*TOTAL/i.test(l)) return;
      const tail = l.slice(m.index + m[0].length).trim().split(/\s+/).filter(Boolean);
      const montos = [];
      while (tail.length && montos.length < 3 && esNum.test(tail[tail.length - 1])) montos.unshift(num(tail.pop().replace(/[$.]/g, '')));
      if (montos.length < 3) { ignoradas++; return; }
      while (tail.length && /^(SI|NO|S|N)$/i.test(tail[tail.length - 1])) tail.pop();
      const head = l.slice(0, m.index).replace(reFecha, ' ').trim().split(/\s+/);
      const folio = (head.find((t) => /^\d+$/.test(t)) || '').replace(/^0+(?=\d)/, '');
      const estado = /ANUL|NULA/i.test(l) ? 'ANULADA' : 'VIGENTE';
      if (!folio) { ignoradas++; return; }
      if (Math.abs(montos[0] - montos[1] - montos[2]) > 1) { malas.push(folio); return; }
      rows.push([folio, estado, fe[3] + '-' + fe[2] + '-' + fe[1], m[1].replace(/\s/g, ''), tail.join(' '), montos[0], montos[1], montos[2]]);
    });
    const p = rows.length > 1 ? parseBH(rows, warnings, fileName, 0, tipoDoc) : [];
    (p || []).forEach((b) => { b.mesSugerido = b.mesSugerido || monthOf(b.fDoc) || opts.periodo || ''; b.origenPdf = true; });
    if (malas.length) warnings.unshift(`Boletas ${malas.join(', ')}: bruto − retenido no da el líquido leído, así que no se incorporan. Revise el PDF e ingréselas a mano o suba la planilla del SII.`);
    if (ocr) {
      warnings.push('El PDF no trae texto (viene impreso como imagen): se leyó por reconocimiento de imagen. Revise los montos en la vista previa antes de confirmar.');
      const vig = (p || []).filter((b) => true);
      if (totales) {
        const sb = vig.reduce((t, b) => t + b.total, 0), sl = vig.reduce((t, b) => t + b.liquido, 0);
        if (Math.abs(sb - totales[0]) > 1 || Math.abs(sl - totales[2]) > 1) warnings.unshift(`Las boletas leídas (bruto ${sb}, líquido ${sl}) no cuadran con los totales del informe (bruto ${totales[0]}, líquido ${totales[2]}). Falta o está mal leída alguna boleta: no confirme sin revisar.`);
        else warnings.push(`Cuadra con los totales del informe: bruto ${totales[0]}, retenido ${totales[1]}, líquido ${totales[2]}.`);
      } else warnings.unshift('No se encontró la fila de totales del informe para comprobar la lectura. Revise cada boleta antes de confirmar.');
      if (vigentes >= 0 && vigentes !== vig.length) warnings.unshift(`El informe dice ${vigentes} boletas vigentes y se leyeron ${vig.length}.`);
    }
    if (ignoradas) warnings.push(`${ignoradas} renglones con RUT y fecha no se pudieron leer como boleta (revise que el PDF sea el informe del SII).`);
    if (!p || !p.length) warnings.unshift('No se reconocieron boletas en el PDF. Debe ser el informe del SII de boletas de honorarios recibidas o de boletas de terceros.');
    if (ocr && (!p || !p.length)) warnings.push(`Lectura por imagen: ${lines.length} renglones. Renglones con RUT: ${lines.filter((l) => reRut.test(l)).slice(0, 4).join(' ¦ ') || 'ninguno'}`);
    else {
      res.bh = p; res.tipos.push('bh');
      res.hojas.push({ hoja: fileName, tipo: terceros ? 'Boletas de prestación de servicios de terceros (PDF SII)' : 'Boletas de honorarios recibidas (PDF SII)', filas: p.length });
      const bruto = p.reduce((t, b) => t + b.total, 0), ret = p.reduce((t, b) => t + b.retencion, 0), liq = p.reduce((t, b) => t + b.liquido, 0);
      if (Math.abs(bruto - ret - liq) > p.length) warnings.push(`Brutos (${bruto}) − retenido (${ret}) no cuadra con pagado (${liq}). Revise el PDF.`);
    }
    return res;
  }
  function esHTML(buf) { const a = new Uint8Array(buf.slice(0, 4096)); const t = String.fromCharCode.apply(null, a).trim().toLowerCase(); if (/^(pk|\xd0\xcf)/.test(t.slice(0, 2))) return false; return (t.startsWith('<') && /<(table|html|tr|meta|!doctype)/.test(t)) || /<table[\s>]/.test(t); }
  function guessEncoding(buf) {
    try { new TextDecoder('utf-8', { fatal: true }).decode(buf); return 'utf-8'; } catch (e) { return 'windows-1252'; }
  }

  // ───────────────────────── bases acumuladas (maestro de servicios y pagos) ─────────────────────────
  /** Mezcla productos de una carga en un mapa (mismas reglas que el modelo: el maestro Softland manda sobre "Cuentas Productos"). */
  function mergeProductosDe(map, d) {
    if (d.cuentasProductos) d.cuentasProductos.forEach((p) => { const e = map[p.cod]; map[p.cod] = Object.assign({}, p, e && e.origen === 'Maestro Softland' ? { cuenta: e.cuenta || p.cuenta, descCuenta: e.descCuenta || p.descCuenta, origen: e.origen, grupo: e.grupo, um: e.um } : {}); });
    if (d.productos) d.productos.forEach((p) => { const e = map[p.cod] || {}; map[p.cod] = Object.assign({}, e, p, { cuenta: p.cuenta || e.cuenta || '', descCuenta: p.descCuenta || e.descCuenta || '', familia: p.familia || e.familia || '', item: e.item || '', tipoCosto: e.tipoCosto || '' }); });
    return map;
  }
  /**
   * Agrega un nuevo maestro a la base acumulada. Los códigos que ya estaban conservan su cuenta (lo ya registrado no cambia);
   * los códigos nuevos se agregan. Con actualizar=true, también se actualizan las cuentas que cambiaron.
   */
  function consolidarProductos(prevList, d, actualizar) {
    const map = {};
    (prevList || []).forEach((p) => (map[p.cod] = Object.assign({}, p)));
    const nuevo = mergeProductosDe({}, d);
    const nuevos = [], cambios = [];
    Object.values(nuevo).forEach((p) => {
      const e = map[p.cod];
      if (!e) { map[p.cod] = p; nuevos.push(p.cod); return; }
      if (p.cuenta && e.cuenta && p.cuenta !== e.cuenta) { cambios.push({ cod: p.cod, desc: p.desc || e.desc, antes: e.cuenta, despues: p.cuenta }); if (actualizar) map[p.cod] = Object.assign({}, e, p); return; }
      if (!e.cuenta && p.cuenta) map[p.cod] = Object.assign({}, e, p);
    });
    return { lista: Object.values(map), nuevos, cambios };
  }
  /** Agrega una hoja de pagos a la base: cada documento toma su último estado; los que no vienen conservan el anterior. */
  function consolidarPagos(prevList, nuevos) {
    const map = {};
    (prevList || []).forEach((p) => (map[p.key] = p));
    let agregados = 0, actualizados = 0, iguales = 0;
    (nuevos || []).forEach((p) => {
      const e = map[p.key];
      if (!e) agregados++; else if (JSON.stringify(Object.assign({}, e, { src: 0 })) === JSON.stringify(Object.assign({}, p, { src: 0 }))) iguales++; else actualizados++;
      map[p.key] = p;
    });
    return { lista: Object.values(map), agregados, actualizados, iguales, conservados: Object.keys(map).length - (nuevos || []).length };
  }

  // ───────────────────────── modelo consolidado ─────────────────────────
  const CFG_DEFECTO = { tolerancia: 1000, patronExcluir: 'BANCO|SCOTIABANK|BANK', rutsExcluidos: {}, rutsIncluidos: {} };

  /**
   * imports: [{id, fecha, estado:'activa'|..., archivo, data: parseWorkbook()-like, periodos}]
   * edits: {prov:{[nombreNorm]:{rut,codAux,razonSII,aliases,estado,cuentaDefecto,nota}}, aux:{[cod]:{cod,nom,rut,eliminado}},
   *         prod:{[cod]:{cuenta,descCuenta,item,tipoCosto,familia,desc,estado}}, fact:{[key]:{mes,cuenta,item,tipoCosto,nota,excluir}},
   *         assoc:{[id]:{id,fact,oc,monto,origen,t,u,anulada}}, cuentas:{[cuenta]:{item,tipo,descCuenta}}, cfg:{} }
   */
  function buildModel(imports, edits) {
    edits = Object.assign({ prov: {}, aux: {}, prod: {}, fact: {}, assoc: {}, cuentas: {}, cfg: {}, reglas: {}, manual: {}, linea: {} }, edits || {});
    const cfg = Object.assign({}, CFG_DEFECTO, edits.cfg || {});
    const avisos = [];
    const activos = imports.filter((i) => i.estado === 'activa').sort((a, b) => (a.fecha < b.fecha ? -1 : 1));
    const baseProd = activos.find((i) => i.base === 'productos'), basePag = activos.find((i) => i.base === 'pagos');
    const M = { ocs: {}, facts: {}, pagos: {}, banco: [], productos: {}, aux: [], eqBase: {}, plan: [], planCuentas: [], cfg, avisos, origen: {} };

    activos.forEach((imp) => {
      const d = imp.data || {};
      (d.oc ? d.oc.ocs : []).forEach((o) => {
        const prev = M.ocs[o.num];
        if (prev && (prev.total !== o.total || prev.estado !== o.estado)) avisos.push({ tipo: 'OC actualizada', texto: `OC ${o.num}: la carga "${imp.archivo}" cambia ${prev.estado} $${prev.total} → ${o.estado} $${o.total}. Se usa la carga más reciente.` });
        M.ocs[o.num] = Object.assign({}, o, { src: imp.id });
      });
      (d.lc || []).forEach((libro) => libro.recs.forEach((f) => {
        const prev = M.facts[f.key];
        if (prev && prev.periodo !== libro.periodo) avisos.push({ tipo: 'Documento duplicado', texto: `${TIPOS_DOC[f.tipo] || f.tipo} ${f.folio} de ${f.razon} aparece en el libro ${mesLabel(prev.periodo)} y en ${mesLabel(libro.periodo)}. Se cuenta una sola vez (libro ${mesLabel(libro.periodo)}).` });
        else if (prev && prev.total !== f.total) avisos.push({ tipo: 'Documento modificado', texto: `${f.folio} de ${f.razon}: monto distinto entre cargas (${prev.total} → ${f.total}).` });
        M.facts[f.key] = Object.assign({}, f, { periodo: libro.periodo, src: imp.id });
      }));
      (d.bh || []).forEach((b) => {
        const prev = M.facts[b.key];
        if (prev && prev.total !== b.total) avisos.push({ tipo: 'Documento modificado', texto: `Boleta ${b.folio} de ${b.razon}: monto distinto entre cargas (${prev.total} → ${b.total}).` });
        // Las boletas van al flujo por el monto líquido (pagado), no por el bruto.
        const liq = b.liquido > 0 ? b.liquido : b.total - (b.retencion || 0);
        const fr = b.total ? liq / b.total : 1;
        const split = (b.split || []).map((x) => Object.assign({}, x, { monto: Math.round(x.monto * fr) }));
        M.facts[b.key] = Object.assign({}, b, { neto: liq, split, periodo: b.mesSugerido || (b.split[0] && b.split[0].mes) || monthOf(b.fDoc), src: imp.id, esBH: true });
      });
      if (d.pagos && (!basePag || imp === basePag)) { M.pagos = {}; d.pagos.forEach((p) => (M.pagos[p.key] = Object.assign({}, p, { src: imp.id }))); M.pagosFecha = imp.ultimaFecha || imp.fecha; M.pagosArchivo = imp.ultimoArchivo || imp.archivo; }
      if (d.banco && d.banco.length) M.banco = d.banco;
      if (imp === baseProd) (d.productos || []).forEach((p) => (M.productos[p.cod] = Object.assign({}, p)));
      else if (!baseProd) mergeProductosDe(M.productos, d);
      if (d.auxiliares) M.aux = d.auxiliares.map((a) => Object.assign({}, a));
      if (d.equivalencias) d.equivalencias.forEach((e) => (M.eqBase[normName(e.nombre)] = e));
      if (d.plan && d.plan.length) M.plan = d.plan.map((p) => Object.assign({}, p));
      if (d.planCuentas) M.planCuentas = d.planCuentas;
    });

    // auxiliares con ediciones manuales
    const auxMap = {};
    M.aux.forEach((a, i) => (auxMap[a.cod || ('#' + i)] = Object.assign({ origen: 'Softland' }, a)));
    Object.values(edits.aux).forEach((a) => { if (a.eliminado) delete auxMap[a.cod]; else auxMap[a.cod] = Object.assign({}, auxMap[a.cod] || {}, a, { origen: auxMap[a.cod] ? 'Softland (editado)' : 'Manual' }); });
    M.aux = Object.values(auxMap);

    // plan presupuestario (cuenta → ítem / tipo de costo). Regla del informe: vale la primera fila de cada cuenta.
    // ediciones del plan, por nombre de ítem original: {item, tipo, cuenta, descCuenta, eliminado}
    Object.entries(edits.cuentas).forEach(([itemOrig, e]) => {
      const i = M.plan.findIndex((x) => normName(x.item) === normName(itemOrig));
      if (e.eliminado) { if (i >= 0) M.plan.splice(i, 1); return; }
      if (i >= 0) Object.assign(M.plan[i], e, { editado: true });
      else M.plan.push(Object.assign({ orden: 9000 + M.plan.length, nueva: true }, e));
    });
    // ítems del flujo para boletas (si el plan no los tiene): Honorarios Profesionales
    if (M.plan.length) [['Boletas de honorarios'], ['Boletas de terceros']].forEach(([it]) => {
      if (M.plan.some((x) => normName(x.item) === normName(it))) return;
      const base = M.plan.find((x) => /HONORARIO/.test(normName(x.descCuenta))) || {};
      M.plan.push({ tipo: 'Variable', item: it, cuenta: base.cuenta || '5-01-01-065', descCuenta: base.descCuenta || 'Honorarios Profesionales', orden: 9500 + M.plan.length, nueva: true, auto: true });
    });
    M.planPorCuenta = {};
    M.plan.forEach((p) => { if (!M.planPorCuenta[p.cuenta]) M.planPorCuenta[p.cuenta] = p; });
    M.planPorItem = {};
    M.plan.forEach((p) => { if (p.item && !M.planPorItem[normName(p.item)]) M.planPorItem[normName(p.item)] = p; });
    M.itemACuenta = (item) => { const p = M.planPorItem[normName(item)]; return p ? p : null; };
    M.descCuenta = {};
    M.plan.forEach((p) => { if (p.descCuenta) M.descCuenta[p.cuenta] = p.descCuenta; });
    Object.values(M.productos).forEach((p) => { if (p.cuenta && p.descCuenta && !M.descCuenta[p.cuenta]) M.descCuenta[p.cuenta] = p.descCuenta; });
    M.planCuentas.forEach((p) => { if (p.cuenta && !M.descCuenta[p.cuenta]) M.descCuenta[p.cuenta] = p.descCuenta; });

    // códigos que aparecen en OC pero no están en ningún maestro
    Object.values(M.ocs).forEach((o) => o.lineas.forEach((l) => { if (l.cod && !M.productos[l.cod]) M.productos[l.cod] = { cod: l.cod, desc: l.desc, familia: '', cuenta: '', descCuenta: '', origen: 'Solo en OC (código nuevo)' }; }));
    // productos con clasificación final
    Object.entries(edits.prod).forEach(([cod, e]) => { M.productos[cod] = Object.assign({ cod, origen: 'Manual' }, M.productos[cod] || {}, e, { editado: true }); });
    Object.values(M.productos).forEach((p) => {
      const pl = M.planPorCuenta[p.cuenta];
      p.itemFinal = p.item || (pl ? pl.item : '');
      p.tipoFinal = p.tipoCosto || (pl ? pl.tipo : '');
      p.descCuentaFinal = p.descCuenta || M.descCuenta[p.cuenta] || '';
      p.clasificado = !!(p.cuenta && p.tipoFinal);
    });

    // proveedores: nombre en OC → RUT
    const auxPorNombre = {};
    M.aux.forEach((a) => { const k = normName(a.nom); (auxPorNombre[k] = auxPorNombre[k] || []).push(a); });
    const razonPorRut = {};
    Object.values(M.facts).forEach((f) => { if (!razonPorRut[f.rut]) razonPorRut[f.rut] = f.razon; });
    Object.values(M.pagos).forEach((p) => { if (!razonPorRut[p.rut]) razonPorRut[p.rut] = p.proveedor; });
    const rutPorRazon = {};
    Object.entries(razonPorRut).forEach(([rut, rz]) => (rutPorRazon[normName(rz)] = rut));
    const auxPorRut = {};
    M.aux.forEach((a) => { if (a.rut) (auxPorRut[a.rut] = auxPorRut[a.rut] || []).push(a); });
    M.razonPorRut = razonPorRut; M.auxPorRut = auxPorRut;

    const provs = {};
    const aliasDe = {};
    Object.entries(edits.prov).forEach(([k, e]) => (e.aliases || []).forEach((al) => (aliasDe[normName(al)] = k)));
    const nombresOC = new Set(Object.values(M.ocs).map((o) => o.proveedor));
    Object.values(edits.prov).forEach((e) => e.nombre && nombresOC.add(e.nombre));
    nombresOC.forEach((nombre) => {
      const k = normName(nombre);
      const ed = edits.prov[k] || (aliasDe[k] ? edits.prov[aliasDe[k]] : null);
      const base = M.eqBase[k];
      const auxs = auxPorNombre[k] || [];
      let rut = '', fuente = '', estado = '';
      if (ed && ed.rut) { rut = ed.rut; fuente = 'Equivalencia confirmada'; estado = ed.estado || 'Confirmado'; }
      else if (base && base.rut) { rut = base.rut; fuente = 'Equivalencias del informe'; estado = base.estado === 'Manual' ? 'Confirmado' : 'Automático'; }
      else if (auxs.length && new Set(auxs.map((a) => a.rut)).size === 1 && auxs[0].rut) { rut = auxs[0].rut; fuente = 'Maestro de auxiliares Softland'; estado = 'Automático'; }
      else if (rutPorRazon[k]) { rut = rutPorRazon[k]; fuente = 'Razón social idéntica en SII'; estado = 'Automático'; }
      const auxDelRut = rut ? auxPorRut[rut] || [] : [];
      const codAux = (ed && ed.codAux) || (auxDelRut[0] || auxs[0] || {}).cod || '';
      const problemas = [];
      if (!rut) problemas.push('Sin RUT asignado');
      if (rut && !rutValido(rut)) problemas.push('RUT con dígito verificador inválido');
      auxs.forEach((a) => { if (a.rut && rut && a.rut !== rut) problemas.push(`El auxiliar ${a.cod} (${a.nom}) tiene RUT ${a.rut}, distinto al asignado`); });
      if (rut && !razonPorRut[rut]) problemas.push('El RUT no aparece en los libros de compras cargados');
      if (problemas.length && estado !== 'Confirmado') estado = rut ? 'Revisar' : 'Sin RUT';
      provs[k] = { k, nombre, rut, fuente, estado, codAux, razonSII: razonPorRut[rut] || (ed && ed.razonSII) || '', aliases: (ed && ed.aliases) || [], problemas, cuentaDefecto: (ed && ed.cuentaDefecto) || '', excluir: (ed && ed.excluir) || false };
    });
    M.provs = provs;
    const rutDeNombre = (n) => { const k = normName(n); return provs[k] ? provs[k].rut : ''; };
    M.rutDeNombre = rutDeNombre;
    // auxiliares duplicados o inconsistentes
    M.auxProblemas = [];
    Object.entries(auxPorRut).forEach(([rut, list]) => { if (list.length > 1) M.auxProblemas.push({ rut, texto: `RUT ${rut} tiene ${list.length} auxiliares: ${list.map((a) => a.cod + ' ' + a.nom).join(' · ')}` }); });
    M.aux.forEach((a) => { if (a.rut && !rutValido(a.rut)) M.auxProblemas.push({ rut: a.rut, texto: `Auxiliar ${a.cod} ${a.nom}: RUT ${a.rut} con dígito verificador inválido` }); });
    const codCount = {};
    M.aux.forEach((a) => (codCount[a.cod] = (codCount[a.cod] || 0) + 1));
    Object.entries(codCount).forEach(([c, n]) => { if (n > 1) M.auxProblemas.push({ rut: '', texto: `Código auxiliar ${c} repetido ${n} veces` }); });

    // exclusión del flujo (bancos u otros)
    const re = cfg.patronExcluir ? new RegExp('\\b(' + cfg.patronExcluir + ')\\b', 'i') : null;
    M.reglas = edits.reglas;
    M.regla = (rut) => edits.reglas[rut] || null;
    M.excluido = (rut, razon) => {
      const rg = edits.reglas[rut];
      if (rg && rg.excluir) return rg.motivo || 'Excluido del flujo';
      if (rg && rg.incluir) return '';
      if (re && re.test(razon || razonPorRut[rut] || '')) return 'Banco (no se considera en el flujo)';
      return '';
    };

    // ── OC
    // OC ingresadas a mano (no vienen de Softland). Si Softland trae el mismo número, vale la de Softland.
    Object.entries(edits.ocman || {}).forEach(([n, m]) => {
      if (!m || !n) return;
      if (M.ocs[n] && !M.ocs[n].esManual) { avisos.push({ tipo: 'OC manual duplicada', texto: `La OC manual ${n} ya viene en la carga de Softland: se usa la de Softland.` }); return; }
      const lineas = (m.lineas || []).filter((x) => num(x.neto)).map((x, i) => ({ l: i + 1, cod: '', desc: s(x.desc), um: '', cant: 1, pu: num(x.neto), sub: num(x.neto), dsc: 0, neto: num(x.neto), fEnt: '', cuentaM: s(x.cuenta), itemM: s(x.item) }));
      const neto = lineas.reduce((t, l) => t + l.neto, 0);
      M.ocs[n] = { num: n, estado: m.anulada ? 'Nula' : 'Manual', etapa: 'Ingresada a mano', fEmision: m.fEmision || '', fEntrega: '', proveedor: s(m.proveedor), area: '', moneda: '$', total: Math.round(neto * (m.exenta ? 1 : 1.19)), lineas, src: 'manual', esManual: true, rutManual: normRut(m.rut), nota: s(m.nota) };
    });
    Object.values(M.ocs).forEach((o) => {
      o.rut = o.rutManual || rutDeNombre(o.proveedor);
      o.nula = o.estado === 'Nula';
      o.mes = monthOf(o.fEmision);
      o.netoOC = o.lineas.reduce((t, l) => t + l.neto, 0);
      o.lineas.forEach((l) => {
        const p = M.productos[l.cod];
        l.cuenta = p ? p.cuenta : '';
        l.descCuenta = p ? p.descCuentaFinal : '';
        l.item = p ? p.itemFinal : '';
        l.tipo = p ? p.tipoFinal : '';
        l.clasificado = !!(p && p.cuenta);
        // Corrección manual de emergencia de la línea (no modifica el archivo original ni el maestro).
        const el = edits.linea[o.num + '|' + l.l] || (l.cuentaM || l.itemM ? { cuenta: l.cuentaM, item: l.itemM } : null);
        if (el && (el.cuenta || el.item)) {
          const pi = el.item ? M.itemACuenta(el.item) : null;
          const c = el.cuenta || (pi ? pi.cuenta : '') || l.cuenta;
          const pc = M.planPorCuenta[c] || {};
          l.cuentaOriginal = l.cuenta;
          l.cuenta = c;
          l.descCuenta = el.cuenta ? (pc.descCuenta || el.descCuenta || '') : l.descCuenta;
          l.item = el.item || pc.item || '';
          l.tipo = el.tipo || (pi ? pi.tipo : '') || pc.tipo || '';
          l.clasificado = !!c;
          l.manual = el;
        }
      });
      o.facts = []; o.asignado = 0;
    });

    // ── facturas
    Object.values(M.facts).forEach((f) => {
      const ed = edits.fact[f.key] || {};
      f.sg = signo(f.tipo);
      f.netoDoc = (f.neto + f.exento) * f.sg;
      f.ivaDoc = (f.iva + f.ivaNoRec) * f.sg;
      f.totalDoc = f.total * f.sg;
      f.mesImput = ed.mes || f.periodo;
      f.mesImputEditado = !!ed.mes;
      f.nota = ed.nota || '';
      f.descripcion = ed.desc !== undefined ? ed.desc : (f.glosa || '');
      f.exclMotivo = ed.excluir ? (ed.motivoExcluir || 'Excluida manualmente') : (ed.incluir ? '' : M.excluido(f.rut, f.razon));
      f.enFlujo = !f.exclMotivo;
      f.cuentaManual = ed.cuenta || '';
      f.itemManual = ed.item || '';
      f.tipoManual = ed.tipoCosto || '';
      f.forzarCuenta = !!ed.forzar && !!(ed.cuenta || ed.item);
      const rg = edits.reglas[f.rut] || {};
      f.sinOC = !!rg.sinOC || (!!f.esBH && !rg.requiereOC);
      f.clase = rg.clase || (f.esBH ? 'Honorarios' : 'Proveedor');
      // imputación presupuestaria: un mes, o repartida entre meses (montos netos)
      const split = (ed.split && ed.split.length ? ed.split : (!ed.mes && f.split && f.split.length ? f.split : null));
      f.imputaciones = split ? split.map((x) => ({ mes: x.mes, monto: Number(x.monto) * (x.monto && Math.sign(x.monto) !== f.sg ? f.sg : 1) })) : [{ mes: f.mesImput, monto: f.netoDoc }];
      if (split) { f.mesImput = split.map((x) => x.mes).sort()[0]; f.mesImputEditado = !!ed.split; f.repartida = true; }
      const sumSplit = f.imputaciones.reduce((t, x) => t + x.monto, 0);
      f.splitDescuadre = Math.abs(sumSplit - f.netoDoc) > 0.5 ? sumSplit - f.netoDoc : 0;
      f.assocs = []; f.asignado = 0;
      const p = M.pagos[ed.pagoKey || f.key];
      f.pago = p || null;
      f.pagoManualKey = ed.pagoKey || '';
      if (!p) { f.estadoPago = 'Sin registro en pagos'; f.pagado = 0; f.saldo = f.total; }
      else {
        const e = normName(p.estado);
        f.pagado = p.pagado; f.saldo = p.saldo; f.ncAplicada = p.nc;
        if (e === 'PAGADA' || e === 'SOBREPAGO' || (p.saldo === 0 && p.pagado > 0)) f.estadoPago = 'Pagada';
        else if (e.startsWith('NC')) f.estadoPago = 'Nota de crédito';
        else if (e === 'PARCIAL' || (p.pagado > 0 && p.saldo > 0)) f.estadoPago = 'Parcialmente pagada';
        else f.estadoPago = 'Pendiente';
        if (p.saldo === 0 && p.pagado === 0 && p.nc > 0 && !e.startsWith('NC')) f.estadoPago = 'Cancelada con NC';
      }
      f.fechaPago = '';
    });
    // Facturas anuladas: el pago muestra que una NC la canceló por completo. Se busca la NC del mismo RUT por el mismo total.
    {
      const ncs = Object.values(M.facts).filter((n) => n.sg < 0);
      const usadas = new Set();
      Object.values(M.facts).filter((f) => f.estadoPago === 'Cancelada con NC').sort((a, b) => (a.fDoc < b.fDoc ? -1 : 1)).forEach((f) => {
        f.anulada = true;
        const cand = ncs.filter((n) => n.rut === f.rut && !usadas.has(n.key) && Math.abs(Math.abs(n.total) - f.total) <= 1 && (n.fDoc || '') >= (f.fDoc || '')).sort((a, b) => (a.fDoc < b.fDoc ? -1 : 1));
        if (cand.length) { usadas.add(cand[0].key); f.ncAnula = cand[0].key; cand[0].anulaA = f.key; }
      });
      // NC de cualquier mes que anula una factura completa de otro libro (aunque la hoja de pagos aún no lo diga):
      // mismo RUT, mismo total y factura anterior o del mismo día. Solo si hay una única factura posible (las ambiguas no se aplican).
      M.ncAmbiguas = [];
      ncs.filter((n) => !n.anulaA && !usadas.has(n.key)).sort((a, b) => (a.fDoc < b.fDoc ? -1 : 1)).forEach((n) => {
        const cand = Object.values(M.facts).filter((f) => f.sg > 0 && !f.esBH && !f.anulada && f.rut === n.rut && Math.abs(f.total - Math.abs(n.total)) <= 1 && (f.fDoc || '') <= (n.fDoc || ''));
        if (cand.length === 1) { const f = cand[0]; usadas.add(n.key); f.anulada = true; f.ncAnula = n.key; n.anulaA = f.key; }
        else if (cand.length > 1) M.ncAmbiguas.push({ nc: n.key, facturas: cand.map((f) => f.key) });
      });
      // lo anulado no va al flujo: la factura anulada y la NC que la anula (salvo que se incluya a mano)
      Object.values(M.facts).forEach((f) => {
        const ed = edits.fact[f.key] || {};
        if (ed.incluir || ed.excluir) return;
        if (f.anulada) { f.exclMotivo = 'Anulada con nota de crédito'; f.enFlujo = false; }
        else if (f.anulaA) { f.exclMotivo = 'Nota de crédito que anula la factura ' + (M.facts[f.anulaA] ? M.facts[f.anulaA].folio : ''); f.enFlujo = false; }
      });
    }
    // fecha de pago desde la conciliación bancaria (texto "F<folio>")
    M.banco.forEach((b) => {
      const m = /F(\d{2,})\b/.exec(b.conciliado || '');
      if (!m) return;
      const fs = Object.values(M.facts).filter((f) => f.folio === m[1] && normName(b.conciliado).includes(normName(f.razon).split(' ')[0]));
      if (fs.length === 1) fs[0].fechaPago = b.fecha;
    });
    Object.values(M.facts).forEach((f) => { if (!f.fechaPago && f.fechaPagoManual) f.fechaPago = f.fechaPagoManual; });

    // ── asociaciones confirmadas
    M.assocs = Object.values(edits.assoc).filter((a) => !a.anulada && M.facts[a.fact] && M.ocs[a.oc]);
    M.assocsHuerfanas = Object.values(edits.assoc).filter((a) => !a.anulada && (!M.facts[a.fact] || !M.ocs[a.oc]));
    // asociaciones a OC que no están en las cargas (p. ej. OC de meses anteriores): se respetan, sin líneas para clasificar
    M.assocsHuerfanas.forEach((a) => { const f = M.facts[a.fact]; if (f) { f.assocExternas = (f.assocExternas || []).concat(a); } });
    M.assocs.forEach((a) => {
      const f = M.facts[a.fact], o = M.ocs[a.oc];
      f.assocs.push(a); f.asignado += a.monto;
      o.facts.push(a); o.asignado += a.monto;
    });

    // ── estados
    const tol = cfg.tolerancia;
    Object.values(M.facts).forEach((f) => {
      f.libre = f.netoDoc - f.asignado;
      f.conciliada = f.assocs.length > 0 || !!(f.assocExternas && f.assocExternas.length);
      f.ocExternas = (f.assocExternas || []).map((a) => a.oc);
      f.problemas = [];
      if (f.splitDescuadre) f.problemas.push(`La imputación repartida por meses no suma el neto del documento (diferencia ${round(f.splitDescuadre)})`);
      if (f.conciliada && Math.abs(f.asignado) > Math.abs(f.netoDoc) + 0.5) f.problemas.push('La factura está asignada por más de su monto neto');
      f.assocs.forEach((a) => { const o = M.ocs[a.oc]; if (o.rut && o.rut !== f.rut) f.problemas.push(`RUT de la OC ${o.num} (${o.rut}) distinto al de la factura`); if (o.nula) f.problemas.push(`Asociada a la OC ${o.num}, que está anulada`); });
    });
    Object.values(M.ocs).forEach((o) => {
      o.saldo = o.nula ? 0 : o.netoOC - o.asignado;
      o.diferencia = o.netoOC - o.asignado;
      o.problemas = [];
      if (!o.rut) o.problemas.push('Proveedor sin RUT asignado');
      o.facts.forEach((a) => { const f = M.facts[a.fact]; if (o.rut && f.rut !== o.rut) o.problemas.push(`Factura ${f.folio} con RUT distinto`); });
      // estado de facturación
      if (o.nula) o.estadoFact = 'Anulada';
      else if (!o.facts.length) o.estadoFact = 'Sin factura';
      else if (o.asignado > o.netoOC + tol) { o.estadoFact = 'Diferencia por revisar'; o.problemas.push(`Facturado ${round(o.asignado)} supera el neto de la OC ${round(o.netoOC)}`); }
      else if (o.asignado < o.netoOC - tol) o.estadoFact = 'Facturación parcial';
      else o.estadoFact = 'Facturada';
      // estado de pago (sobre sus facturas)
      const est = o.facts.map((a) => M.facts[a.fact]).filter((f) => f.sg > 0).map((f) => f.estadoPago);
      if (o.nula) o.estadoPago = 'Anulada';
      else if (!est.length) o.estadoPago = 'Sin factura';
      else if (est.every((e) => e === 'Pagada' || e === 'Cancelada con NC')) o.estadoPago = 'Pagada contra factura';
      else if (est.some((e) => e === 'Pagada' || e === 'Parcialmente pagada')) o.estadoPago = 'Parcialmente pagada contra factura';
      else o.estadoPago = 'Pendiente de pago contra factura';
      // estado de control (único)
      if (o.nula) o.estadoControl = 'Anulada';
      else if (o.problemas.length && o.facts.length) o.estadoControl = 'Diferencia por revisar';
      else if (o.estadoFact === 'Sin factura') o.estadoControl = 'Sin factura';
      else if (o.estadoFact === 'Facturación parcial') o.estadoControl = 'Facturación parcial';
      else o.estadoControl = o.estadoPago;
      o.tipoCruce = [...new Set(o.facts.map((a) => a.origen))].join(' / ');
    });

    // gastos ingresados manualmente (remuneraciones, contribuciones, seguros, licencias, etc.)
    M.manuales = Object.values(edits.manual).filter((g) => !g.anulado).map((g) => {
      const pl = g.item ? M.itemACuenta(g.item) : null;
      return Object.assign({}, g, { neto: Number(g.neto) || 0, cuenta: g.cuenta || (pl ? pl.cuenta : '') || 'SIN CLASIFICAR', tipo: g.tipo || (pl ? pl.tipo : ''), pagado: Number(g.pagado) || 0 });
    });
    // pagos sin documento en los libros (o con diferencias de tipo/folio)
    const usados = new Set(Object.values(M.facts).filter((f) => f.pago).map((f) => f.pago.key));
    M.pagosSinFactura = Object.values(M.pagos).filter((p) => !usados.has(p.key)).map((p) => {
      const cands = Object.values(M.facts).filter((f) => f.rut === p.rut && !f.pago && (f.total === Math.abs(p.total) || f.folio === p.folio));
      return Object.assign({}, p, { candidatas: cands.map((f) => f.key) });
    });
    M.propuestas = proponer(M);
    return M;
  }

  // ───────────────────────── conciliación OC – factura ─────────────────────────
  /** Propone asociaciones por reglas exactas. Nunca confirma nada por sí sola. */
  function proponer(M) {
    const tol = M.cfg.tolerancia;
    const ocsPorRut = {};
    Object.values(M.ocs).forEach((o) => { if (!o.nula && o.rut) (ocsPorRut[o.rut] = ocsPorRut[o.rut] || []).push(o); });
    const pend = Object.values(M.facts).filter((f) => f.enFlujo && !f.conciliada && !f.sinOC && f.sg > 0 && Math.abs(f.netoDoc) > 0);
    const res = {};
    const exactasPorOC = {};
    pend.forEach((f) => {
      const cands = ocsPorRut[f.rut] || [];
      const exactas = [], aprox = [], abiertas = [];
      cands.forEach((o) => {
        let regla = '';
        if (o.asignado === 0 && o.total === f.total) regla = 'RUT + monto total exacto';
        else if (o.asignado === 0 && Math.round(o.netoOC) === Math.round(f.netoDoc)) regla = 'RUT + monto neto exacto';
        else if (o.asignado > 0 && Math.round(o.saldo) === Math.round(f.netoDoc)) regla = 'RUT + saldo por facturar exacto';
        if (regla) { exactas.push({ oc: o.num, regla, dif: 0 }); return; }
        if (o.asignado === 0 && Math.abs(o.total - f.total) <= tol) aprox.push({ oc: o.num, regla: 'RUT + total aproximado', dif: f.total - o.total });
        else if (o.saldo > 0 && Math.abs(o.saldo - f.netoDoc) <= tol) aprox.push({ oc: o.num, regla: 'RUT + saldo aproximado', dif: f.netoDoc - o.saldo });
        else if (o.saldo > tol) abiertas.push({ oc: o.num, regla: 'OC abierta del mismo proveedor', dif: f.netoDoc - o.saldo });
      });
      exactas.forEach((e) => (exactasPorOC[e.oc] = (exactasPorOC[e.oc] || 0) + 1));
      res[f.key] = { fact: f.key, exactas, aprox, abiertas };
    });
    // sugerencia en orden cronológico para coincidencias exactas repetidas (p. ej. servicios mensuales del mismo monto)
    const grupos = {};
    Object.values(res).forEach((p) => { if (p.exactas.length > 1 || (p.exactas.length === 1 && exactasPorOC[p.exactas[0].oc] > 1)) { const f = M.facts[p.fact]; (grupos[f.rut] = grupos[f.rut] || []).push(p); } });
    Object.values(grupos).forEach((lista) => {
      lista.sort((a, b) => (M.facts[a.fact].fDoc < M.facts[b.fact].fDoc ? -1 : 1));
      const usadas = new Set();
      lista.forEach((p) => {
        const ops = p.exactas.map((e) => M.ocs[e.oc]).filter((o) => !usadas.has(o.num)).sort((a, b) => (a.fEmision < b.fEmision ? -1 : a.fEmision > b.fEmision ? 1 : Number(a.num) - Number(b.num)));
        if (ops.length) { p.sugerida = ops[0].num; usadas.add(ops[0].num); }
      });
    });
    Object.values(res).forEach((p) => {
      if (p.exactas.length === 1 && exactasPorOC[p.exactas[0].oc] === 1) p.tipo = 'Exacta única';
      else if (p.exactas.length) p.tipo = 'Varias alternativas exactas';
      else if (p.aprox.length) p.tipo = 'Solo coincidencias aproximadas';
      else if (p.abiertas.length) p.tipo = 'OC abiertas del proveedor (revisión manual)';
      else p.tipo = 'Sin OC candidata';
    });
    return res;
  }

  /** Cuenta sugerida para un proveedor según las cuentas de sus OC (≥ 80 % del neto en una cuenta). */
  function cuentaSugeridaProveedor(M, rut) {
    const pesos = {};
    let tot = 0;
    Object.values(M.ocs).forEach((o) => { if (o.rut === rut && !o.nula) o.lineas.forEach((l) => { if (l.cuenta) { pesos[l.cuenta] = (pesos[l.cuenta] || 0) + Math.abs(l.neto); tot += Math.abs(l.neto); } }); });
    const best = Object.entries(pesos).sort((a, b) => b[1] - a[1])[0];
    return best && best[1] / tot >= 0.8 ? { cuenta: best[0], share: best[1] / tot } : null;
  }

  /** Valida una asociación (lista de {oc, monto}) antes de confirmarla. */
  function validarAsociacion(M, factKey, lista) {
    const f = M.facts[factKey];
    const errores = [], avisos = [];
    if (!f) return { errores: ['Factura no encontrada'], avisos };
    const yaOtros = f.assocs.reduce((t, a) => t + a.monto, 0);
    const nuevo = lista.reduce((t, a) => t + Number(a.monto || 0), 0);
    if (!lista.length) errores.push('Seleccione al menos una OC.');
    if (Math.abs(yaOtros + nuevo) > Math.abs(f.netoDoc) + 0.5) errores.push(`La factura tiene neto ${round(f.netoDoc)} y quedaría asignada por ${round(yaOtros + nuevo)}: una factura no puede usarse dos veces para cuadrar montos.`);
    lista.forEach((a) => {
      const o = M.ocs[a.oc];
      if (!o) { errores.push(`La OC ${a.oc} no existe en las cargas.`); return; }
      if (o.nula) errores.push(`La OC ${o.num} está anulada.`);
      if (!Number(a.monto)) errores.push(`Monto en cero para la OC ${o.num}.`);
      if (Math.sign(Number(a.monto)) !== Math.sign(f.netoDoc) && Number(a.monto)) errores.push('El monto asignado debe tener el mismo signo que el documento.');
      if (o.rut && o.rut !== f.rut) avisos.push(`RUT distinto: OC ${o.num} es ${o.rut} y la factura es ${f.rut}. Requiere revisión manual.`);
      if (!o.rut) avisos.push(`La OC ${o.num} no tiene RUT de proveedor asignado.`);
      if (o.asignado + Number(a.monto) > o.netoOC + M.cfg.tolerancia) avisos.push(`La OC ${o.num} quedaría facturada por sobre su neto (${round(o.asignado + Number(a.monto))} de ${round(o.netoOC)}).`);
      if (f.assocs.some((x) => x.oc === o.num)) avisos.push(`La factura ya estaba asociada a la OC ${o.num}; se sumará el monto.`);
    });
    return { errores, avisos };
  }
  /** Reparte el neto libre de una factura entre las OC elegidas según su saldo. */
  function repartoSugerido(M, factKey, ocs) {
    const f = M.facts[factKey];
    let resto = f.netoDoc - f.asignado;
    return ocs.map((num, i) => {
      const o = M.ocs[num];
      let m = i === ocs.length - 1 ? resto : (f.sg > 0 ? Math.min(resto, Math.max(o.saldo, 0)) : resto);
      m = Math.round(m * 100) / 100;
      resto -= m;
      return { oc: num, monto: m };
    });
  }

  // ───────────────────────── control presupuestario ─────────────────────────
  /** Partes de una factura por cuenta: lo asociado a OC se reparte por línea; el resto según clasificación manual. */
  function partesFactura(M, f) {
    // El flujo usa solo la cuenta y el mes elegidos para el documento (o la regla del proveedor).
    // La OC asociada (cruce por auxiliar y monto) no aporta cuenta: no se usan los códigos de producto de sus líneas.
    const c = clasificacionSinOC(M, f);
    return [Object.assign({ monto: f.netoDoc }, c, { oc: f.assocs.map((a) => a.oc).join(', ') })];
  }

  /** Clasificación de la parte de un documento que no está asociada a OC. */
  function clasificacionSinOC(M, f) {
    const desde = (item, cuenta, tipo, origen) => {
      const pi = item ? M.itemACuenta(item) : null;
      const c = cuenta || (pi ? pi.cuenta : '');
      const pc = M.planPorCuenta[c] || {};
      return { cuenta: c || 'SIN CLASIFICAR', item: item || pc.item || '', tipo: tipo || (pi ? pi.tipo : '') || pc.tipo || '', origen: c ? origen : 'Sin OC ni clasificación' };
    };
    if (f.itemManual || f.cuentaManual) return desde(f.itemManual, f.cuentaManual, f.tipoManual, 'Clasificación manual');
    const rg = M.regla(f.rut);
    if (rg && (rg.item || rg.cuenta)) return desde(rg.item, rg.cuenta, rg.tipo, 'Regla del proveedor');
    if (f.itemSugerido) return desde(f.itemSugerido, '', f.tipoSugerido, 'Ítem indicado en el archivo de boletas');
    if (f.esBH) { const it = f.tipo === 'BTE' ? 'Boletas de terceros' : 'Boletas de honorarios'; if (M.itemACuenta(it)) return desde(it, '', '', 'Boleta: ítem ' + it); }
    return { cuenta: 'SIN CLASIFICAR', item: '', tipo: '', origen: 'Sin OC ni clasificación' };
  }

  /** Proveedores con documentos pero sin OC: sugerencia de regla (no se aplica sin confirmar). */
  /**
   * Proveedores con gasto sin clasificar y sin regla: sugiere regla e ítem (no se aplica sin confirmar).
   * Orden de la sugerencia: tipo de proveedor (combustible, TAG, contratista) → nombre del proveedor en el ítem del plan → cuenta habitual de sus OC.
   */
  function sugerirReglas(M) {
    const PAT = [
      [/COPEC|PETROBRAS|ESMAX|SHELL|ENEX|ARAMCO|TERPEL|COMBUSTIBLE/i, 'Combustible', /combustible/i],
      [/CALAMA/i, 'Combustible', /petroleo generador|combustible/i],
      [/AUTOPISTA|CONCESION|VESPUCIO|COSTANERA|RUTA DEL|AUTOVIA|PEAJE|\bTAG\b/i, 'Combustible y peajes (TAG)', /combustible|peaje|tag/i],
      [/CONTRATISTA|MANO DE OBRA|TEMPORER/i, 'Contratista', /contratista/i],
      [/SERVICIO AGRICOLA Y GANADERO/i, 'SAG', /\bSAG\b/],
    ];
    const STOP = new Set('SPA LTDA LIMITADA SOCIEDAD COMERCIAL COMERCIALIZADORA SERVICIOS SERVICIO CHILE EMPRESA EMPRESAS INVERSIONES AGRICOLA AGRICOLAS ELECTRICIDAD ENERGIA AGUA GAS MANTENCION ARRIENDO INGENIERIA CONSTRUCCION CONSTRUCCIONES INDIVIDUAL RESPONSABILIDAD LIMITADA COMPANIA CIA EIRL TRANSPORTES TRANSPORTE DISTRIBUIDORA IMPORTADORA EXPORTADORA EQUIPOS INDUSTRIAL INDUSTRIALES SISTEMAS SOLUCIONES ASESORIAS CONSULTORES CONSULTORIA GRUPO HIJOS CHILENA LATAM SOC SOCIEDAD DEL LOS LAS PARA'.split(' '));
    const porRut = {};
    Object.values(M.facts).forEach((f) => {
      if (!f.enFlujo || f.esBH || M.reglas[f.rut]) return;
      const sc = partesFactura(M, f).filter((p) => p.cuenta === 'SIN CLASIFICAR').reduce((t, p) => t + p.monto, 0);
      const x = (porRut[f.rut] = porRut[f.rut] || { rut: f.rut, razon: f.razon, n: 0, neto: 0, conOC: 0, sinCla: 0, nSinCla: 0 });
      x.n++; x.neto += f.netoDoc; if (f.conciliada) x.conOC++;
      if (Math.abs(sc) > 0.5) { x.sinCla += sc; x.nSinCla++; }
    });
    const ocsPorRut = {};
    Object.values(M.ocs).forEach((o) => { if (o.rut && !o.nula) ocsPorRut[o.rut] = (ocsPorRut[o.rut] || 0) + 1; });
    const planN = M.plan.map((p) => ({ p, n: ' ' + normName(p.item) + ' ' }));
    return Object.values(porRut).filter((x) => x.nSinCla > 0).map((x) => {
      const razon = normName(x.razon);
      let motivo = '', item = '', fuente = '';
      const hit = PAT.find(([re]) => re.test(razon));
      if (hit) { motivo = hit[1]; const re0 = hit[2].source.split('|')[0]; const pi = M.plan.find((p) => new RegExp(re0, 'i').test(normName(p.item))) || M.plan.find((p) => hit[2].test(normName(p.item))); if (pi) { item = pi.item; fuente = 'Tipo de proveedor'; } }
      const persona = (parseInt(String(x.rut).split('-')[0].replace(/\D/g, ''), 10) || 0) < 50000000;
      if (!item && !persona) {
        const toks = razon.split(/\s+/).filter((t) => t.length >= 3 && !STOP.has(t) && !/^\d/.test(t));
        // Puntaje: nombre propio dentro del paréntesis del ítem vale más que una palabra genérica.
        const paren = (it) => normName((String(it).match(/\(([^)]*)\)/) || [])[1] || '');
        let m = null, best = 0;
        planN.forEach((x) => { const pn = ' ' + paren(x.p.item) + ' '; const sc = toks.reduce((t, k) => t + (pn.includes(' ' + k + ' ') ? 2 : x.n.includes(' ' + k + ' ') ? 1 : 0), 0); if (sc > best) { best = sc; m = x; } });
        if (m) { item = m.p.item; fuente = 'Nombre del proveedor en el plan'; }
      }
      if (!item) {
        const cs = cuentaSugeridaProveedor(M, x.rut);
        if (cs) {
          const its = M.plan.filter((p) => p.cuenta === cs.cuenta);
          if (its.length === 1) { item = its[0].item; fuente = 'Cuenta habitual de sus OC'; } else if (its.length > 1) fuente = `Sus OC usan la cuenta ${cs.cuenta} (${its.length} ítems posibles)`;
        }
      }
      const tieneOC = !!ocsPorRut[x.rut];
      return Object.assign(x, { motivo, itemSugerido: item, fuente, tieneOC, nOC: ocsPorRut[x.rut] || 0, modo: tieneOC && !hit ? 'clas' : 'sinOC' });
    }).sort((a, b) => Math.abs(b.sinCla) - Math.abs(a.sinCla));
  }

  /**
   * Control presupuestario por mes, tipo de costo, ítem y cuenta.
   * Comprometido y saldo OC: por mes de emisión de la OC. Facturado y pagado: por mes de imputación de la factura.
   * Lo facturado contra una OC reemplaza su compromiso (no se suman como dos gastos).
   */
  function controlPresupuestario(M, filtro = {}) {
    const filas = {};
    const fila = (mes, cuenta, item, tipo) => {
      const pl = M.planPorCuenta[cuenta] || {};
      item = item || pl.item || (cuenta === 'SIN CLASIFICAR' ? 'Gastos sin clasificación' : 'Cuenta sin ítem asignado');
      tipo = tipo || pl.tipo || 'Sin tipo';
      const k = mes + '|' + tipo + '|' + item + '|' + cuenta;
      return filas[k] || (filas[k] = { mes, tipo, item, cuenta, descCuenta: M.descCuenta[cuenta] || '', comprometido: 0, saldoOC: 0, facturado: 0, factConOC: 0, factSinOC: 0, bh: 0, manual: 0, manuales: new Set(), iva: 0, totalDoc: 0, pagadoNeto: 0, porPagarNeto: 0, ocs: new Set(), facts: new Set() });
    };
    const resumen = { anuladas: { n: 0, neto: 0 }, excluidas: { n: 0, neto: 0, total: 0, docs: [] }, sinClasificar: 0, ocsPendFact: 0, montoPendFact: 0, manual: 0 };
    Object.values(M.ocs).forEach((o) => {
      if (o.nula) { resumen.anuladas.n++; resumen.anuladas.neto += o.netoOC; return; }
      const tot = o.netoOC || 1;
      if (filtro.conOC) o.lineas.forEach((l) => {
        const r = fila(o.mes, l.cuenta || 'SIN CLASIFICAR', l.item, l.tipo);
        r.comprometido += l.neto;
        r.saldoOC += Math.max(o.saldo, 0) * (l.neto / tot);
        r.ocs.add(o.num);
      });
      if (o.saldo > M.cfg.tolerancia) { resumen.ocsPendFact++; resumen.montoPendFact += o.saldo; }
    });
    Object.values(M.facts).forEach((f) => {
      if (!f.enFlujo) { resumen.excluidas.n++; resumen.excluidas.neto += f.netoDoc; resumen.excluidas.total += f.totalDoc; resumen.excluidas.docs.push(f.key); return; }
      const ratioPag = f.total ? Math.min(Math.max(f.pagado / f.total, 0), 1) : 0;
      const pagado = f.sg < 0 ? 1 : ratioPag; // las NC no generan pagos: se consideran aplicadas
      const conPago = !!f.pago || !!f.pagoManual;
      const partes = partesFactura(M, f);
      f.imputaciones.forEach((imp) => {
        const kMes = f.netoDoc ? imp.monto / f.netoDoc : 0;
        partes.forEach((p0) => {
          const monto = p0.monto * kMes;
          const r = fila(imp.mes, p0.cuenta, p0.item, p0.tipo);
          r.facturado += monto;
          if (f.assocs.length) r.factConOC += monto; else r.factSinOC += monto;
          if (f.esBH) r.bh += monto;
          const share = f.netoDoc ? monto / f.netoDoc : 0;
          r.iva += f.ivaDoc * share; r.totalDoc += f.totalDoc * share;
          r.pagadoNeto += monto * (conPago ? pagado : 0);
          r.porPagarNeto += monto * (1 - (conPago ? pagado : 0));
          r.facts.add(f.key);
          if (p0.cuenta === 'SIN CLASIFICAR') resumen.sinClasificar += monto;
        });
      });
    });
    (M.manuales || []).forEach((g) => {
      const r = fila(g.mes, g.cuenta, g.item, g.tipo);
      r.manual += g.neto; r.pagadoNeto += g.pagado; r.porPagarNeto += g.neto - g.pagado;
      r.manuales.add(g.id);
      resumen.manual += g.neto;
    });
    let rows = Object.values(filas).map((r) => Object.assign(r, { gasto: r.facturado + r.manual, ejecutado: r.facturado + r.saldoOC + r.manual, ocs: [...r.ocs], facts: [...r.facts], manuales: [...r.manuales] }));
    if (filtro.desde) rows = rows.filter((r) => r.mes >= filtro.desde);
    if (filtro.hasta) rows = rows.filter((r) => r.mes <= filtro.hasta);
    const orden = (r) => (M.planPorCuenta[r.cuenta] ? M.planPorCuenta[r.cuenta].orden : 99999);
    rows.sort((a, b) => (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : (a.tipo < b.tipo ? -1 : a.tipo > b.tipo ? 1 : orden(a) - orden(b) || (a.cuenta < b.cuenta ? -1 : 1))));
    return { rows, resumen };
  }

  /**
   * Estado de pago de lo comprado con OC, igual que el flujo: facturas con OC en el mes del flujo elegido, por su estado de pago
   * (pagada / parcial / pendiente), y aparte el saldo de OC aún sin facturar (por mes de emisión de la OC).
   */
  /**
   * Cuenta de los productos de una OC según su factura en el flujo (sentido único: factura → producto).
   * No usa la cuenta del maestro de productos. Devuelve { estado, cuenta, item, tipo, meses, facturas, txt }.
   */
  function cuentaOCSegunFactura(M, o) {
    const fs = (o.facts || []).map((a) => M.facts[a.fact]).filter((f) => f && f.enFlujo);
    if (!fs.length) return { estado: 'Sin factura', cuenta: '', item: '', tipo: '', meses: [], facturas: [], txt: 'Sin factura – sin cuenta' };
    const cl = {};
    fs.forEach((f) => partesFactura(M, f).forEach((p) => { const k = p.cuenta + '|' + (p.item || '') + '|' + (p.tipo || ''); cl[k] = cl[k] || { cuenta: p.cuenta, item: p.item || (M.planPorCuenta[p.cuenta] || {}).item || '', tipo: p.tipo || (M.planPorCuenta[p.cuenta] || {}).tipo || '' }; }));
    const vals = Object.values(cl);
    const meses = [...new Set(fs.flatMap((f) => f.imputaciones.map((x) => x.mes)))].sort();
    const facturas = fs.map((f) => f.folio);
    if (vals.length === 1 && vals[0].cuenta === 'SIN CLASIFICAR') return { estado: 'Sin clasificar', cuenta: '', item: '', tipo: '', meses, facturas, txt: 'Sin clasificar (asignar cuenta a la factura)' };
    if (vals.length === 1) return Object.assign({ estado: 'Según factura', meses, facturas, txt: vals[0].item + ' · ' + vals[0].cuenta }, vals[0]);
    return { estado: 'Varias', cuenta: vals.map((v) => v.cuenta).join(' / '), item: vals.map((v) => v.item || 'Sin clasificar').join(' / '), tipo: [...new Set(vals.map((v) => v.tipo).filter(Boolean))].join(' / '), meses, facturas, txt: 'Varias: ' + vals.map((v) => (v.cuenta === 'SIN CLASIFICAR' ? 'Sin clasificar' : v.item || v.cuenta)).join(' / ') };
  }

  /**
   * Sugerencia de cuenta para una factura con OC sin clasificar: busca los mismos códigos de producto en otras
   * facturas que usted ya clasificó a mano. Solo sugiere; nunca se aplica sola. null si no hay base o es ambigua.
   */
  function sugerenciaPorProducto(M, f) {
    if (!f.assocs || !f.assocs.length || !f.enFlujo) return null;
    if (!partesFactura(M, f).some((p) => p.cuenta === 'SIN CLASIFICAR')) return null;
    if (!M.__idxProd) {
      const idx = {};
      Object.values(M.facts).forEach((g) => {
        if (!g.enFlujo || !g.assocs.length || !(g.itemManual || g.cuentaManual)) return;
        const c = clasificacionSinOC(M, g);
        if (c.cuenta === 'SIN CLASIFICAR') return;
        const k = c.tipo + '|' + c.item + '|' + c.cuenta;
        const cods = new Set(g.assocs.flatMap((a) => (M.ocs[a.oc] ? M.ocs[a.oc].lineas.map((l) => l.cod).filter(Boolean) : [])));
        cods.forEach((cod) => { const x = (idx[cod] = idx[cod] || {}); (x[k] = x[k] || { cuenta: c.cuenta, item: c.item, tipo: c.tipo, facts: new Set() }).facts.add(g.key); });
      });
      Object.defineProperty(M, '__idxProd', { value: idx, enumerable: false });
    }
    const cods = [...new Set(f.assocs.flatMap((a) => (M.ocs[a.oc] ? M.ocs[a.oc].lineas.map((l) => l.cod).filter(Boolean) : [])))];
    const votos = {};
    cods.forEach((cod) => Object.entries(M.__idxProd[cod] || {}).forEach(([k, v]) => { const x = (votos[k] = votos[k] || { cuenta: v.cuenta, item: v.item, tipo: v.tipo, cods: [], facts: new Set() }); x.cods.push(cod); v.facts.forEach((fk) => x.facts.add(fk)); }));
    const ord = Object.values(votos).sort((a, b) => b.cods.length - a.cods.length || b.facts.size - a.facts.size);
    if (!ord.length) return null;
    if (ord[1] && ord[1].cods.length === ord[0].cods.length && ord[1].facts.size === ord[0].facts.size) return null;
    return { cuenta: ord[0].cuenta, item: ord[0].item, tipo: ord[0].tipo, cods: ord[0].cods, nFacts: ord[0].facts.size, otras: ord.length - 1 };
  }

  const ESTADOS_PAGO_OC = [['pagada', 'Facturas con OC pagadas'], ['parcial', 'Facturas con OC parcialmente pagadas'], ['pendiente', 'Facturas con OC pendientes de pago']];
  function estadoPagoOC(M, meses) {
    const cat = (f) => (f.estadoPago === 'Pagada' || f.estadoPago === 'Cancelada con NC' || f.sg < 0 ? 'pagada' : f.estadoPago === 'Parcialmente pagada' ? 'parcial' : 'pendiente');
    const celdas = {};
    const celda = (k, m) => (celdas[k + '|' + m] = celdas[k + '|' + m] || { monto: 0, docs: [] });
    Object.values(M.facts).forEach((f) => {
      if (!f.enFlujo || !f.assocs.length) return;
      f.imputaciones.forEach((imp) => { if (!meses.includes(imp.mes)) return; const c = celda(cat(f), imp.mes); c.monto += imp.monto; c.docs.push(f.key); });
    });
    Object.values(M.ocs).forEach((o) => {
      if (o.nula || !meses.includes(o.mes) || o.saldo <= M.cfg.tolerancia) return;
      const c = celda('sinfact', o.mes); c.monto += o.saldo; c.docs.push(o.num);
    });
    return { estados: ESTADOS_PAGO_OC, sinFact: 'Saldo de OC aún sin factura (por mes de emisión)', get: (k, m) => celdas[k + '|' + m] || { monto: 0, docs: [] } };
  }

  /** Meses disponibles (OC, libros, imputaciones). */
  function mesesDisponibles(M) {
    const set = new Set();
    Object.values(M.ocs).forEach((o) => o.mes && set.add(o.mes));
    Object.values(M.facts).forEach((f) => { f.periodo && set.add(f.periodo); (f.imputaciones || []).forEach((x) => x.mes && set.add(x.mes)); });
    (M.manuales || []).forEach((g) => g.mes && set.add(g.mes));
    return [...set].sort();
  }

  const api = {
    MESES, TIPOS_DOC, TIPOS_FACTURA, TIPOS_NC, TIPOS_ND, CFG_DEFECTO,
    s, num, normName, normRut, rutValido, toISO, monthOf, mesNombre, mesLabel, mesFromName, tipoFromText, signo, factKey, similitud,
    fixTexto, grid, parseWorkbook, readFile, readBHPdf, mergeProductosDe, consolidarProductos, consolidarPagos, buildModel, estadoPagoOC, cuentaOCSegunFactura, sugerenciaPorProducto, proponer, cuentaSugeridaProveedor, sugerirReglas, clasificacionSinOC, parseBH, validarAsociacion, repartoSugerido, partesFactura, controlPresupuestario, mesesDisponibles,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Core = api;
})(typeof self !== 'undefined' ? self : this);
