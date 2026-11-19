/*
 * SIU Notas Excel – lógica pura (sin UI): lectura del DOM del SIU, armado y
 * lectura de la planilla, cruce de alumnos y armado del plan de carga.
 * Se carga como content script (mundo aislado) y también se puede usar en Node para tests.
 */
(function (root) {
  'use strict';

  // ---------------------------------------------------------------------------
  // Situaciones que se pueden pedir desde la planilla
  // ---------------------------------------------------------------------------
  const SIT = {
    REGULAR: 'Regular',
    PROMOCIONA: 'Promociona',
    LIBRE_INAS: 'Libre por inasistencias',
    LIBRE_EVAL: 'Libre por evaluaciones',
    LIBRE_AUS: 'Libre (ausente)'
  };
  const SIT_LIST_PROMO = [SIT.REGULAR, SIT.PROMOCIONA, SIT.LIBRE_INAS, SIT.LIBRE_EVAL, SIT.LIBRE_AUS];
  const SIT_LIST_NOPROMO = [SIT.REGULAR, SIT.LIBRE_INAS, SIT.LIBRE_EVAL, SIT.LIBRE_AUS];

  const SHEET_NAME = 'Notas';
  const HEADERS = ['DNI', 'Alumno', 'Situación', 'Nota promoción', 'Fecha', 'Observaciones', 'Puede promocionar', 'Página', 'id_renglon'];

  // ---------------------------------------------------------------------------
  // Utilidades
  // ---------------------------------------------------------------------------
  function norm(s) {
    return String(s == null ? '' : s)
      .normalize('NFD').replace(/[̀-ͯ]/g, '')
      .toLowerCase().replace(/\s+/g, ' ').trim();
  }
  function digits(s) { return String(s == null ? '' : s).replace(/\D/g, ''); }
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function fmtDate(d) { return pad2(d.getDate()) + '/' + pad2(d.getMonth() + 1) + '/' + d.getFullYear(); }
  function parseDMY(s) {
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(s || '').trim());
    if (!m) return null;
    const d = new Date(+m[3], +m[2] - 1, +m[1]);
    if (d.getDate() !== +m[1] || d.getMonth() !== +m[2] - 1) return null;
    return d;
  }

  /** Valor "plano" de una celda de ExcelJS (resuelve fórmulas, rich text, hipervínculos). */
  function cellValue(v) {
    if (v == null) return null;
    if (v instanceof Date) return v;
    if (typeof v === 'object') {
      if ('result' in v) return cellValue(v.result);
      if (Array.isArray(v.richText)) return v.richText.map(r => r.text).join('');
      if ('text' in v) return cellValue(v.text);
      if ('error' in v) return null;
      return String(v);
    }
    return v;
  }

  /** Excel guarda las fechas en UTC: se arma la fecha local con los componentes UTC. */
  function excelDateToLocal(d) { return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()); }

  /**
   * Interpreta la situación escrita en la planilla.
   * Acepta los valores del desplegable y también los de planillas propias:
   * PROMOCIONA, PROMOCIONA*, REGULAR, LIBRE, LIBRE POR INASISTENCIA, AUSENTE...
   */
  function parseSituacion(v) {
    const s = norm(cellValue(v)).replace(/\*/g, '').trim();
    if (!s) return null;
    if (s.startsWith('promo')) return SIT.PROMOCIONA;
    if (s.startsWith('regular')) return SIT.REGULAR;
    if (s.includes('evaluac')) return SIT.LIBRE_EVAL;
    if (s.includes('ausente')) return SIT.LIBRE_AUS;
    if (s.includes('inasist')) return SIT.LIBRE_INAS;
    if (s.startsWith('libre')) return SIT.LIBRE_INAS; // "LIBRE" a secas = libre por inasistencias
    return undefined; // valor desconocido
  }

  /**
   * Interpreta una nota. Devuelve {value: number|null, warn?: string, error?: string}.
   * Si Excel convirtió "8.5" en la fecha 8-may, se recupera como 8,5 y se avisa.
   */
  function parseNota(v) {
    v = cellValue(v);
    if (v == null || v === '') return { value: null };
    if (v instanceof Date) {
      const d = excelDateToLocal(v);
      const n = parseFloat(d.getDate() + '.' + (d.getMonth() + 1));
      return { value: n, warn: 'la nota estaba como fecha (' + fmtDate(d) + '); se interpretó como ' + String(n).replace('.', ',') };
    }
    const n = typeof v === 'number' ? v : parseFloat(String(v).trim().replace(',', '.'));
    if (isNaN(n)) return { value: null, error: 'nota no numérica: "' + v + '"' };
    return { value: n };
  }

  function parseFecha(v) {
    v = cellValue(v);
    if (v == null || v === '') return { value: null };
    if (v instanceof Date) return { value: fmtDate(excelDateToLocal(v)) };
    if (typeof v === 'number') { // número de serie de Excel
      const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
      return { value: fmtDate(excelDateToLocal(d)) };
    }
    const d = parseDMY(v);
    if (!d) return { value: null, error: 'fecha inválida: "' + v + '" (usar dd/mm/aaaa)' };
    return { value: fmtDate(d) };
  }

  // ---------------------------------------------------------------------------
  // Lectura del SIU
  // ---------------------------------------------------------------------------

  /** Lee los renglones (alumnos) de un documento de la carga de notas. */
  function parseRenglones(doc, pagina) {
    const out = [];
    const q = (id, f) => doc.querySelector('[name="renglones[' + id + '][' + f + ']"]');
    const val = (id, f) => { const e = q(id, f); return e ? String(e.value || '').trim() : null; };
    doc.querySelectorAll('tr.js-renglon-regular[data-renglon]').forEach(tr => {
      const id = tr.getAttribute('data-renglon');
      const nombreEl = tr.querySelector('.nombre');
      const identEl = tr.querySelector('.identificacion');
      if (!nombreEl) return;
      const nombre = (nombreEl.getAttribute('title') || nombreEl.textContent).trim();
      const ident = identEl ? identEl.textContent.trim() : '';
      const promo = !!q(id, 'fecha_promocion');
      out.push({
        id, nombre, ident, dni: digits(ident), promo, pagina: pagina || null,
        actual: {
          fecha_regular: val(id, 'fecha_regular'),
          nota_cursada: val(id, 'nota_cursada'),
          resultado_cursada: val(id, 'resultado_cursada'),
          cond_regularidad: val(id, 'cond_regularidad'),
          observacion_cursada: val(id, 'observacion_cursada'),
          fecha_promocion: val(id, 'fecha_promocion'),
          nota_promocion: val(id, 'nota_promocion'),
          resultado_promocion: val(id, 'resultado_promocion')
        }
      });
    });
    return out;
  }

  /**
   * El SIU arma la página con kernel.renderer.on_arrival({... content: "<html>" ...}).
   * Cuando se baja una página con fetch, la tabla viene dentro de ese JSON.
   */
  function extraerContenidoPagelets(doc) {
    const htmls = [];
    doc.querySelectorAll('script').forEach(s => {
      const t = s.textContent || '';
      if (t.indexOf('on_arrival(') < 0 || t.indexOf('js-renglon-regular') < 0) return;
      const a = t.indexOf('on_arrival(') + 'on_arrival('.length;
      const b = t.lastIndexOf(')');
      try {
        const o = JSON.parse(t.slice(a, b));
        if (o && typeof o.content === 'string') htmls.push(o.content);
      } catch (e) { /* ignorar */ }
    });
    return htmls;
  }

  /** Lee la info de la carga (fechas límite, escalas...) desde el pagelet de renglones. */
  function extraerInfoRenglones(doc) {
    let info = null;
    doc.querySelectorAll('script').forEach(s => {
      const t = s.textContent || '';
      if (info || t.indexOf('on_arrival(') < 0 || t.indexOf('js-renglon-regular') < 0) return;
      try {
        const o = JSON.parse(t.slice(t.indexOf('on_arrival(') + 11, t.lastIndexOf(')')));
        info = o.info || null;
      } catch (e) { /* ignorar */ }
    });
    return info;
  }

  /** Lee los renglones de un HTML bajado con fetch (o del documento vivo). */
  function parseRenglonesDeHtml(html, pagina, DOMParserImpl) {
    const P = DOMParserImpl || root.DOMParser;
    const doc = new P().parseFromString(html, 'text/html');
    let rows = parseRenglones(doc, pagina);
    if (rows.length) return { rows, info: extraerInfoRenglones(doc) };
    for (const c of extraerContenidoPagelets(doc)) {
      const d2 = new P().parseFromString(c, 'text/html');
      rows = rows.concat(parseRenglones(d2, pagina));
    }
    return { rows, info: extraerInfoRenglones(doc) };
  }

  /** Situación actual de un renglón según lo que ya está cargado en el SIU. */
  function situacionActual(r) {
    const a = r.actual;
    if (r.promo && a.resultado_promocion === 'A') return SIT.PROMOCIONA;
    switch (a.cond_regularidad) {
      case '4': return SIT.REGULAR;
      case '102': return SIT.LIBRE_INAS;
      case '101': return SIT.LIBRE_EVAL;
      case '1': return SIT.LIBRE_AUS;
      default: return '';
    }
  }

  // ---------------------------------------------------------------------------
  // Planilla modelo (export)
  // ---------------------------------------------------------------------------
  async function construirPlanilla(ExcelJS, rows, meta) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'SIU Notas Excel';
    wb.created = new Date();
    const ws = wb.addWorksheet(SHEET_NAME, { views: [{ state: 'frozen', ySplit: 1, xSplit: 2 }] });
    ws.columns = [
      { header: HEADERS[0], key: 'dni', width: 13 },
      { header: HEADERS[1], key: 'alumno', width: 38 },
      { header: HEADERS[2], key: 'sit', width: 24 },
      { header: HEADERS[3], key: 'nota', width: 15 },
      { header: HEADERS[4], key: 'fecha', width: 13 },
      { header: HEADERS[5], key: 'obs', width: 32 },
      { header: HEADERS[6], key: 'puede', width: 18 },
      { header: HEADERS[7], key: 'pag', width: 8 },
      { header: HEADERS[8], key: 'id', width: 11, hidden: true }
    ];
    const head = ws.getRow(1);
    head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
    head.alignment = { vertical: 'middle' };
    head.height = 20;

    const listPromo = '"' + SIT_LIST_PROMO.join(',') + '"';
    const listNoPromo = '"' + SIT_LIST_NOPROMO.join(',') + '"';
    const gris = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE7E6E6' } };
    const amarillo = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };

    rows.forEach((r, i) => {
      const nota = r.actual.nota_promocion ? parseFloat(r.actual.nota_promocion) : null;
      const row = ws.addRow({
        dni: r.dni || r.ident,
        alumno: r.nombre,
        sit: situacionActual(r) || null,
        nota: r.promo && !isNaN(nota) ? nota : null,
        fecha: r.actual.fecha_regular || null,
        obs: r.actual.observacion_cursada || null,
        puede: r.promo ? 'Sí' : 'No',
        pag: r.pagina,
        id: r.id
      });
      const n = i + 2;
      ws.getCell('C' + n).dataValidation = {
        type: 'list', allowBlank: true, formulae: [r.promo ? listPromo : listNoPromo],
        showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Situación inválida',
        error: r.promo ? 'Elegí un valor de la lista.' : 'Este alumno no tiene acta de promoción: no puede promocionar.'
      };
      if (r.promo) {
        ws.getCell('D' + n).dataValidation = {
          type: 'decimal', operator: 'between', allowBlank: true, formulae: [4, 10],
          showErrorMessage: true, errorTitle: 'Nota inválida',
          error: 'Para promocionar la nota debe estar entre 4 y 10.'
        };
        ws.getCell('D' + n).numFmt = '0.00';
        ws.getCell('D' + n).fill = amarillo;
        ws.getCell('G' + n).fill = amarillo;
      } else {
        ws.getCell('D' + n).fill = gris;
        ws.getCell('D' + n).dataValidation = {
          type: 'textLength', operator: 'equal', allowBlank: true, formulae: [0],
          showErrorMessage: true, errorTitle: 'Sin acta de promoción',
          error: 'Este alumno no tiene acta de promoción.'
        };
      }
      ws.getCell('E' + n).numFmt = '@';
      ws.getCell('E' + n).dataValidation = {
        type: 'custom', allowBlank: true,
        formulae: ['AND(LEN(E' + n + ')=10,MID(E' + n + ',3,1)="/",MID(E' + n + ',6,1)="/")'],
        showErrorMessage: true, errorTitle: 'Fecha', error: 'Usar el formato dd/mm/aaaa (o dejar vacío para usar la fecha del panel).'
      };
      ws.getCell('F' + n).dataValidation = {
        type: 'textLength', operator: 'lessThanOrEqual', allowBlank: true, formulae: [100],
        showErrorMessage: true, errorTitle: 'Observaciones', error: 'Máximo 100 caracteres.'
      };
      ['A', 'B', 'G', 'H'].forEach(c => { ws.getCell(c + n).font = { color: { argb: 'FF595959' } }; });
    });
    ws.autoFilter = { from: 'A1', to: 'H' + (rows.length + 1) };

    // Hoja de instrucciones
    const wi = wb.addWorksheet('Instrucciones');
    wi.getColumn(1).width = 110;
    const lineas = [
      ['Planilla modelo – ' + (meta && meta.comision ? meta.comision : 'Carga de notas de cursada'), true],
      ['Generada: ' + fmtDate(new Date()) + (meta && meta.fechaFin ? '   ·   Fecha límite de carga en el SIU: ' + meta.fechaFin : ''), false],
      ['', false],
      ['Cómo completarla', true],
      ['• Situación: elegí del desplegable. Si la dejás vacía, ese alumno no se toca en el SIU.', false],
      ['• Promociona: solo aparece para alumnos con acta de promoción (columna "Puede promocionar" = Sí). Requiere nota entre 4 y 10.', false],
      ['• Regular: cursada R · Aprobado · Regular. La fila de promoción (si existe) queda vacía.', false],
      ['• Libre por inasistencias / por evaluaciones: cursada L · Reprobado · condición elegida.', false],
      ['• Libre (ausente): resultado Ausente, condición Libre, sin nota.', false],
      ['• Fecha: dd/mm/aaaa. Si queda vacía se usa la fecha elegida en el panel de la extensión.', false],
      ['• Observaciones: opcional, hasta 100 caracteres. Si queda vacía no se modifica lo que ya haya.', false],
      ['', false],
      ['No cambies DNI, Alumno ni la columna oculta id_renglon: se usan para encontrar al alumno.', true],
      ['También se puede importar una planilla propia que tenga columnas DNI/Usuario, Apellido, Nombre, Situación y Nota.', false]
    ];
    lineas.forEach(([t, b]) => { const r = wi.addRow([t]); if (b) r.font = { bold: true }; });

    return wb.xlsx.writeBuffer();
  }

  // ---------------------------------------------------------------------------
  // Lectura de la planilla (import)
  // ---------------------------------------------------------------------------
  const COLS = {
    id: h => h === 'id_renglon' || h === 'id renglon',
    dni: h => /^(dni|documento|nro\.? ?doc|usuario|identificacion)/.test(h),
    alumno: h => /^(alumno|apellido y nombre|nombre y apellido|estudiante)/.test(h),
    apellido: h => /^apellido/.test(h) && !/nombre/.test(h),
    nombre: h => /^nombres?$/.test(h),
    sit: h => /^(situacion|condicion|estado)/.test(h),
    notaPromo: h => /nota.*promo/.test(h),
    notaFinal: h => /nota.*final/.test(h),
    nota: h => /^nota/.test(h),
    fecha: h => /^fecha/.test(h),
    obs: h => /^observ/.test(h)
  };

  async function leerPlanilla(ExcelJS, buffer) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    const ws = wb.getWorksheet(SHEET_NAME) || wb.worksheets[0];
    if (!ws) throw new Error('La planilla no tiene hojas.');

    // Buscar la fila de encabezados en las primeras 10 filas
    let headRow = 0, map = null;
    for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
      const m = {};
      ws.getRow(r).eachCell({ includeEmpty: false }, (cell, c) => {
        const h = norm(cellValue(cell.value));
        for (const k of Object.keys(COLS)) if (!(k in m) && COLS[k](h)) { m[k] = c; break; }
      });
      if ('sit' in m && ('dni' in m || 'alumno' in m || 'apellido' in m || 'id' in m)) { headRow = r; map = m; break; }
    }
    if (!map) throw new Error('No encontré los encabezados. Se necesita una columna "Situación" y alguna de "DNI", "Usuario", "Alumno" o "Apellido".');
    const notaCol = map.notaPromo || map.notaFinal || map.nota;

    const items = [];
    for (let r = headRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const g = c => (c ? cellValue(row.getCell(c).value) : null);
      const it = {
        fila: r,
        id: g(map.id) != null ? String(g(map.id)).trim() : '',
        dni: g(map.dni) != null ? String(g(map.dni)).trim() : '',
        alumno: g(map.alumno) != null ? String(g(map.alumno)).trim() : '',
        apellido: g(map.apellido) != null ? String(g(map.apellido)).trim() : '',
        nombre: g(map.nombre) != null ? String(g(map.nombre)).trim() : '',
        sitRaw: g(map.sit),
        notaRaw: notaCol ? row.getCell(notaCol).value : null,
        fechaRaw: map.fecha ? row.getCell(map.fecha).value : null,
        obs: g(map.obs) != null ? String(g(map.obs)) : ''
      };
      if (!it.id && !it.dni && !it.alumno && !it.apellido && it.sitRaw == null) continue;
      items.push(it);
    }
    return { items, hoja: ws.name, columnas: Object.keys(map) };
  }

  // ---------------------------------------------------------------------------
  // Cruce planilla ↔ SIU y plan de carga
  // ---------------------------------------------------------------------------
  function splitNombre(s) {
    const p = String(s || '').split(',');
    return { ape: norm(p[0]), nom: norm(p.slice(1).join(' ')) };
  }

  function emparejar(items, rows) {
    const porId = new Map(rows.map(r => [String(r.id), r]));
    const porDni = new Map();
    rows.forEach(r => { if (r.dni) porDni.set(r.dni, r); });
    const usados = new Set();
    const pares = [], sinMatch = [];

    for (const it of items) {
      let r = null, como = '';
      if (it.id && porId.has(it.id)) { r = porId.get(it.id); como = 'id'; }
      if (!r && digits(it.dni) && porDni.has(digits(it.dni))) { r = porDni.get(digits(it.dni)); como = 'DNI'; }
      if (!r) {
        let ape, nom;
        if (it.apellido) { ape = norm(it.apellido); nom = norm(it.nombre); }
        else { const s = splitNombre(it.alumno); ape = s.ape; nom = s.nom; }
        if (ape) {
          let cand = rows.filter(x => !usados.has(x.id) && splitNombre(x.nombre).ape === ape);
          if (cand.length > 1 && nom) {
            const toks = nom.split(' ').filter(t => t.length > 1);
            const c2 = cand.filter(x => { const xn = splitNombre(x.nombre).nom; return toks.some(t => xn.split(' ').includes(t)); });
            if (c2.length) cand = c2;
          }
          if (cand.length === 1) { r = cand[0]; como = 'apellido'; }
          else if (cand.length > 1) { sinMatch.push({ it, motivo: 'varios alumnos con ese apellido' }); continue; }
        }
      }
      if (!r) { sinMatch.push({ it, motivo: 'no está en la comisión' }); continue; }
      if (usados.has(r.id)) { sinMatch.push({ it, motivo: 'alumno repetido en la planilla (' + r.nombre + ')' }); continue; }
      usados.add(r.id);
      pares.push({ it, r, como });
    }
    const sinPlanilla = rows.filter(r => !usados.has(r.id));
    return { pares, sinMatch, sinPlanilla };
  }

  /**
   * Arma el plan de carga. opts.fechaDefecto (dd/mm/aaaa), opts.fechaInicio/fechaFin (dd/mm/aaaa).
   * Cada entrada: {id, nombre, pagina, sit, nota, fecha, obs, avisos[]}
   */
  function armarPlan(match, opts) {
    const plan = [], errores = [], avisos = [];
    const fi = opts && opts.fechaInicio ? parseDMY(opts.fechaInicio) : null;
    const ff = opts && opts.fechaFin ? parseDMY(opts.fechaFin) : null;
    for (const { it, r, como } of match.pares) {
      const quien = r.nombre + ' (fila ' + it.fila + ')';
      if (como === 'apellido') avisos.push(quien + ': emparejado por apellido');
      let sit = parseSituacion(it.sitRaw);
      if (sit === null) continue; // vacío: no tocar
      if (sit === undefined) { errores.push(quien + ': situación desconocida "' + cellValue(it.sitRaw) + '"'); continue; }

      const f = parseFecha(it.fechaRaw);
      if (f.error) { errores.push(quien + ': ' + f.error); continue; }
      const fecha = f.value || (opts && opts.fechaDefecto);
      const fd = parseDMY(fecha);
      if (!fd) { errores.push(quien + ': falta la fecha'); continue; }
      if ((fi && fd < fi) || (ff && fd > ff)) { errores.push(quien + ': la fecha ' + fecha + ' está fuera del período de carga (' + opts.fechaInicio + ' a ' + opts.fechaFin + ')'); continue; }

      let nota = null;
      if (sit === SIT.PROMOCIONA) {
        if (!r.promo) {
          avisos.push(quien + ': figura como Promociona pero no tiene acta de promoción → se carga Regular');
          sit = SIT.REGULAR;
        } else {
          const n = parseNota(it.notaRaw);
          if (n.error) { errores.push(quien + ': ' + n.error); continue; }
          if (n.value == null) { errores.push(quien + ': Promociona sin nota'); continue; }
          if (n.value < 4 || n.value > 10) { errores.push(quien + ': nota de promoción ' + n.value + ' fuera de 4–10'); continue; }
          if (n.warn) avisos.push(quien + ': ' + n.warn);
          nota = n.value.toFixed(2);
        }
      }
      const obs = String(it.obs || '').trim();
      if (obs.length > 100) { errores.push(quien + ': observación de más de 100 caracteres'); continue; }
      plan.push({ id: r.id, nombre: r.nombre, pagina: r.pagina, promo: r.promo, sit, nota, fecha, obs });
    }
    return { plan, errores, avisos };
  }

  function resumenPlan(plan) {
    const c = {};
    plan.forEach(p => { c[p.sit] = (c[p.sit] || 0) + 1; });
    return c;
  }

  root.SNX = {
    SIT, SIT_LIST_PROMO, SIT_LIST_NOPROMO, SHEET_NAME, HEADERS,
    norm, digits, fmtDate, parseDMY, cellValue,
    parseSituacion, parseNota, parseFecha,
    parseRenglones, parseRenglonesDeHtml, extraerInfoRenglones, situacionActual,
    construirPlanilla, leerPlanilla, emparejar, armarPlan, resumenPlan
  };
})(typeof window !== 'undefined' ? window : globalThis);
