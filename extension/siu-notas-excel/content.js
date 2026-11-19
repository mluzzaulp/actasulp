/*
 * SIU Notas Excel – panel flotante en la carga de notas de cursada (mundo aislado).
 * Exporta la planilla modelo, importa un Excel y recorre las páginas guardando.
 */
(function () {
  'use strict';
  if (window.__snxContent) return;
  window.__snxContent = true;

  const SNX = window.SNX;
  const RUN_KEY = 'snx.run';
  const $ = (sel, ctx) => (ctx || document).querySelector(sel);

  // ---------------------------------------------------------------------------
  // Puente con page-bridge.js (mundo MAIN)
  // ---------------------------------------------------------------------------
  let ridSeq = 0;
  const pendientes = new Map();
  document.addEventListener('snx:res', ev => {
    let m; try { m = JSON.parse(ev.detail); } catch (e) { return; }
    const cb = pendientes.get(m.rid);
    if (cb) { pendientes.delete(m.rid); cb(m.res); }
  });
  function bridge(cmd, payload, timeout) {
    return new Promise((resolve, reject) => {
      const rid = (++ridSeq) + '-' + Date.now();
      const t = setTimeout(() => { pendientes.delete(rid); reject(new Error('La página no respondió (' + cmd + ').')); }, timeout || 75000);
      pendientes.set(rid, r => { clearTimeout(t); resolve(r); });
      document.dispatchEvent(new CustomEvent('snx:req', { detail: JSON.stringify({ rid, cmd, payload: payload || {} }) }));
    });
  }
  const esperar = ms => new Promise(r => setTimeout(r, ms));

  // ---------------------------------------------------------------------------
  // Datos de la página del SIU
  // ---------------------------------------------------------------------------
  function esCargaNotas() { return !!$('form.form-renglones') && !!$('tr.js-renglon-regular'); }

  function baseUrl() {
    const a = Array.from(document.querySelectorAll('.pagination a.pager_link'))
      .map(x => x.getAttribute('href') || '').find(h => /\/\d+\/?$/.test(h));
    if (a) return new URL(a, location.href).href.replace(/\/\d+\/?$/, '');
    return location.href.split('#')[0].replace(/\/\d+\/?$/, '');
  }
  function cantPaginas() {
    let max = 1;
    document.querySelectorAll('.pagination a.pager_link').forEach(a => {
      const n = parseInt(a.textContent.trim(), 10);
      if (!isNaN(n) && n > max) max = n;
    });
    return max;
  }
  function paginaActual() {
    const a = $('.pagination li.active a');
    const n = a ? parseInt(a.textContent.trim(), 10) : NaN;
    if (!isNaN(n)) return n;
    const m = /\/(\d+)\/?$/.exec(location.pathname);
    return m ? +m[1] : 1;
  }
  function infoCarga() { return SNX.extraerInfoRenglones(document) || {}; }
  function nombreComision() {
    const lineas = (document.body.innerText || '').split('\n').map(s => s.trim());
    return lineas.find(l => /\(.+\)\s+-\s+/.test(l) && l.length < 160) || 'comision';
  }
  function hoyDMY() { return SNX.fmtDate(new Date()); }
  function isoToDMY(iso) { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); return m ? m[3] + '/' + m[2] + '/' + m[1] : null; }
  function dmyToIso(d) { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d || ''); return m ? m[3] + '-' + m[2] + '-' + m[1] : ''; }

  /** Lee todos los alumnos de todas las páginas (la actual del DOM, el resto con fetch). */
  async function leerComision(progreso) {
    const base = baseUrl();
    const total = cantPaginas();
    const actual = paginaActual();
    let rows = [];
    for (let p = 1; p <= total; p++) {
      progreso && progreso('Leyendo página ' + p + ' de ' + total + '…');
      if (p === actual) { rows = rows.concat(SNX.parseRenglones(document, p)); continue; }
      const resp = await fetch(base + '/' + p, { credentials: 'same-origin' });
      if (!resp.ok) throw new Error('No pude leer la página ' + p + ' (HTTP ' + resp.status + ').');
      const html = await resp.text();
      const r = SNX.parseRenglonesDeHtml(html, p);
      if (!r.rows.length) throw new Error('La página ' + p + ' no trajo alumnos (¿se venció la sesión?).');
      rows = rows.concat(r.rows);
    }
    return { rows, base, total };
  }

  // ---------------------------------------------------------------------------
  // Panel
  // ---------------------------------------------------------------------------
  let panel = null;
  let estado = { comision: null, plan: null, analisis: null };

  function el(tag, attrs, ...hijos) {
    const e = document.createElement(tag);
    Object.entries(attrs || {}).forEach(([k, v]) => {
      if (v == null) return;
      if (k === 'class') e.className = v;
      else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
      else e.setAttribute(k, v);
    });
    hijos.flat().forEach(h => { if (h != null) e.append(h.nodeType ? h : document.createTextNode(String(h))); });
    return e;
  }

  function montar() {
    if (panel) { panel.style.display = ''; return; }
    const info = infoCarga();
    const ff = info.fecha_fin && SNX.parseDMY(info.fecha_fin);
    let def = new Date();
    if (ff && def > ff) def = ff;

    panel = el('div', { id: 'snx-panel' },
      el('div', { class: 'snx-head' },
        el('span', { class: 'snx-title' }, 'Notas desde Excel'),
        el('a', { class: 'snx-help', href: chrome.runtime.getURL('docs.html'), target: '_blank', title: 'Cómo funciona' }, '?'),
        el('button', { class: 'snx-min', title: 'Minimizar', onclick: () => panel.classList.toggle('snx-collapsed') }, '–')
      ),
      el('div', { class: 'snx-body' },
        el('div', { class: 'snx-row' },
          el('label', { for: 'snx-fecha' }, 'Fecha por defecto'),
          el('input', { id: 'snx-fecha', type: 'date', value: dmyToIso(SNX.fmtDate(def)) })
        ),
        info.fecha_inicio ? el('div', { class: 'snx-note' }, 'Período de carga del SIU: ' + info.fecha_inicio + ' al ' + info.fecha_fin) : null,
        el('div', { class: 'snx-actions' },
          el('button', { class: 'snx-btn', id: 'snx-export', onclick: exportar }, 'Exportar planilla modelo'),
          el('button', { class: 'snx-btn snx-primary', id: 'snx-import', onclick: () => $('#snx-file').click() }, 'Importar Excel…'),
          el('input', { id: 'snx-file', type: 'file', accept: '.xlsx', style: 'display:none', onchange: importar })
        ),
        el('div', { id: 'snx-resultado' }),
        el('div', { id: 'snx-log' })
      )
    );
    document.body.appendChild(panel);
  }

  function desmontar() { if (panel) panel.style.display = 'none'; }

  function log(msg, tipo) {
    const box = $('#snx-log');
    if (!box) return;
    const línea = el('div', { class: 'snx-l ' + (tipo || '') }, msg);
    box.appendChild(línea);
    box.scrollTop = box.scrollHeight;
  }
  function limpiarLog() { const b = $('#snx-log'); if (b) b.textContent = ''; }
  function ocupado(si) { panel && panel.querySelectorAll('button.snx-btn').forEach(b => { b.disabled = si; }); }

  function lista(titulo, items, clase) {
    if (!items.length) return null;
    return el('details', { class: 'snx-det ' + (clase || '') },
      el('summary', {}, titulo + ' (' + items.length + ')'),
      el('ul', {}, items.map(t => el('li', {}, t)))
    );
  }

  // ---------------------------------------------------------------------------
  // Exportar
  // ---------------------------------------------------------------------------
  async function exportar() {
    limpiarLog(); ocupado(true);
    try {
      const { rows } = await leerComision(m => log(m));
      const info = infoCarga();
      const comision = nombreComision();
      log('Armando planilla con ' + rows.length + ' alumnos…');
      const buf = await SNX.construirPlanilla(window.ExcelJS, rows, { comision, fechaFin: info.fecha_fin });
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const nombre = 'Notas_' + comision.replace(/[^\w\-áéíóúñÁÉÍÓÚÑ ]+/g, '').replace(/\s+/g, '_').slice(0, 60) + '_' + dmyToIso(hoyDMY()) + '.xlsx';
      const a = el('a', { href: URL.createObjectURL(blob), download: nombre });
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 10000);
      log('Listo: ' + nombre + ' (' + rows.length + ' alumnos, ' + rows.filter(r => r.promo).length + ' con acta de promoción).', 'ok');
    } catch (e) {
      log('Error: ' + e.message, 'err');
    } finally { ocupado(false); }
  }

  // ---------------------------------------------------------------------------
  // Importar y analizar
  // ---------------------------------------------------------------------------
  async function importar(ev) {
    const file = ev.target.files && ev.target.files[0];
    ev.target.value = '';
    if (!file) return;
    limpiarLog(); ocupado(true);
    const res = $('#snx-resultado'); res.textContent = '';
    try {
      if (!/\.xlsx$/i.test(file.name)) throw new Error('Solo se aceptan archivos .xlsx (si es .xls, guardalo como .xlsx desde Excel).');
      log('Leyendo ' + file.name + '…');
      const hoja = await SNX.leerPlanilla(window.ExcelJS, await file.arrayBuffer());
      log('Hoja "' + hoja.hoja + '": ' + hoja.items.length + ' filas. Columnas: ' + hoja.columnas.join(', '));
      const com = await leerComision(m => log(m));
      const match = SNX.emparejar(hoja.items, com.rows);
      const info = infoCarga();
      const fechaDef = isoToDMY($('#snx-fecha').value) || hoyDMY();
      const r = SNX.armarPlan(match, { fechaDefecto: fechaDef, fechaInicio: info.fecha_inicio, fechaFin: info.fecha_fin });
      estado = { comision: com, plan: r.plan, analisis: { match, ...r } };
      mostrarAnalisis();
      log('Análisis listo. Revisá el resumen antes de guardar.', 'ok');
    } catch (e) {
      log('Error: ' + e.message, 'err');
    } finally { ocupado(false); }
  }

  function mostrarAnalisis() {
    const res = $('#snx-resultado');
    res.textContent = '';
    const { plan, analisis } = estado;
    const c = SNX.resumenPlan(plan);
    const paginas = Array.from(new Set(plan.map(p => p.pagina))).sort((a, b) => a - b);
    const actual = paginaActual();
    const enEsta = plan.filter(p => p.pagina === actual).length;

    res.append(
      el('div', { class: 'snx-sum' },
        el('b', {}, plan.length + ' alumnos para cargar'), ' en ' + paginas.length + ' página(s)',
        el('ul', {}, Object.entries(c).map(([k, v]) => el('li', {}, k + ': ' + v)))
      ),
      lista('Errores (no se cargan)', analisis.errores, 'snx-err'),
      lista('Avisos', analisis.avisos, 'snx-warn'),
      lista('Filas de la planilla sin alumno', analisis.match.sinMatch.map(x => 'Fila ' + x.it.fila + ' ' + (x.it.alumno || (x.it.apellido + ' ' + x.it.nombre) || x.it.dni) + ': ' + x.motivo), 'snx-warn'),
      lista('Alumnos del SIU que no están en la planilla', analisis.match.sinPlanilla.map(r => r.nombre + ' — ' + r.ident), ''),
      el('div', { class: 'snx-actions' },
        el('button', { class: 'snx-btn', disabled: enEsta ? null : 'disabled', onclick: completarEstaPagina, title: 'Completa la página actual sin guardar, para revisar' },
          'Completar esta página (' + enEsta + ')'),
        el('button', { class: 'snx-btn snx-primary', onclick: confirmarGuardarTodo, disabled: plan.length ? null : 'disabled' }, 'Guardar en todas las páginas')
      ),
      el('div', { id: 'snx-confirm' })
    );
  }

  async function completarEstaPagina() {
    const actual = paginaActual();
    const items = estado.plan.filter(p => p.pagina === actual);
    ocupado(true);
    try {
      const r = await bridge('aplicar', { items });
      reportarAplicacion(r, actual);
      if (!r.errores.length) log('Página ' + actual + ' completada. Revisala y apretá "Guardar" del SIU (o usá "Guardar en todas las páginas").', 'ok');
    } catch (e) { log('Error: ' + e.message, 'err'); } finally { ocupado(false); }
  }

  function nombrePorId(id) {
    const r = estado.comision && estado.comision.rows.find(x => x.id === String(id));
    return r ? r.nombre : ('renglón ' + id);
  }
  function reportarAplicacion(r, pagina) {
    r.problemas.forEach(p => log('Pág. ' + pagina + ' – ' + nombrePorId(p.id) + ': ' + p.msg, 'err'));
    r.noEncontrados.forEach(id => log('Pág. ' + pagina + ' – no encontré en pantalla a ' + nombrePorId(id), 'warn'));
    r.errores.forEach(e => log('Pág. ' + pagina + ' – ' + nombrePorId(e.id) + ': ' + e.msg + (e.campo ? ' [' + e.campo.replace(/^.*\]\[|\]$/g, '') + ']' : ''), 'err'));
  }

  function confirmarGuardarTodo() {
    const box = $('#snx-confirm');
    const paginas = Array.from(new Set(estado.plan.map(p => p.pagina))).sort((a, b) => a - b);
    box.textContent = '';
    box.append(el('div', { class: 'snx-confirm' },
      '¿Guardar ' + estado.plan.length + ' alumnos en las páginas ' + paginas.join(', ') + '? Se pisa lo que haya cargado para esos alumnos.',
      el('div', { class: 'snx-actions' },
        el('button', { class: 'snx-btn snx-primary', onclick: () => { box.textContent = ''; iniciarCorrida(); } }, 'Sí, guardar'),
        el('button', { class: 'snx-btn', onclick: () => { box.textContent = ''; } }, 'Cancelar')
      )
    ));
  }

  // ---------------------------------------------------------------------------
  // Corrida en varias páginas (sobrevive a la navegación con sessionStorage)
  // ---------------------------------------------------------------------------
  function leerRun() { try { return JSON.parse(sessionStorage.getItem(RUN_KEY) || 'null'); } catch (e) { return null; } }
  function guardarRun(r) { if (r) sessionStorage.setItem(RUN_KEY, JSON.stringify(r)); else sessionStorage.removeItem(RUN_KEY); }

  function iniciarCorrida() {
    const paginas = Array.from(new Set(estado.plan.map(p => p.pagina))).sort((a, b) => a - b);
    const nombres = {};
    estado.comision.rows.forEach(r => { nombres[r.id] = r.nombre; });
    guardarRun({ base: baseUrl(), paginas, idx: 0, plan: estado.plan, nombres, log: [], inicio: Date.now() });
    continuarCorrida();
  }

  function logRun(run, msg, tipo) { run.log.push([msg, tipo || '']); guardarRun(run); log(msg, tipo); }

  async function continuarCorrida() {
    let run = leerRun();
    if (!run) return;
    if (baseUrl() !== run.base) return; // otra comisión: no tocar
    limpiarLog();
    run.log.forEach(([m, t]) => log(m, t));
    ocupado(true);
    const nombre = id => run.nombres[id] || ('renglón ' + id);
    try {
      while (run.idx < run.paginas.length) {
        const p = run.paginas[run.idx];
        if (paginaActual() !== p) {
          logRun(run, 'Yendo a la página ' + p + '…');
          location.href = run.base + '/' + p;
          return; // al cargar la página se retoma
        }
        // esperar a que la tabla y el puente estén listos
        for (let i = 0; i < 40 && !esCargaNotas(); i++) await esperar(250);
        await bridge('ping', {}, 10000);
        const items = run.plan.filter(x => x.pagina === p);
        const r = await bridge('aplicar', { items });
        r.problemas.forEach(x => logRun(run, 'Pág. ' + p + ' – ' + nombre(x.id) + ': ' + x.msg, 'err'));
        r.noEncontrados.forEach(id => logRun(run, 'Pág. ' + p + ' – no encontré a ' + nombre(id), 'warn'));
        if (r.errores.length) {
          r.errores.forEach(e => logRun(run, 'Pág. ' + p + ' – ' + nombre(e.id) + ': ' + e.msg, 'err'));
          logRun(run, 'Me detengo en la página ' + p + ' sin guardar: corregí los errores marcados en rojo.', 'err');
          guardarRun(null);
          return;
        }
        const g = await bridge('guardar');
        if (g.sinCambios) logRun(run, 'Página ' + p + ': ya estaba igual, nada para guardar.', 'ok');
        else if (!g.ok) {
          (g.erroresRenglon || []).forEach(e => logRun(run, 'Pág. ' + p + ' – ' + nombre(e.id) + ': ' + e.msg, 'err'));
          logRun(run, 'Página ' + p + ': el SIU no guardó todo. ' + (g.msg || 'Revisá los renglones marcados.'), 'err');
          guardarRun(null);
          return;
        } else {
          // verificación: lo que quedó en pantalla tras guardar
          const ahora = SNX.parseRenglones(document, p);
          const mal = items.filter(it => {
            const r2 = ahora.find(x => x.id === it.id);
            if (!r2) return false;
            const sit = SNX.situacionActual(r2);
            return r2.actual.fecha_regular !== it.fecha || sit !== it.sit ||
              (it.sit === 'Promociona' && parseFloat(r2.actual.nota_promocion) !== parseFloat(it.nota));
          });
          mal.forEach(it => logRun(run, 'Pág. ' + p + ' – ' + nombre(it.id) + ': después de guardar no coincide con la planilla, revisalo.', 'warn'));
          logRun(run, 'Página ' + p + ' guardada (' + items.length + ' alumnos).', 'ok');
        }
        run.idx++;
        guardarRun(run);
      }
      logRun(run, 'Terminado: ' + run.plan.length + ' alumnos en ' + run.paginas.length + ' página(s).', 'ok');
      guardarRun(null);
    } catch (e) {
      logRun(run, 'Error: ' + e.message + ' — me detengo.', 'err');
      guardarRun(null);
    } finally { ocupado(false); }
  }

  // ---------------------------------------------------------------------------
  // Arranque: el SIU navega por ajax, así que se revisa periódicamente
  // ---------------------------------------------------------------------------
  let retomado = false;
  setInterval(() => {
    if (esCargaNotas()) {
      montar();
      if (!retomado && leerRun()) { retomado = true; continuarCorrida(); }
    } else {
      desmontar();
    }
  }, 800);
})();
