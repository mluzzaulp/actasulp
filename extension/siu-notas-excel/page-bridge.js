/*
 * SIU Notas Excel – puente en el contexto de la página (world: MAIN).
 * Completa los campos usando jQuery de la página para que se ejecuten las
 * validaciones propias del SIU (pagelet_renglones.js) y aprieta "Guardar".
 * Se comunica con content.js por CustomEvent con JSON en texto.
 */
(function () {
  'use strict';
  if (window.__snxBridge) return;
  window.__snxBridge = true;

  function E(id, f) { return document.querySelector('[name="renglones[' + id + '][' + f + ']"]'); }

  /** Asigna un valor y dispara los eventos que escucha el SIU. */
  function S(id, f, v) {
    var e = E(id, f);
    if (!e) return false;
    e.value = v;
    var $ = window.jQuery;
    if ($) {
      var $e = $(e);
      if (e.tagName === 'SELECT') $e.trigger('change');
      else $e.trigger('keyup').trigger('blur').trigger('focusout').trigger('change');
    } else {
      e.dispatchEvent(new Event('input', { bubbles: true }));
      e.dispatchEvent(new Event('change', { bubbles: true }));
      e.dispatchEvent(new Event('blur', { bubbles: true }));
    }
    return true;
  }

  function normTxt(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim(); }

  /** Código de la condición buscando la opción por su texto (Regular, Libre por inasistencias, ...). */
  function codigoCondicion(id, texto) {
    var sel = E(id, 'cond_regularidad');
    if (!sel) return null;
    var t = normTxt(texto);
    for (var i = 0; i < sel.options.length; i++) if (normTxt(sel.options[i].text) === t) return sel.options[i].value;
    return null;
  }

  var CURSADA = {
    'Regular':                  { nota: 'R', res: 'A', cond: 'Regular' },
    'Promociona':               { nota: 'R', res: 'A', cond: 'Regular' },
    'Libre por inasistencias':  { nota: 'L', res: 'R', cond: 'Libre por inasistencias' },
    'Libre por evaluaciones':   { nota: 'L', res: 'R', cond: 'Libre por evaluaciones' },
    'Libre (ausente)':          { nota: '',  res: 'U', cond: 'Libre' }
  };

  function aplicar(items) {
    var hechos = [], noEncontrados = [], problemas = [];
    items.forEach(function (p) {
      var id = p.id;
      if (!E(id, 'fecha_regular')) { noEncontrados.push(id); return; }
      var c = CURSADA[p.sit];
      if (!c) { problemas.push({ id: id, msg: 'situación desconocida ' + p.sit }); return; }
      var cond = codigoCondicion(id, c.cond);
      if (cond == null) { problemas.push({ id: id, msg: 'no existe la condición "' + c.cond + '" en el SIU' }); return; }

      // Acta de cursada
      S(id, 'fecha_regular', p.fecha);
      S(id, 'nota_cursada', c.nota);
      S(id, 'resultado_cursada', c.res);
      S(id, 'cond_regularidad', cond);
      if (p.obs) S(id, 'observacion_cursada', p.obs);

      // Acta de promoción (si el alumno la tiene)
      if (E(id, 'fecha_promocion')) {
        if (p.sit === 'Promociona') {
          S(id, 'fecha_promocion', p.fecha);
          S(id, 'nota_promocion', p.nota);
          S(id, 'resultado_promocion', 'A');
        } else {
          // La nota de promoción es obligatoria con "No Promocionado": se deja la fila vacía.
          S(id, 'resultado_promocion', '');
          S(id, 'nota_promocion', '');
          S(id, 'fecha_promocion', '');
        }
      }
      hechos.push(id);
    });

    var errores = [];
    document.querySelectorAll('.form-renglones .error').forEach(function (el) {
      var tr = el.closest('tr');
      errores.push({ id: tr ? tr.getAttribute('data-renglon') : null, campo: el.name || '', msg: el.getAttribute('data-original-title') || 'error' });
    });
    var btn = document.getElementById('js-btn-guardar');
    return { hechos: hechos, noEncontrados: noEncontrados, problemas: problemas, errores: errores, hayCambios: !!(btn && !btn.disabled) };
  }

  function esperar(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  /** Aprieta Guardar y espera a que el SIU reemplace la tabla con la respuesta. */
  async function guardar() {
    var btn = document.getElementById('js-btn-guardar');
    if (!btn) return { ok: false, msg: 'No encontré el botón Guardar' };
    if (btn.disabled) return { ok: true, sinCambios: true };
    if (document.querySelector('.form-renglones .error')) return { ok: false, msg: 'Hay campos con error; el SIU no deja guardar' };
    btn.click();
    var t0 = Date.now();
    while (Date.now() - t0 < 60000) {
      await esperar(400);
      var nuevo = document.getElementById('js-btn-guardar');
      var modal = document.querySelector('.modal.in, .modal[style*="display: block"]');
      if (modal && /error/i.test(modal.className + modal.textContent)) {
        return { ok: false, msg: 'El SIU respondió con error: ' + modal.textContent.replace(/\s+/g, ' ').trim().slice(0, 300) };
      }
      var reemplazado = nuevo && nuevo !== btn;
      var quietoYGuardado = nuevo && nuevo === btn && btn.disabled && window.sessionStorage.hay_cambios === 'false' && Date.now() - t0 > 1500;
      if (reemplazado || quietoYGuardado) {
        var errs = [];
        document.querySelectorAll('.error-renglon').forEach(function (el) {
          var tr = el.closest('tr');
          errs.push({ id: tr ? tr.getAttribute('data-renglon') : null, msg: el.getAttribute('data-original-title') || el.getAttribute('title') || el.textContent.trim() });
        });
        return { ok: errs.length === 0, erroresRenglon: errs };
      }
    }
    return { ok: false, msg: 'El guardado tardó más de 60 s. Revisá la página antes de seguir.' };
  }

  document.addEventListener('snx:req', async function (ev) {
    var req;
    try { req = JSON.parse(ev.detail); } catch (e) { return; }
    var res;
    try {
      if (req.cmd === 'ping') res = { ok: true, jquery: !!window.jQuery };
      else if (req.cmd === 'aplicar') res = aplicar(req.payload.items || []);
      else if (req.cmd === 'guardar') res = await guardar();
      else res = { ok: false, msg: 'comando desconocido' };
    } catch (e) {
      res = { ok: false, msg: String(e && e.message || e) };
    }
    document.dispatchEvent(new CustomEvent('snx:res', { detail: JSON.stringify({ rid: req.rid, res: res }) }));
  });
})();
