(function () {
  'use strict';
  var DATA = JSON.parse(document.getElementById('fnlist').textContent);
  var LIST = DATA.funciones, KEY = 'catalogo-funcionalidades-' + DATA.app + '-v1';
  var LBL = { queda: 'Se queda', depreca: 'Se depreca', nose: 'No lo sé' };
  var COD = { queda: 'se_queda', depreca: 'se_depreca', nose: 'no_lo_se' };
  var st = { nombre: '', resp: {} };
  try {
    var o = JSON.parse(localStorage.getItem(KEY) || 'null');
    if (o && typeof o === 'object') { st.nombre = String(o.nombre || ''); st.resp = o.resp && typeof o.resp === 'object' ? o.resp : {}; }
  } catch (e) { /* storage unavailable: answers live only in this page */ }
  var $ = function (id) { return document.getElementById(id); };
  var all = function (sel, root) { return [].slice.call((root || document).querySelectorAll(sel)); };
  var cards = all('article.fn'), nombre = $('nombre'), msg = $('msg');
  var plain = function (s) { return s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase(); };
  var decision = function (id) { return (st.resp[id] && st.resp[id].d) || ''; };
  function save() { try { localStorage.setItem(KEY, JSON.stringify(st)); } catch (e) { /* see above */ } }
  function paint(c) {
    var r = st.resp[c.dataset.id] || {}, d = r.d || '';
    if (d) { c.dataset.state = d; } else { c.removeAttribute('data-state'); }
    c.querySelector('[data-badge]').textContent = d ? LBL[d] : 'Pendiente';
    c.querySelector('.print-dec').textContent = 'Decisión: ' + (d ? LBL[d] : 'sin responder') + (r.c ? ' · Comentario: ' + r.c : '');
  }
  function filter() {
    var es = $('estado').value, ar = $('area').value, tx = plain($('bus').value.trim()), vis = 0;
    cards.forEach(function (c) {
      var d = decision(c.dataset.id), ok = es === 'pend' ? !d : es === 'resp' ? !!d : es === 'todas' || d === es;
      if (ok && ar) { ok = c.dataset.area === ar; }
      if (ok && tx) { ok = c.dataset.find.indexOf(tx) > -1; }
      c.classList.toggle('hidden', !ok);
      if (ok) { vis++; }
    });
    all('section.area').forEach(function (s) { s.classList.toggle('hidden', !s.querySelector('article.fn:not(.hidden)')); });
    $('vacio').classList.toggle('hidden', vis > 0);
    $('vis').textContent = 'Se muestran ' + vis + ' de ' + LIST.length + ' funciones.';
  }
  function totals() {
    var n = 0, tot = {}, hec = {};
    LIST.forEach(function (f) { tot[f.area] = (tot[f.area] || 0) + 1; if (decision(f.id)) { n++; hec[f.area] = (hec[f.area] || 0) + 1; } });
    $('pc').textContent = 'Ha respondido ' + n + ' de ' + LIST.length + ' funciones (' + Math.round(100 * n / LIST.length) + ' %).';
    $('pg').value = n;
    all('[data-an]').forEach(function (e) { e.textContent = (hec[e.dataset.an] || 0) + '/' + tot[e.dataset.an]; });
    all('[data-ap]').forEach(function (e) { e.textContent = 'Respondidas ' + (hec[e.dataset.ap] || 0) + ' de ' + tot[e.dataset.ap] + ' en esta área.'; });
    return n;
  }
  function refresh() { cards.forEach(paint); totals(); filter(); }
  function answer(id, key, value) { st.resp[id] = st.resp[id] || {}; st.resp[id][key] = value; save(); }
  function reset(c) { all('input[type=radio]', c).forEach(function (i) { i.checked = false; }); c.querySelector('[data-comment]').value = ''; }
  nombre.value = st.nombre;
  cards.forEach(function (c) {
    var id = c.dataset.id, r = st.resp[id];
    c.dataset.find = plain(all('.fid, h3, .what, .where', c).map(function (e) { return e.textContent; }).join(' '));
    if (r) { var i = c.querySelector('input[value="' + r.d + '"]'); if (i) { i.checked = true; } c.querySelector('[data-comment]').value = r.c || ''; }
    all('input[type=radio]', c).forEach(function (i) { i.addEventListener('change', function () { answer(id, 'd', i.value); paint(c); totals(); filter(); }); });
    c.querySelector('[data-comment]').addEventListener('input', function (e) { answer(id, 'c', e.target.value); paint(c); });
    c.querySelector('[data-clear]').addEventListener('click', function () { delete st.resp[id]; reset(c); save(); paint(c); totals(); filter(); });
  });
  nombre.addEventListener('input', function () { st.nombre = nombre.value; save(); msg.textContent = ''; });
  ['estado', 'area'].forEach(function (id) { $(id).addEventListener('change', filter); });
  $('bus').addEventListener('input', filter);
  $('bp').addEventListener('click', function () { window.print(); });
  $('br').addEventListener('click', function () {
    if (!window.confirm('¿Desea borrar todas sus respuestas guardadas en este navegador? Esta acción no se puede deshacer.')) { return; }
    st.resp = {}; save(); cards.forEach(reset); refresh(); msg.textContent = '';
  });
  $('bd').addEventListener('click', function () {
    var nom = nombre.value.trim(), hoy = new Date().toISOString();
    msg.className = 'msg';
    if (!nom) { msg.textContent = 'Escriba su nombre y apellidos antes de descargar las respuestas.'; nombre.focus(); return; }
    var out = { app: DATA.app, documento: DATA.titulo, version_documento: DATA.version, fecha_descarga: hoy, usuario: nom, total_funciones: LIST.length, respondidas: totals(),
      respuestas: LIST.map(function (f) { var r = st.resp[f.id] || {}; return { id: f.id, funcion: f.nombre, decision: r.d ? COD[r.d] : 'sin_responder', comentario: r.c || '' }; }) };
    var slug = plain(nom).replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'usuario';
    var url = URL.createObjectURL(new Blob([JSON.stringify(out, null, 2)], { type: 'application/json' })), a = document.createElement('a');
    a.href = url; a.download = 'respuestas-' + DATA.app + '-' + slug + '-' + hoy.slice(0, 10) + '.json';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
    msg.className = 'msg ok'; msg.textContent = 'Fichero descargado. Envíelo a quien se lo ha solicitado.';
  });
  refresh();
}());
