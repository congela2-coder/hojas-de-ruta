'use strict';
const sb = supabase.createClient(SB_URL, SB_KEY, { auth: { detectSessionInUrl: false } });
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const app = $('#app'), dlg = $('#dlg');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const hoy = () => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Madrid', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
const fch = d => d ? d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4) : '';
const fhora = t => new Date(t).toLocaleString('es-ES', { timeZone: 'Europe/Madrid', day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });
const num = (v, d = 2) => v == null ? '' : Number(v).toLocaleString('es-ES', { minimumFractionDigits: d, maximumFractionDigits: d, useGrouping: 'always' });
const eur = v => v == null ? '' : num(v) + ' €';
const cent = v => Math.round(Number(v || 0) * 100), suma = (l, k) => l.reduce((s, x) => s + cent(x[k]), 0) / 100;
const plano = s => String(s ?? '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
const normCod = v => { const s = String(v ?? '').trim().replace(/^(\d+)[.,]0+$/, '$1'); return /^\d+$/.test(s) ? s.replace(/^0+(?=\d)/, '') : s; };
// Algunos lectores escriben otro signo en lugar del guion
const normNum = v => String(v ?? '').trim().toUpperCase().replace(/\s+/g, '').replace(/['’´`‐‑–—_\/]/g, '-');
const pareceDoc = s => /^\d{1,2}-\d{4,8}$/.test(s);
const FORMAS = { efectivo: 'Efectivo', datafono: 'Datáfono', cheque: 'Cheque', transferencia: 'Transferencia', bizum: 'Bizum' };
const CLASES = [['reparto', 'Documentos de reparto'], ['cobro', 'Documentos de cobro'], ['otros', 'Cobros de ElPozo']];
// Totales por serie; los documentos de ElPozo no tienen serie y van aparte
const grupo = d => { if (d.clase === 'otros') return 'ElPozo'; const m = d.numero.match(/^(\d{1,2})-/); return m ? 'Serie ' + m[1] : 'Sin serie'; };
function tablaSeries(l, conCobro, clase = '') {
  const g = {}; l.forEach(d => (g[grupo(d)] ||= []).push(d));
  const ord = Object.keys(g).sort((a, b) => (a === 'ElPozo') - (b === 'ElPozo') || a.localeCompare(b, 'es', { numeric: true }));
  const fila = (n, x) => { const sin = x.filter(d => d.importe == null).length; return `<td>${n}${sin ? ` <span class="gris">(${sin} sin importe)</span>` : ''}</td><td class="n">${x.length}</td><td class="n">${eur(suma(x.filter(d => d.clase === 'reparto'), 'importe'))}</td><td class="n">${eur(suma(x.filter(d => d.clase !== 'reparto'), 'importe'))}</td>${conCobro ? `<td class="n"><b>${eur(suma(x, 'cobrado'))}</b></td>` : ''}`; };
  return `<table class="${clase}"><thead><tr><th>Serie</th><th class="n">Documentos</th><th class="n">Importe de reparto</th><th class="n">Importe a cobrar de antes</th>${conCobro ? '<th class="n">Cobrado</th>' : ''}</tr></thead><tbody>${ord.map(k => `<tr>${fila(k, g[k])}</tr>`).join('')}<tr class="ptot">${fila('Total', l)}</tr></tbody></table>`;
}
const TIPOS = { factura: 'Factura', albaran: 'Albarán' };

let yo = null, usuarios = [], L = { repartidores: [], furgonetas: [], datafonos: [] }, vista = 0;

function aviso(t) { const a = $('#aviso'); a.textContent = t; a.classList.add('on'); clearTimeout(aviso.t); aviso.t = setTimeout(() => a.classList.remove('on'), 3500); }
const traduce = m => /Invalid login/i.test(m) ? 'El correo o la contraseña no son correctos.' : /Failed to fetch|NetworkError|Load failed/i.test(m) ? 'No hay conexión. Vuelve a intentarlo.' : /(repartidores|furgonetas|datafonos)_nombre_key/.test(m) ? 'Ese nombre ya existe.' : /hoja_documentos_unico/.test(m) ? 'Ese documento ya está en la hoja.' : /numeric field overflow/i.test(m) ? 'El importe es demasiado grande.' : m;
async function q(p) { const { data, error } = await p; if (error) throw new Error(traduce(error.message)); return data; }
async function todo(hacer) { const out = []; for (let i = 0; ; i += 1000) { const r = await q(hacer().range(i, i + 999)); out.push(...r); if (r.length < 1000) return out; } }
const nom = (l, id) => l.find(x => x.id === id)?.nombre || '';
const opciones = (l, sel, vacio) => (vacio != null ? `<option value="">${esc(vacio)}</option>` : '') + l.filter(o => o.activo !== false || o.id === sel).map(o => `<option value="${esc(o.id)}"${String(o.id) === String(sel ?? '') ? ' selected' : ''}>${esc(o.nombre)}</option>`).join('');
function leeNum(v) {
  if (typeof v === 'number') return v; let s = String(v ?? '').replace(/[€\s]/g, ''); if (!s) return null;
  if (s.includes(',') && s.includes('.')) s = s.lastIndexOf(',') > s.lastIndexOf('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  else if (s.includes(',')) s = s.replace(',', '.'); else if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
  const n = Number(s); return isFinite(n) ? n : NaN;
}
function leeFecha(v) {
  if (v == null || v === '') return null; let a, m, d;
  if (typeof v === 'number') { const x = XLSX.SSF.parse_date_code(v); if (!x) return NaN; a = x.y; m = x.m; d = x.d; }
  else { let r = String(v).trim().match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/); if (r) { d = +r[1]; m = +r[2]; a = +r[3]; if (a < 100) a += 2000; } else if ((r = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) { a = +r[1]; m = +r[2]; d = +r[3]; } else return NaN; }
  const x = new Date(Date.UTC(a, m - 1, d)); return a > 1989 && a < 2100 && x.getUTCMonth() === m - 1 && x.getUTCDate() === d ? x.toISOString().slice(0, 10) : NaN;
}
let audio; function pita(bien) { try { audio ||= new AudioContext(); const o = audio.createOscillator(), g = audio.createGain(); o.frequency.value = bien ? 1100 : 260; g.gain.value = .12; o.connect(g).connect(audio.destination); o.start(); o.stop(audio.currentTime + (bien ? .08 : .4)); } catch {} }

// Ventana de diálogo con formulario. guardar(datos, form) puede lanzar un error, que se muestra dentro.
function abrir(titulo, cuerpo, boton, guardar, alAbrir) {
  dlg.innerHTML = `<form class="col"><div class="fila entre"><h2>${esc(titulo)}</h2><button type="button" class="plano" data-x>Cerrar</button></div>${cuerpo}<div class="error" role="alert"></div>${boton ? `<div class="fila"><button class="p">${esc(boton)}</button></div>` : ''}</form>`;
  const f = $('form', dlg);
  $('[data-x]', f).onclick = () => dlg.close();
  f.onsubmit = async e => {
    e.preventDefault(); const b = $('button.p', f); if (!b || b.disabled) return; b.disabled = true; $('.error', f).textContent = '';
    try { await guardar(Object.fromEntries(new FormData(f)), f); if (f.isConnected) dlg.close(); } catch (x) { $('.error', f).textContent = x.message; b.disabled = false; }
  };
  if (!dlg.open) dlg.showModal();
  alAbrir?.(f);
}
// Al cerrar una ventana, el cursor vuelve a la casilla de escaneo. Sin el blur previo, Chrome la deja sin recibir teclas
dlg.addEventListener('close', () => { const c = $('#cod'); if (!c || !matchMedia('(pointer:fine)').matches) return; document.activeElement?.blur(); setTimeout(() => { if (!dlg.open) c.focus({ preventScroll: true }); }); });
const confirmar = (t, txt, boton, hacer) => abrir(t, `<p>${esc(txt)}</p>`, boton, hacer);
async function intenta(fn) { try { return await fn(); } catch (e) { aviso(e.message); } }

/* ---------- Entrada ---------- */
function entrar(msg = '') {
  yo = null; $('#cab').hidden = true;
  app.innerHTML = `<div class="entrar"><h1>Hojas de ruta</h1><form class="caja col"><label>Correo<input name="email" type="email" autocomplete="username" required></label><label>Contraseña<input name="clave" type="password" autocomplete="current-password" required></label><div class="error" role="alert">${esc(msg)}</div><button class="p">Entrar</button><p class="gris" style="margin:0">Es el mismo usuario y contraseña que en Acciones comerciales.</p></form></div>`;
  $('form').onsubmit = async e => {
    e.preventDefault(); const f = e.target, b = $('button', f); b.disabled = true;
    try { await q(sb.auth.signInWithPassword({ email: f.email.value.trim(), password: f.clave.value })); await iniciar(); }
    catch (x) { $('.error', f).textContent = x.message; b.disabled = false; }
  };
}
const cargaListas = async () => { const k = Object.keys(L), r = await Promise.all(k.map(t => q(sb.from(t).select('*').order('nombre')))); k.forEach((t, i) => L[t] = r[i]); };
async function iniciar() {
  const { data: { session } } = await sb.auth.getSession();
  if (!session) return entrar();
  try { [usuarios] = await Promise.all([q(sb.from('usuarios').select('*').order('nombre')), cargaListas()]); }
  catch (e) { app.innerHTML = `<div class="caja"><p>${esc(e.message)}</p><button onclick="location.reload()">Reintentar</button></div>`; return; }
  yo = usuarios.find(u => u.id === session.user.id);
  if (!yo) { await sb.auth.signOut({ scope: 'local' }); return entrar('Tu usuario no tiene acceso. Habla con el administrador.'); }
  $('#cab').hidden = false; $('#cuenta').textContent = yo.nombre;
  ruta();
}
const adm = () => yo.rol === 'admin';
$('#cuenta').onclick = () => abrir('Mi cuenta', `<p>${esc(yo.nombre)}<br><span class="gris">${esc(yo.email)}</span></p><div><button type="button" id="salir">Cerrar sesión</button></div>`, '', null,
  f => { $('#salir', f).onclick = async () => { await sb.auth.signOut({ scope: 'local' }); dlg.close(); entrar(); }; });

/* ---------- Navegación ---------- */
const PAG = { hojas: ['Hojas', verHojas], excel: ['Subir Excel', verExcel], listas: ['Repartidores y listas', verListas, 1] };
async function ruta() {
  if (!yo) return;
  if (dlg.open) dlg.close();
  const v = ++vista, h = location.hash.slice(1) || 'hojas', m = h.match(/^hoja-(\d+)$/), pag = PAG[h] && (!PAG[h][2] || adm()) ? h : 'hojas';
  $('#nav').innerHTML = Object.entries(PAG).filter(([, p]) => !p[2] || adm()).map(([k, p]) => `<a href="#${k}" class="${(m ? 'hojas' : pag) === k ? 'on' : ''}">${p[0]}</a>`).join('');
  app.innerHTML = '<p class="vacio">Cargando…</p>'; scrollTo(0, 0);
  try { m ? await verHoja(+m[1], v) : await PAG[pag][1](v); }
  catch (e) { if (v === vista) { app.innerHTML = `<div class="caja"><p>${esc(e.message)}</p><button id="re">Reintentar</button></div>`; $('#re').onclick = ruta; } }
}
addEventListener('hashchange', ruta);

/* ---------- Lista de hojas ---------- */
const etqEstado = h => h.estado === 'cerrada' ? (h.forzada ? '<span class="etq a">Cerrada con discrepancia</span>' : '<span class="etq v">Cerrada</span>') : h.estado === 'por aclarar' ? '<span class="etq r">Por aclarar</span>' : h.estado === 'en ruta' ? '<span class="etq a">En ruta</span>' : '<span class="etq">Preparando</span>';
let filtro = 'abiertas', busca = '', diaRes = '';
async function verHojas(v) {
  const n = normNum(busca).replace(/[%_*,()\\]/g, ''); let ids = null;
  if (n) ids = [...new Set((await q(sb.from('hoja_documentos').select('hoja_id').ilike('numero', `%${n}%`).order('id', { ascending: false }).limit(300))).map(x => x.hoja_id))].slice(0, 100);
  let c = sb.from('hojas_ruta').select('*,hoja_documentos(vuelto,cobrado),hoja_dinero(importe)').order('fecha', { ascending: false }).order('id', { ascending: false }).limit(200);
  c = ids ? c.in('id', ids) : filtro === 'abiertas' ? c.neq('estado', 'cerrada') : c.eq('estado', 'cerrada');
  const hs = await q(c); if (v !== vista) return;
  app.innerHTML = `<div class="fila entre"><h1>Hojas de ruta</h1><button class="p" id="nueva">Nueva hoja de ruta</button></div>
  <div class="fila entre" style="margin-top:16px"><div class="chips">${[['abiertas', 'Abiertas'], ['cerradas', 'Cerradas']].map(([k, t]) => `<button data-f="${k}" aria-pressed="${!n && filtro === k}">${t}</button>`).join('')}</div>
  <form id="bus" class="fila" style="flex:0 1 380px"><input type="search" aria-label="Buscar un documento" placeholder="Buscar un documento por su número" value="${esc(busca)}" style="flex:1"><button>Buscar</button></form></div>
  <div class="caja lista">${hs.length ? `<div class="tab" style="margin:0"><table><thead><tr><th>Hoja</th><th>Fecha</th><th>Repartidor</th><th>Furgoneta</th><th>Estado</th><th class="n">Vueltos</th><th class="n">Cobrado</th><th class="n">Dinero</th></tr></thead><tbody>${hs.map(h => `<tr class="clic" data-h="${h.id}"><td><a href="#hoja-${h.id}">${h.id}</a></td><td>${fch(h.fecha)}</td><td>${esc(nom(L.repartidores, h.repartidor_id))}</td><td>${esc(nom(L.furgonetas, h.furgoneta_id))}</td><td>${etqEstado(h)}</td><td class="n">${h.hoja_documentos.filter(d => d.vuelto).length} de ${h.hoja_documentos.length}</td><td class="n">${eur(suma(h.hoja_documentos, 'cobrado'))}</td><td class="n">${eur(suma(h.hoja_dinero, 'importe'))}</td></tr>`).join('')}</tbody></table></div>${hs.length === 200 ? '<p class="vacio">Se muestran las 200 más recientes. Para llegar a otras, busca por número de documento.</p>' : ''}` : `<p class="vacio">${n ? 'Ese documento no está en ninguna hoja.' : filtro === 'abiertas' ? 'No hay hojas abiertas.' : 'Todavía no hay hojas cerradas.'}</p>`}</div>
  <section class="caja"><div class="fila entre"><h2>Totales del día por serie</h2><input type="date" id="dia" aria-label="Día" value="${diaRes || hoy()}" style="width:auto"></div><div id="tdia"></div></section>`;
  const totales = async () => {
    const f = $('#dia').value; if (!f) return;
    const l = await todo(() => sb.from('hoja_documentos').select('id,hoja_id,numero,clase,importe,cobrado,hojas_ruta!inner(fecha)').eq('hojas_ruta.fecha', f).order('id')); if (v !== vista || $('#dia')?.value !== f) return;
    const hj = [...new Set(l.map(d => d.hoja_id))].sort((a, b) => a - b);
    $('#tdia').innerHTML = l.length ? `<p class="gris" style="margin:6px 0 0">${hj.length === 1 ? 'Hoja' : 'Hojas'} ${hj.join(', ')}</p><div class="tab">${tablaSeries(l, true)}</div>` : '<p class="vacio">No hay documentos en las hojas de ese día.</p>';
  };
  $('#dia').onchange = () => { diaRes = $('#dia').value === hoy() ? '' : $('#dia').value; intenta(totales); };
  intenta(totales);
  $$('[data-h]').forEach(r => r.onclick = () => location.hash = 'hoja-' + r.dataset.h);
  $$('[data-f]').forEach(b => b.onclick = () => { filtro = b.dataset.f; busca = ''; intenta(() => verHojas(vista)); });
  $('#bus').onsubmit = e => { e.preventDefault(); busca = $('input', e.target).value.trim(); intenta(() => verHojas(vista)); };
  $('#nueva').onclick = () => editarHoja(null);
}
function editarHoja(h, luego) {
  const falta = [['repartidores', 'un repartidor'], ['furgonetas', 'una furgoneta']].filter(([k]) => !L[k].some(x => x.activo));
  if (!h && falta.length) return abrir('Antes de empezar', `<p>Hay que dar de alta ${falta.map(x => x[1]).join(' y ')}. ${adm() ? '<a href="#listas">Ir a Repartidores y listas</a>' : 'Pídeselo al administrador.'}</p>`);
  abrir(h ? 'Editar hoja ' + h.id : 'Nueva hoja de ruta', `<div class="rej"><label>Fecha<input type="date" name="fecha" value="${h?.fecha || hoy()}" required></label><label>Repartidor<select name="rep" required>${opciones(L.repartidores, h?.repartidor_id, 'Elige…')}</select></label><label>Furgoneta<select name="fur" required>${opciones(L.furgonetas, h?.furgoneta_id, 'Elige…')}</select></label></div><label>Nota<textarea name="nota" rows="2">${esc(h?.nota)}</textarea></label>`, h ? 'Guardar' : 'Crear hoja', async d => {
    const r = { fecha: d.fecha, repartidor_id: +d.rep, furgoneta_id: +d.fur, nota: d.nota.trim() || null };
    if (h) { await q(sb.from('hojas_ruta').update(r).eq('id', h.id)); await luego(); }
    else location.hash = 'hoja-' + (await q(sb.from('hojas_ruta').insert(r).select('id').single())).id;
  });
}

/* ---------- Una hoja ---------- */
let clase = 'reparto', cola = Promise.resolve();
async function verHoja(id, v) {
  let h, docs, din, toca = null;
  const lee = async () => { [h, docs, din] = await Promise.all([q(sb.from('hojas_ruta').select('*').eq('id', id).maybeSingle()), q(sb.from('hoja_documentos').select('*').eq('hoja_id', id).order('id')), q(sb.from('hoja_dinero').select('*').eq('hoja_id', id).order('id'))]); };
  await lee(); if (v !== vista) return;
  if (!h) { app.innerHTML = '<div class="caja"><p>Esta hoja no existe o se ha eliminado.</p><a class="boton" href="#hojas">Ver las hojas</a></div>'; return; }
  clase = 'reparto';
  const prep = () => h.estado === 'preparando', cerr = () => h.estado === 'cerrada', vuelta = () => h.estado === 'en ruta' || h.estado === 'por aclarar';

  // El esqueleto solo se rehace si cambia el estado: así un escaneo a medias no se pierde
  function esqueleto() {
    app.innerHTML = `<div class="fila entre"><div><a href="#hojas">Hojas de ruta</a><h1 style="margin-top:4px">Hoja ${h.id} <span style="font-size:16px;vertical-align:middle">${etqEstado(h)}</span></h1></div><div class="fila" id="bots"></div></div>
    <p id="datos" style="margin:8px 0 0"></p><div class="caja cifras" id="res"></div><div id="causa"></div>
    ${cerr() ? '' : `<section class="caja"><h2>${prep() ? 'Escanear la salida' : 'Escanear el regreso'}</h2>
      ${prep() ? `<div class="chips" style="margin-top:10px" role="group" aria-label="Clase de documento">${CLASES.map(([k, t]) => `<button type="button" data-cl="${k}" aria-pressed="${clase === k}">${t}</button>`).join('')}</div>` : '<p class="gris" style="margin:4px 0 0">Cada documento escaneado queda marcado como vuelto.</p>'}
      <form id="esc" class="esc" style="margin-top:12px"><label>Número de documento<input id="cod" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="Escanea o escribe el número"></label><button class="p">${prep() ? 'Añadir' : 'Marcar vuelto'}</button>${prep() ? '<button type="button" id="elegir">Elegir de pendientes</button>' : ''}</form><p id="ult" role="status" aria-live="polite"></p></section>`}
    <div id="docs"></div>
    ${prep() ? '' : `<section class="caja"><h2>Dinero entregado</h2>${cerr() ? '' : `<form id="fdin" class="rej" style="align-items:end;margin-top:12px"><label>Forma de pago<select name="forma">${Object.entries(FORMAS).map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label><label id="ldat" hidden>Datáfono<select name="dat">${opciones(L.datafonos, null, 'Elige…')}</select></label><label>Importe<input name="imp" inputmode="decimal" autocomplete="off" placeholder="0,00"></label><label id="lref" hidden>Referencia<input name="ref" autocomplete="off" placeholder="Nº de cheque, cliente…"></label><button class="p">Añadir dinero</button></form><p class="error" id="edin" style="margin:12px 0 0"></p>`}<div id="din"></div></section>`}`;
    if (cerr()) return;
    const cod = $('#cod');
    $('#esc').onsubmit = e => { e.preventDefault(); const n = normNum(cod.value); cod.value = ''; cod.focus(); if (n) escanea(n); };
    $$('[data-cl]').forEach(b => b.onclick = () => { clase = b.dataset.cl; $$('[data-cl]').forEach(x => x.setAttribute('aria-pressed', x === b)); cod.focus(); });
    if (prep()) $('#elegir').onclick = () => intenta(elegir);
    else {
      const f = $('#fdin'), forma = f.elements.forma;
      forma.onchange = () => { $('#ldat').hidden = forma.value !== 'datafono'; $('#lref').hidden = forma.value === 'efectivo'; };
      f.onsubmit = async e => {
        e.preventDefault(); const er = $('#edin'), b = $('button', f), imp = leeNum(f.elements.imp.value), dat = f.elements.dat.value; er.textContent = '';
        if (esDoc(normNum(f.elements.imp.value))) { const n = normNum(f.elements.imp.value); f.elements.imp.value = ''; return escanea(n); }
        if (!imp || Number.isNaN(imp) || imp < 0.01) return er.textContent = 'Escribe un importe mayor que cero.';
        if (imp >= TOPE) return er.textContent = pasado;
        if (forma.value === 'datafono' && !dat) return er.textContent = L.datafonos.some(x => x.activo) ? 'Elige el datáfono.' : 'No hay datáfonos dados de alta. Se añaden en «Repartidores y listas».';
        b.disabled = true;
        try { await q(sb.from('hoja_dinero').insert({ hoja_id: id, forma: forma.value, importe: Math.round(imp * 100) / 100, datafono_id: forma.value === 'datafono' ? +dat : null, referencia: forma.value === 'efectivo' ? null : f.elements.ref.value.trim() || null })); f.elements.imp.value = ''; f.elements.ref.value = ''; await re(); f.elements.imp.focus(); }
        catch (x) { er.textContent = x.message; } finally { b.disabled = false; }
      };
    }
    if (matchMedia('(pointer:fine)').matches) cod.focus({ preventScroll: true });
  }
  // Un lector puede escribir en una casilla de importe si el cursor estaba ahí
  const esDoc = n => pareceDoc(n) || docs.some(d => d.numero === n);
  const TOPE = 100000, pasado = 'El importe es demasiado grande. ¿Has escaneado un código en la casilla del importe?';
  const dice = (t, c) => { const u = $('#ult'); if (u) { u.textContent = t; u.className = c; } };
  // Los escaneos se procesan de uno en uno, en orden
  function escanea(n, forzar) { cola = cola.then(async () => { if (v !== vista) return; try { await procesa(n, forzar); } catch (e) { pita(false); dice(`${n}: ${e.message}`, 'mal'); } }); return cola; }
  async function procesa(n, forzar) {
    if (prep()) {
      if (!forzar && clase === 'otros' && pareceDoc(n)) { pita(false); return abrir('¿Es de ElPozo?', `<p>«${esc(n)}» parece un documento tuyo, no de ElPozo. ¿Lo añades igualmente como cobro de ElPozo?</p>`, 'Añadir como ElPozo', async () => { escanea(n, true); }); }
      if (!forzar && clase !== 'otros' && !pareceDoc(n)) { pita(false); return abrir('Código poco habitual', `<p>«${esc(n)}» no tiene el formato de tus documentos (por ejemplo, 2-201636). Si es de ElPozo, cierra esta ventana y elige antes «Cobros de ElPozo». ¿Lo añades igualmente?</p>`, 'Añadir igualmente', async () => { escanea(n, true); }); }
      return agrega(n, clase, null);
    }
    const c = docs.filter(d => d.numero === n);
    if (!c.length) { pita(false); dice(`${n} no salió en esta hoja.`, 'mal'); return abrir('No está en esta hoja', `<p>El documento <b>${esc(n)}</b> no salió en esta hoja. Puedes añadirlo ahora; quedará marcado como vuelto.</p><label>Añadirlo como<select name="cl">${[['cobro', 'Documento de cobro'], ['reparto', 'Documento de reparto'], ['otros', 'Cobro de ElPozo']].map(([k, t]) => `<option value="${k}"${(k === 'otros') === !pareceDoc(n) && k !== 'reparto' ? ' selected' : ''}>${t}</option>`).join('')}</select></label>`, 'Añadir', async d => { await agrega(n, d.cl, null, true); }); }
    const d = c.find(x => !x.vuelto) || c[0];
    if (d.vuelto) { pita(false); return dice(`${n} ya estaba marcado como vuelto.`, 'ojo'); }
    await q(sb.from('hoja_documentos').update({ vuelto: true }).eq('id', d.id)); toca = d.id; pita(true); await re();
    const f = docs.filter(x => !x.vuelto).length; dice(`${n} vuelto. ${f ? `Faltan ${f}.` : 'Han vuelto todos.'}`, 'bien');
  }
  async function agrega(n, cl, tipo, vuelto) {
    const r = await q(sb.rpc('agregar_documento', { p_hoja: id, p_clase: cl, p_numero: n, p_tipo: tipo }));
    if (r.ambiguo) { pita(false); return abrir('¿Factura o albarán?', `<p>Hay una factura y un albarán con el número <b>${esc(n)}</b>. ¿Cuál es este?</p><label>Tipo<select name="t"><option value="factura">Factura</option><option value="albaran">Albarán</option></select></label>`, 'Añadir', d => agrega(n, cl, d.t, vuelto)); }
    if (r.repetido) { pita(false); return dice(`${n} ya está en la hoja.`, 'ojo'); }
    if (vuelto) await q(sb.from('hoja_documentos').update({ vuelto: true }).eq('id', r.id));
    toca = r.id; await re(); pita(!r.avisos.length);
    const d = docs.find(x => x.id === r.id);
    dice(`${n} añadido${d?.cliente_nombre ? ': ' + d.cliente_nombre + (d.importe != null ? ', ' + eur(d.importe) : '') : cl === 'otros' ? ' a los cobros de ElPozo. Con «Editar» puedes poner el cliente y el importe' : ', sin datos todavía'}. ${r.avisos.join(' ')}`, r.avisos.length ? 'ojo' : 'bien');
  }
  async function elegir() {
    const [fs, cs] = await Promise.all([todo(() => sb.from('facturas').select('id,numero,cliente_codigo,fecha,importe').order('id')), todo(() => sb.from('clientes').select('codigo,nombre').order('id'))]);
    const nc = new Map(cs.map(c => [c.codigo, c.nombre])), ya = new Set(docs.map(d => d.numero)), sel = new Set();
    const l = fs.filter(f => !ya.has(f.numero)).map(f => ({ ...f, nombre: nc.get(f.cliente_codigo) || f.cliente_codigo })).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es') || a.numero.localeCompare(b.numero));
    abrir('Facturas pendientes', `<input type="search" id="bp" placeholder="Buscar por cliente o número" aria-label="Buscar factura"><div class="pend"></div>`, 'Añadir a documentos de cobro', async () => {
      if (!sel.size) throw new Error('Marca al menos una factura.');
      const av = []; for (const n of [...sel]) { const r = await q(sb.rpc('agregar_documento', { p_hoja: id, p_clase: 'cobro', p_numero: n, p_tipo: 'factura' })); sel.delete(n); if (r.avisos?.length) av.push(`${n}: ${r.avisos.join(' ')}`); }
      await re(); dice(av.length ? av.join(' ') : 'Facturas añadidas.', av.length ? 'ojo' : 'bien');
    }, f => {
      const pinta = () => { const t = plano($('#bp', f).value), m = l.filter(x => !t || plano(x.nombre + ' ' + x.numero).includes(t)); $('.pend', f).innerHTML = m.map(x => `<label class="ck"><input type="checkbox" value="${esc(x.numero)}" ${sel.has(x.numero) ? 'checked' : ''}><span>${esc(x.nombre)}<br><span class="gris">${esc(x.numero)} · ${fch(x.fecha)}</span></span><span class="n">${eur(x.importe)}</span></label>`).join('') || '<p class="vacio">No hay facturas pendientes que coincidan.</p>'; $$('.pend input', f).forEach(i => i.onchange = () => i.checked ? sel.add(i.value) : sel.delete(i.value)); };
      $('#bp', f).oninput = pinta; $('#bp', f).onkeydown = e => e.key === 'Enter' && e.preventDefault(); pinta();
    });
  }
  function editarDoc(d) {
    abrir('Documento ' + d.numero, `<div class="rej"><label>Tipo<select name="tipo"><option value="">Sin indicar</option>${Object.entries(TIPOS).map(([k, t]) => `<option value="${k}"${d.tipo === k ? ' selected' : ''}>${t}</option>`).join('')}</select></label><label>Importe<input name="imp" inputmode="decimal" value="${d.importe == null ? '' : num(d.importe)}"></label><label class="ancho">Cliente<input name="cli" list="lcli" autocomplete="off" value="${esc(d.cliente_nombre)}"><datalist id="lcli"></datalist></label><label class="ancho">Nota<input name="nota" value="${esc(d.nota)}"></label></div>${prep() || adm() ? '<div><button type="button" class="plano rojo" id="qui">Quitar de la hoja</button></div>' : ''}`, 'Guardar', async x => {
      const imp = leeNum(x.imp); if (Number.isNaN(imp)) throw new Error('El importe no es un número.'); if (Math.abs(imp) >= TOPE) throw new Error(pasado);
      const r = { tipo: x.tipo || null, nota: x.nota.trim() || null }, nombre = x.cli.trim() || null;
      if (nombre !== (d.cliente_nombre || null)) { const c = (await cli()).find(y => plano(y.nombre) === plano(nombre) || y.codigo === normCod(nombre)); r.cliente_nombre = c?.nombre || nombre; r.cliente_codigo = c?.codigo || null; }
      if (cent(imp) !== cent(d.importe) || (imp == null) !== (d.importe == null)) { r.importe = imp; r.importe_manual = imp != null; }
      await q(sb.from('hoja_documentos').update(r).eq('id', d.id)); await re();
    }, async f => {
      const b = $('#qui', f); if (b) b.onclick = () => confirmar('Quitar documento', `¿Quitar el documento ${d.numero} de esta hoja?`, 'Quitar', async () => { await q(sb.from('hoja_documentos').delete().eq('id', d.id)); await re(); });
      const l = await intenta(cli); if (l && f.isConnected) $('#lcli', f).innerHTML = l.map(c => `<option value="${esc(c.nombre)}">${esc(c.codigo)}</option>`).join('');
    });
  }
  let cs = null; const cli = async () => cs ||= await todo(() => sb.from('clientes').select('codigo,nombre').order('id'));

  function pinta() {
    const cob = suma(docs, 'cobrado'), dn = suma(din, 'importe'), dif = (cent(dn) - cent(cob)) / 100, vu = docs.filter(d => d.vuelto).length;
    $('#datos').innerHTML = `<b>${fch(h.fecha)}</b> · ${esc(nom(L.repartidores, h.repartidor_id))} · ${esc(nom(L.furgonetas, h.furgoneta_id))} <span class="gris">· Creada por ${esc(nom(usuarios, h.creada_por))}${h.salida_en ? ' · Salida ' + fhora(h.salida_en) : ''}</span>${h.nota ? `<br>${esc(h.nota)}` : ''}`;
    $('#res').innerHTML = prep() ? `<div><b>${docs.filter(d => d.clase === 'reparto').length}</b>documentos de reparto</div><div><b>${docs.filter(d => d.clase === 'cobro').length}</b>documentos de cobro</div>${docs.some(d => d.clase === 'otros') ? `<div><b>${docs.filter(d => d.clase === 'otros').length}</b>cobros de ElPozo</div>` : ''}`
      : `<div class="${vu === docs.length ? 'v' : 'r'}"><b>${vu} de ${docs.length}</b>documentos vueltos</div><div><b>${eur(cob)}</b>cobrado en documentos</div><div><b>${eur(dn)}</b>dinero entregado</div><div class="${dif ? 'r' : 'v'}"><b>${dif > 0 ? '+' : ''}${eur(dif)}</b>${dif ? (dif > 0 ? 'sobra dinero' : 'falta dinero') : 'cuadra'}</div>`;
    const fal = docs.filter(d => !d.vuelto);
    $('#causa').innerHTML = cerr() ? `<div class="caja">Cerrada por ${esc(nom(usuarios, h.cerrada_por))} el ${fhora(h.cerrada_en)}.${h.forzada ? `<br><b>Discrepancia:</b> ${[cent(h.diferencia) ? `diferencia de ${eur(h.diferencia)}` : '', h.faltan ? `${h.faltan} ${h.faltan === 1 ? 'documento sin volver' : 'documentos sin volver'}` : ''].filter(Boolean).join(' y ')}.${h.motivo ? `<br><b>Motivo:</b> ${esc(h.motivo)}` : ''}` : ''}</div>`
      : h.estado === 'por aclarar' ? `<div class="caja"><b class="rojo">Por aclarar antes de cerrar</b><br>${dif || fal.length ? [dif ? `Hay una diferencia de ${eur(dif)}.` : '', fal.length ? `${fal.length === 1 ? 'No ha vuelto' : 'No han vuelto'}: ${fal.map(d => esc(d.numero)).join(', ')}.` : ''].filter(Boolean).join('<br>') : 'Ya está todo correcto. Puedes cerrar la hoja.'}</div>` : '';
    const bt = $('#bots'); bt.innerHTML = `<button id="bim">Imprimir salida</button>${prep() ? '' : '<button id="bir">Imprimir reporte</button>'}` + (cerr() ? (adm() ? '<button id="bre">Reabrir</button>' : '') : `<button id="bed">Editar</button>${prep() ? `<button id="bel">Eliminar</button><button class="p" id="bsa">Confirmar salida</button>` : '<button class="p" id="bce">Cerrar hoja</button>'}`);
    const on = (s, f) => { const b = $(s); if (b) b.onclick = f; };
    on('#bre', () => confirmar('Reabrir hoja', 'La hoja volverá a «Por aclarar» y se podrá modificar.', 'Reabrir', async () => { await q(sb.rpc('reabrir_hoja', { p_hoja: id })); await re(); }));
    on('#bim', () => intenta(() => imprime(false))); on('#bir', () => intenta(() => imprime(true)));
    on('#bed', () => editarHoja(h, re));
    on('#bel', () => confirmar('Eliminar hoja', `¿Eliminar la hoja ${id} y sus ${docs.length} documentos? No se puede deshacer.`, 'Eliminar', async () => { await q(sb.from('hojas_ruta').delete().eq('id', id)); location.hash = 'hojas'; }));
    on('#bsa', () => confirmar('Confirmar salida', `Salen ${docs.length} documentos con ${nom(L.repartidores, h.repartidor_id)}. A partir de ahora, lo que escanees contará como regreso.`, 'Confirmar salida', async () => { await cola; await q(sb.rpc('salir_hoja', { p_hoja: id })); await re(); }));
    on('#bce', () => intenta(cierra));
    $('#docs').innerHTML = CLASES.map(([k, t]) => {
      const l = docs.filter(d => d.clase === k); if (k === 'otros' && !l.length) return ''; if (prep()) l.reverse();
      return `<section class="caja"><div class="fila entre"><h2>${t} (${l.length})</h2><span class="gris">${eur(suma(l, 'importe'))}</span></div>${l.length ? `<div class="tab"><table><thead><tr>${prep() ? '' : '<th>Vuelto</th>'}<th>Documento</th><th>Cliente</th><th class="n">Importe</th>${prep() ? '' : '<th class="n">Cobrado</th>'}<th></th></tr></thead><tbody>${l.map(filaDoc).join('')}</tbody></table></div>` : '<p class="vacio">Ninguno.</p>'}</section>`;
    }).join('') + (docs.length ? `<section class="caja"><h2>Totales por serie</h2><div class="tab">${tablaSeries(docs, !prep())}</div></section>` : '');
    ligaDocs();
    if (!prep()) {
      const por = {}; din.forEach(x => (por[x.forma] ||= []).push(x));
      $('#din').innerHTML = din.length ? `<div class="tab"><table><tbody>${Object.keys(FORMAS).filter(k => por[k]).map(k => `<tr><th>${FORMAS[k]}</th><th></th><th class="n">${eur(suma(por[k], 'importe'))}</th><th></th></tr>${por[k].map(x => `<tr><td>${esc(nom(L.datafonos, x.datafono_id))}</td><td class="gris">${esc(x.referencia)}</td><td class="n">${eur(x.importe)}</td><td class="n">${cerr() ? '' : `<button class="plano" data-qd="${x.id}" aria-label="Quitar ${esc(FORMAS[k])} de ${eur(x.importe)}">Quitar</button>`}</td></tr>`).join('')}`).join('')}</tbody></table></div>` : '<p class="vacio">Todavía no se ha registrado dinero.</p>';
      $$('[data-qd]').forEach(b => b.onclick = () => { const x = din.find(y => y.id === +b.dataset.qd); confirmar('Quitar dinero', `¿Quitar ${FORMAS[x.forma].toLowerCase()} de ${eur(x.importe)}?`, 'Quitar', async () => { await q(sb.from('hoja_dinero').delete().eq('id', x.id)); await re(); }); });
    }
  }
  function filaDoc(d) {
    const resto = d.importe != null && d.cobrado != null ? (cent(d.importe) - cent(d.cobrado)) / 100 : 0, choca = d.importe_manual && d.importe_excel != null && cent(d.importe_excel) !== cent(d.importe);
    return `<tr data-d="${d.id}" class="${d.id === toca ? 'toca' : ''}">${prep() ? '' : `<td class="ck1"><input type="checkbox" data-v aria-label="Vuelto ${esc(d.numero)}" ${d.vuelto ? 'checked' : ''} ${cerr() ? 'disabled' : ''}></td>`}
    <td><b>${esc(d.numero)}</b><div class="gris">${TIPOS[d.tipo] || ''}</div></td><td>${d.cliente_nombre ? esc(d.cliente_nombre) : '<span class="etq a">Sin datos</span>'}${d.nota ? `<div class="gris">${esc(d.nota)}</div>` : ''}${choca ? `<div class="rojo" style="font-size:14px">El Excel dice ${eur(d.importe_excel)}</div>` : ''}</td>
    <td class="n">${d.importe != null ? eur(d.importe) : '—'}</td>${prep() ? '' : `<td class="n">${cerr() ? eur(d.cobrado) : `<div class="cob"><input type="text" inputmode="decimal" data-c data-k="c${d.id}" aria-label="Cobrado ${esc(d.numero)}" value="${d.cobrado == null ? '' : num(d.cobrado)}" autocomplete="off">${d.importe != null && cent(d.cobrado) !== cent(d.importe) ? '<button data-t>Todo</button>' : ''}</div>`}${resto ? `<div class="gris">${resto > 0 === d.importe > 0 ? 'Quedan ' + eur(resto) : '<span class="rojo">Cobrado de más</span>'}</div>` : ''}</td>`}
    <td>${cerr() ? '' : '<button class="plano" data-e>Editar</button>'}</td></tr>`;
  }
  function ligaDocs() {
    $$('#docs [data-d]').forEach(tr => {
      const d = docs.find(x => x.id === +tr.dataset.d), pon = r => intenta(async () => { try { await q(sb.from('hoja_documentos').update(r).eq('id', d.id)); toca = d.id; } finally { await re(); } });
      const c = $('[data-c]', tr), vv = $('[data-v]', tr), t = $('[data-t]', tr), e = $('[data-e]', tr);
      if (vv) vv.onchange = () => pon({ vuelto: vv.checked });
      if (e) e.onclick = () => editarDoc(d);
      if (t) { t.onpointerdown = ev => ev.preventDefault(); t.onclick = () => pon({ cobrado: d.importe }); }
      if (c) {
        c.onfocus = () => c.select();
        c.onkeydown = ev => { if (ev.key === 'Enter') { ev.preventDefault(); $('#cod')?.focus(); } };
        c.onchange = () => { const n = normNum(c.value); if (esDoc(n)) { c.value = d.cobrado == null ? '' : num(d.cobrado); return escanea(n); } const x = leeNum(c.value); if (Number.isNaN(x) || Math.abs(x) >= TOPE) { aviso(Number.isNaN(x) ? 'El importe no es un número.' : pasado); c.value = d.cobrado == null ? '' : num(d.cobrado); return; } pon({ cobrado: x == null ? null : Math.round(x * 100) / 100 }); };
      }
    });
  }
  // Impresión: se rellena #papel, que solo existe sobre el papel
  async function imprime(regreso) {
    await cola; await re(); if (v !== vista) return;
    const cods = [...new Set(docs.map(d => d.cliente_codigo).filter(Boolean))], pob = new Map();
    if (!regreso && cods.length) (await q(sb.from('clientes').select('codigo,poblacion').in('codigo', cods))).forEach(c => pob.set(c.codigo, c.poblacion));
    const cob = suma(docs, 'cobrado'), dn = suma(din, 'importe'), dif = (cent(dn) - cent(cob)) / 100, fal = docs.filter(d => !d.vuelto), abierta = !cerr();
    const estado = h.estado === 'cerrada' ? (h.forzada ? 'Cerrada con discrepancia' : 'Cerrada') : h.estado === 'por aclarar' ? 'Por aclarar' : h.estado === 'en ruta' ? 'En ruta' : 'Preparando';
    const cab = `<div class="pcab"><div><h1>${regreso ? 'Reporte de regreso' : 'Hoja de ruta'}</h1><div>Hoja nº <b>${h.id}</b></div></div><table class="pdat"><tr><th>Fecha</th><td>${fch(h.fecha)}</td></tr><tr><th>Repartidor</th><td>${esc(nom(L.repartidores, h.repartidor_id))}</td></tr><tr><th>Furgoneta</th><td>${esc(nom(L.furgonetas, h.furgoneta_id))}</td></tr><tr><th>Creada por</th><td>${esc(nom(usuarios, h.creada_por))}</td></tr>${h.salida_en ? `<tr><th>Salida</th><td>${fhora(h.salida_en)}</td></tr>` : ''}</table></div>${h.nota ? `<p><b>Nota:</b> ${esc(h.nota)}</p>` : ''}`;
    const seccion = (k, t) => {
      const l = docs.filter(d => d.clase === k), sin = l.filter(d => d.importe == null).length; if (!l.length) return '';
      const pie = `Total${sin ? ` (${sin} sin importe)` : ''}`;
      return `<h2>${t} (${l.length})</h2><table class="plis"><thead><tr><th class="n">Nº</th><th>Documento</th><th>Cliente</th><th class="n">Importe</th>${regreso ? '<th>Vuelto</th><th class="n">Cobrado</th><th class="n">Queda</th>' : '<th class="hueco">Cobrado</th><th class="hueco">Forma de pago</th>'}</tr></thead><tbody>${l.map((d, i) => `<tr><td class="n">${i + 1}</td><td><b>${esc(d.numero)}</b>${d.tipo === 'albaran' ? ' Albarán' : ''}</td><td>${esc(d.cliente_nombre || '')}${pob.get(d.cliente_codigo) ? `, ${esc(pob.get(d.cliente_codigo))}` : ''}${d.nota ? `<br><i>${esc(d.nota)}</i>` : ''}</td><td class="n">${eur(d.importe)}</td>${regreso ? `<td>${d.vuelto ? 'Sí' : '<b>NO</b>'}</td><td class="n">${eur(d.cobrado)}</td><td class="n">${d.importe != null && cent(d.importe) !== cent(d.cobrado) ? eur((cent(d.importe) - cent(d.cobrado)) / 100) : ''}</td>` : '<td></td><td></td>'}</tr>`).join('')}<tr class="ptot"><td></td><td colspan="2">${pie}</td><td class="n">${eur(suma(l, 'importe'))}</td>${regreso ? `<td></td><td class="n">${eur(suma(l, 'cobrado'))}</td><td></td>` : '<td></td><td></td>'}</tr></tbody></table>`;
    };
    const firmas = l => `<div class="pfir">${l.map(x => `<div>${x}</div>`).join('')}</div>`, por = {};
    din.forEach(x => (por[x.forma] ||= []).push(x));
    const papel = $('#papel');
    papel.innerHTML = regreso ? `${cab}
      <table class="pres"><tr><td>Documentos vueltos<b>${docs.length - fal.length} de ${docs.length}</b></td><td>Cobrado en documentos<b>${eur(cob)}</b></td><td>Dinero entregado<b>${eur(dn)}</b></td><td>Diferencia<b>${dif > 0 ? '+' : ''}${eur(dif)}</b></td></tr></table>
      <p><b>Estado: ${estado}</b>${abierta ? '. La hoja sigue abierta y los datos pueden cambiar.' : `, por ${esc(nom(usuarios, h.cerrada_por))} el ${fhora(h.cerrada_en)}.`}${h.motivo ? `<br><b>Motivo de la discrepancia:</b> ${esc(h.motivo)}` : ''}${fal.length ? `<br><b>No han vuelto:</b> ${fal.map(d => esc(d.numero + (d.cliente_nombre ? ` (${d.cliente_nombre})` : ''))).join(', ')}` : ''}</p>
      ${CLASES.map(c => seccion(...c)).join('')}<div class="junto"><h2>Totales por serie</h2>${tablaSeries(docs, regreso, 'plis')}</div>
      <h2>Dinero entregado</h2>${din.length ? `<table class="plis"><thead><tr><th>Forma de pago</th><th>Detalle</th><th class="n">Importe</th></tr></thead><tbody>${Object.keys(FORMAS).filter(k => por[k]).map(k => por[k].map(x => `<tr><td>${FORMAS[k]}</td><td>${esc([nom(L.datafonos, x.datafono_id), x.referencia].filter(Boolean).join(', '))}</td><td class="n">${eur(x.importe)}</td></tr>`).join('') + (por[k].length > 1 ? `<tr class="psub"><td colspan="2">Suma ${FORMAS[k].toLowerCase()}</td><td class="n">${eur(suma(por[k], 'importe'))}</td></tr>` : '')).join('')}<tr class="ptot"><td colspan="2">Total</td><td class="n">${eur(dn)}</td></tr></tbody></table>` : '<p>No se ha registrado dinero.</p>'}
      ${firmas(['Firma del repartidor', 'Firma de la oficina'])}`
      : `${cab}${prep() ? '<p><b>Borrador:</b> la salida todavía no está confirmada.</p>' : ''}${CLASES.map(c => seccion(...c)).join('')}<div class="junto"><h2>Totales por serie</h2>${tablaSeries(docs, regreso, 'plis')}</div>${firmas(['Firma del repartidor a la salida'])}`;
    const t = document.title; document.title = `${regreso ? 'Reporte de regreso' : 'Hoja de ruta'} ${h.id} ${h.fecha}`;
    addEventListener('afterprint', () => { document.title = t; }, { once: true });
    print();
  }
  async function cierra() {
    await cola; const r = await q(sb.rpc('cerrar_hoja', { p_hoja: id })); await re();
    if (r.estado === 'cerrada') return aviso('Hoja cerrada. Todo cuadra.');
    const oblig = Math.abs(r.diferencia) > 1 || r.faltan > 0;
    abrir('La hoja no cuadra', `<p>${[r.diferencia ? `${r.diferencia > 0 ? 'Sobran' : 'Faltan'} <b>${eur(Math.abs(r.diferencia))}</b>.` : '', r.faltan ? `${r.faltan === 1 ? 'Hay <b>1 documento</b>' : `Hay <b>${r.faltan} documentos</b>`} sin volver.` : ''].filter(Boolean).join('<br>')}</p><p>La hoja queda en «Por aclarar». Cierra esta ventana para revisarla, o fuerza el cierre${oblig ? ' explicando el motivo' : ''}.</p><label>Motivo${oblig ? ' *' : ' (opcional)'}<textarea name="m" rows="3" ${oblig ? 'required' : ''}></textarea></label>`, 'Cerrar con discrepancia', async d => { await q(sb.rpc('cerrar_hoja', { p_hoja: id, p_forzar: true, p_motivo: d.m })); await re(); aviso('Hoja cerrada con discrepancia'); });
  }
  async function re() {
    const antes = h.estado; await lee(); if (v !== vista) return; if (!h) return ruta();
    if (h.estado !== antes) esqueleto();
    const k = document.activeElement?.dataset?.k; pinta(); if (k) $(`[data-k="${k}"]`)?.focus();
  }
  esqueleto(); pinta();
}

/* ---------- Subir Excel ---------- */
const COL = [['numero', 'Número de documento', 1, 'factura|albaran|numero factura|numero albaran|n factura|n albaran|numero|documento|codigo|num'], ['serie', 'Serie (si va en otra columna)', 0, 'serie|tipo serie'], ['cliente_codigo', 'Código de cliente', 0, 'codigo cliente|cod cliente|cod. cliente|codcli|n cliente|cliente'], ['cliente_nombre', 'Nombre de cliente', 0, 'nombre cliente|nombre comercial|razon social|nombre'], ['fecha', 'Fecha', 0, 'fecha|fecha factura|fecha albaran|fecha emision'], ['importe', 'Importe total', 1, 'total|importe total|total factura|total albaran|importe']];
const claveCab = s => plano(s).replace(/[ºª°]/g, '').replace(/\bde\b|\bdel\b/g, ' ').replace(/[\s_]+/g, ' ').trim();
let xlsxP; const conXlsx = () => xlsxP ||= new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'vendor/xlsx.full.min.js'; s.onload = ok; s.onerror = () => { xlsxP = null; no(new Error('No se ha podido cargar el lector de Excel.')); }; document.head.append(s); });
async function verExcel(v) {
  const im = await q(sb.from('documentos_subidas').select('*').order('creado_en', { ascending: false }).limit(15)); if (v !== vista) return;
  app.innerHTML = `<h1>Subir Excel</h1><section class="caja"><h2>Facturas y albaranes del día</h2><p>Sirve para que la app conozca el cliente y el importe de cada documento. Añade los nuevos y actualiza los que ya estén, sin borrar ninguno. Si un día no lo subes, puedes escanear igual y completarlo después.</p><div class="rej"><label>Qué contiene el archivo<select id="tipo"><option value="factura">Facturas</option><option value="albaran">Albaranes</option></select></label><label>Archivo de Excel<input type="file" id="arch" accept=".xlsx,.xls,.csv"></label></div></section><div id="paso"></div>
  <section class="caja"><h2>Últimas subidas</h2>${im.length ? `<div class="tab"><table><thead><tr><th>Cuándo</th><th>Quién</th><th>Archivo</th><th class="n">Documentos</th><th class="n">Importe</th></tr></thead><tbody>${im.map(i => `<tr><td>${fhora(i.creado_en)}</td><td>${esc(nom(usuarios, i.usuario_id))}</td><td>${esc(i.archivo)}</td><td class="n">${num(i.filas, 0)}</td><td class="n">${eur(i.importe)}</td></tr>`).join('')}</tbody></table></div>` : '<p class="vacio">Todavía no se ha subido nada.</p>'}</section>`;
  const lee = async () => {
    const f = $('#arch').files[0]; if (!f) return; $('#paso').innerHTML = '<p class="caja">Leyendo el archivo…</p>';
    try { await conXlsx(); const wb = XLSX.read(await f.arrayBuffer(), { raw: /\.csv$/i.test(f.name) }); columnas(f.name, wb, wb.SheetNames.find(n => wb.Sheets[n]['!ref']) || wb.SheetNames[0]); }
    catch (e) { $('#paso').innerHTML = `<div class="caja"><div class="error">No se ha podido leer el archivo: ${esc(e.message)}</div></div>`; }
  };
  $('#arch').onchange = lee; $('#tipo').onchange = lee;
}
function columnas(archivo, wb, hoja) {
  const tipo = $('#tipo').value, M = XLSX.utils.sheet_to_json(wb.Sheets[hoja], { header: 1, raw: true, defval: null, blankrows: false }), P = $('#paso');
  if (M.length < 2) { P.innerHTML = '<div class="caja"><div class="error">El archivo no tiene datos.</div></div>'; return; }
  const sin = new Set(COL.flatMap(c => c[3].split('|')).map(claveCab));
  let fc = 0, mejor = -1; M.slice(0, 20).forEach((r, i) => { const n = r.filter(x => typeof x === 'string' && sin.has(claveCab(x))).length; if (n > mejor) { mejor = n; fc = i; } });
  const ancho = M.slice(0, 50).reduce((m, r) => Math.max(m, r.length), 0), cab = Array.from({ length: ancho }, (_, i) => String(M[fc][i] ?? '').trim()), datos = M.slice(fc + 1);
  const guarda = 'hojas-cols-' + tipo; let mem = {}; try { mem = JSON.parse(localStorage.getItem(guarda)) || {}; } catch {}
  const usadas = new Set(), sel = {};
  for (const c of COL) { const k = mem[c[0]] ? cab.indexOf(mem[c[0]]) : -1; if (k >= 0) { sel[c[0]] = k; usadas.add(k); } }
  for (const c of COL) { if (sel[c[0]] != null) continue; for (const s of c[3].split('|')) { const k = cab.findIndex((x, i) => !usadas.has(i) && x && claveCab(x) === claveCab(s)); if (k >= 0) { sel[c[0]] = k; usadas.add(k); break; } } }
  const ej = i => { const r = datos.find(r => r[i] != null && r[i] !== ''); return r ? String(r[i]).slice(0, 24) : ''; };
  P.innerHTML = `<form class="caja col"><h2>${tipo === 'factura' ? 'Facturas' : 'Albaranes'}: comprueba las columnas</h2><p class="gris" style="margin:0">${esc(archivo)}. Indica qué columna del Excel corresponde a cada dato. La próxima vez se recordará.</p>
  ${wb.SheetNames.length > 1 ? `<label>Hoja<select id="hoja">${wb.SheetNames.map(n => `<option${n === hoja ? ' selected' : ''}>${esc(n)}</option>`).join('')}</select></label>` : ''}
  <div class="rej">${COL.map(([k, t, ob]) => `<label>${t}${ob ? ' *' : ''}<select name="${k}"><option value="">No está</option>${cab.map((x, i) => x || ej(i) ? `<option value="${i}"${sel[k] === i ? ' selected' : ''}>${esc(x || 'Columna ' + (i + 1))}${ej(i) ? ` (ej.: ${esc(ej(i))})` : ''}</option>` : '').join('')}</select></label>`).join('')}</div><div class="error" role="alert"></div><div><button class="p">Revisar datos</button></div></form><div id="rev"></div>`;
  const f = $('form', P); if ($('#hoja')) $('#hoja').onchange = e => columnas(archivo, wb, e.target.value);
  $$('select[name]', f).forEach(s => s.onchange = () => $('#rev').innerHTML = '');
  f.onsubmit = e => {
    e.preventDefault(); const er = $('.error', f); er.textContent = ''; const map = {}; for (const c of COL) { const x = f.elements[c[0]].value; if (x !== '') map[c[0]] = +x; }
    const falta = COL.filter(c => c[2] && map[c[0]] == null); if (falta.length) { er.textContent = 'Falta indicar: ' + falta.map(c => c[1].toLowerCase()).join(', ') + '.'; return; }
    try { localStorage.setItem(guarda, JSON.stringify(Object.fromEntries(Object.entries(map).map(([k, i]) => [k, cab[i]])))); } catch {}
    const filas = new Map(), malas = [], choca = new Set();
    datos.forEach((r, i) => {
      const de = k => map[k] == null ? null : r[map[k]], mal = [];
      let n = normNum(de('numero')).replace(/[.,]0+$/, ''); const s = normNum(de('serie')).replace(/[.,]0+$/, '');
      if (n && s && !n.includes('-')) n = s + '-' + n.padStart(6, '0');
      const imp = leeNum(de('importe')), fe = leeFecha(de('fecha'));
      if (!n) mal.push('sin número'); if (n.length > 30) mal.push('número no válido'); if (imp == null) mal.push('sin importe'); if (Number.isNaN(imp)) mal.push('importe no válido');
      if (mal.length) return malas.push([i + fc + 2, mal.join(', '), r.filter(x => x != null && x !== '').slice(0, 4).join(' | ')]);
      const o = { numero: n, tipo, cliente_codigo: normCod(de('cliente_codigo')) || null, cliente_nombre: String(de('cliente_nombre') ?? '').trim() || null, fecha: Number.isNaN(fe) ? null : fe, importe: Math.round(imp * 100) / 100 };
      if (filas.has(n) && filas.get(n).importe !== o.importe) choca.add(n); filas.set(n, o);
    });
    // Un número repetido con importes distintos suele ser un listado por líneas: guardar una línea daría un importe falso
    choca.forEach(n => { filas.delete(n); malas.push(['', 'número repetido con importes distintos', n]); });
    const l = [...filas.values()], raros = l.filter(x => !pareceDoc(x.numero)).length, R = $('#rev');
    R.innerHTML = `<div class="caja col"><h2>Resumen antes de guardar</h2><p style="margin:0"><b style="font-size:24px">${num(l.length, 0)} ${tipo === 'factura' ? 'facturas' : 'albaranes'}</b> · ${eur(suma(l, 'importe'))}</p>${l.length ? `<p class="gris" style="margin:0">Ejemplo: ${esc(l[0].numero)}, ${esc(l[0].cliente_nombre || l[0].cliente_codigo || 'sin cliente')}, ${eur(l[0].importe)}</p>` : ''}
    ${raros ? `<p class="rojo" style="margin:0">${raros} ${raros === 1 ? 'número no tiene' : 'números no tienen'} el formato del código de barras (por ejemplo, 2-201636) y no se ${raros === 1 ? 'reconocerá' : 'reconocerán'} al escanear. Comprueba las columnas de número y serie.</p>` : ''}
    ${malas.length ? `<details><summary class="rojo">${num(malas.length, 0)} filas no se guardarán</summary><div class="tab"><table><tbody>${malas.slice(0, 50).map(m => `<tr><td>${m[0] ? 'Fila ' + m[0] : ''}</td><td>${esc(m[1])}</td><td class="gris">${esc(m[2])}</td></tr>`).join('')}</tbody></table></div></details>` : ''}
    <div class="error" role="alert"></div><div class="fila"><button class="p" id="si" ${l.length ? '' : 'disabled'}>Guardar</button><button id="no">Cancelar</button></div></div>`;
    R.scrollIntoView({ block: 'nearest' }); $('#no').onclick = ruta;
    $('#si').onclick = async ev => { const b = ev.target; b.disabled = true; b.textContent = 'Guardando…'; try { const r = await q(sb.rpc('subir_documentos', { p_archivo: archivo, p_filas: l })); aviso(`Guardados ${r.filas} documentos${r.completados ? `. ${r.completados} de hojas anteriores ya tienen sus datos` : ''}`); await ruta(); } catch (x) { $('.error', R).textContent = x.message; b.disabled = false; b.textContent = 'Reintentar'; } };
  };
}

/* ---------- Repartidores, furgonetas y datáfonos ---------- */
const NOML = { repartidores: ['Repartidores', 'repartidor', 'Nombre'], furgonetas: ['Furgonetas', 'furgoneta', 'Matrícula o nombre'], datafonos: ['Datáfonos', 'datáfono', 'Nombre o número'] };
async function verListas(v) {
  await cargaListas(); if (v !== vista) return;
  app.innerHTML = `<h1>Repartidores y listas</h1>${Object.entries(NOML).map(([k, [t, s]]) => `<section class="caja"><div class="fila entre"><h2>${t}</h2><button data-n="${k}">Añadir ${s}</button></div>${L[k].map(x => `<div class="fila entre" style="border-top:1px solid var(--lin);padding:8px 0;margin-top:8px"><span>${esc(x.nombre)}${x.activo ? '' : ' <span class="etq r">De baja</span>'}</span><button data-ed="${k}:${x.id}">Editar</button></div>`).join('') || '<p class="vacio">Todavía no hay ninguno.</p>'}</section>`).join('')}<p class="gris">Los usuarios se crean en la app de Acciones comerciales y sirven para las dos.</p>`;
  const edita = (k, x) => abrir((x ? 'Editar ' : 'Añadir ') + NOML[k][1], `<label>${NOML[k][2]}<input name="nombre" value="${esc(x?.nombre)}" required></label>${x ? `<label class="ck"><input type="checkbox" name="activo" ${x.activo ? 'checked' : ''}>Activo (si lo desmarcas, deja de salir al elegir)</label>` : ''}`, 'Guardar', async d => { const nombre = d.nombre.trim(); if (!nombre) throw new Error('Escribe un nombre.'); await q(x ? sb.from(k).update({ nombre, activo: !!d.activo }).eq('id', x.id) : sb.from(k).insert({ nombre })); await verListas(vista); });
  $$('[data-n]').forEach(b => b.onclick = () => edita(b.dataset.n));
  $$('[data-ed]').forEach(b => b.onclick = () => { const [k, i] = b.dataset.ed.split(':'); edita(k, L[k].find(x => x.id === +i)); });
}
// Mantiene la lista al día cuando la usan varias personas
const refresca = () => { if (yo && !document.hidden && !dlg.open && (location.hash === '' || location.hash === '#hojas') && document.activeElement?.type !== 'search') verHojas(vista).catch(() => {}); };
setInterval(refresca, 60000); document.addEventListener('visibilitychange', refresca);
sb.auth.onAuthStateChange(ev => { if (ev === 'SIGNED_OUT' && yo) entrar(); });
iniciar();
