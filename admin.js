/* Pantalla administrativa: guarda capturas como archivos en pendientes/ del repositorio.
   GitHub Actions las pasa al Excel de OneDrive. El token de GitHub vive cifrado
   (AES-GCM, clave derivada de la contraseña con PBKDF2) en admin/config.json. */
(function () {
  const OWNER = 'LauraKChinchilla', REPO = 'proyecto-porcino-dashboard', API = `https://api.github.com/repos/${OWNER}/${REPO}`;
  const $ = id => document.getElementById(id);
  const qs = (s, r = document) => r.querySelector(s), qsa = (s, r = document) => [...r.querySelectorAll(s)];
  const pad = n => String(n).padStart(2, '0');
  const hoy = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
  const addDays = (d, n) => { const t = new Date(d + 'T12:00:00'); t.setDate(t.getDate() + n); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`; };
  const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const fmtD = d => d ? `${+d.slice(8, 10)} ${MES[+d.slice(5, 7) - 1]}` : '';
  const L = n => 'L ' + Math.round(n || 0).toLocaleString('es-HN');
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const store = { get(k) { try { return localStorage.getItem(k) || sessionStorage.getItem(k); } catch (e) { return null; } },
    set(k, v, persist) { try { (persist ? localStorage : sessionStorage).setItem(k, v); } catch (e) { } },
    del(k) { try { localStorage.removeItem(k); sessionStorage.removeItem(k); } catch (e) { } } };

  let TOKEN = null, DATA = null, CONFIG = null, USER = null;

  function toast(msg, err) { const t = $('toast'); t.textContent = msg; t.className = 'toast show' + (err ? ' err' : ''); clearTimeout(t._h); t._h = setTimeout(() => t.className = 'toast', err ? 6000 : 3500); }

  /* ---------- cifrado ---------- */
  const enc = new TextEncoder(), dec = new TextDecoder();
  const b64 = buf => btoa(String.fromCharCode(...new Uint8Array(buf)));
  const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
  async function clave(pass, salt, iter) {
    const base = await crypto.subtle.importKey('raw', enc.encode(pass), 'PBKDF2', false, ['deriveKey']);
    return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: iter, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
  }
  async function cifrar(texto, pass) {
    const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12)), iter = 310000;
    const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await clave(pass, salt, iter), enc.encode(texto));
    return { v: 1, iter, salt: b64(salt), iv: b64(iv), ct: b64(ct), creado: new Date().toISOString() };
  }
  async function descifrar(cfg, pass) {
    const k = await clave(pass, unb64(cfg.salt), cfg.iter);
    return dec.decode(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(cfg.iv) }, k, unb64(cfg.ct)));
  }

  /* ---------- usuarios ---------- */
  // v1 = un solo token cifrado (configuración original de Laura); v2 = lista de usuarios.
  const usuarios = cfg => cfg.v === 2 ? cfg.usuarios : [{ nombre: 'Laura', admin: true, iter: cfg.iter, salt: cfg.salt, iv: cfg.iv, ct: cfg.ct, creado: cfg.creado }];
  async function entrar(pass) {
    for (const u of usuarios(CONFIG)) { try { const t = await descifrar(u, pass); return { token: t, user: u }; } catch (e) { } }
    throw new Error('Contraseña incorrecta');
  }
  async function guardarConfig(lista, mensaje) {
    const cfg = { v: 2, usuarios: lista };
    const ex = await gh('/contents/admin/config.json'); const sha = ex.ok ? (await ex.json()).sha : undefined;
    const w = await gh('/contents/admin/config.json', { method: 'PUT', body: JSON.stringify({ message: mensaje, content: utf8b64(JSON.stringify(cfg)), sha }) });
    if (!w.ok) throw new Error('No se pudo guardar');
    CONFIG = cfg;
  }

  /* ---------- GitHub ---------- */
  async function gh(path, opts = {}, tok = TOKEN) {
    const r = await fetch(API + path, { ...opts, cache: 'no-store', headers: { Authorization: 'Bearer ' + tok, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28', ...(opts.headers || {}) } });
    if (!r.ok && r.status !== 404) throw new Error(`GitHub respondió ${r.status}`);
    return r;
  }
  const utf8b64 = s => btoa(unescape(encodeURIComponent(s)));

  /* ---------- arranque ---------- */
  async function init() {
    // Primero directo de GitHub (siempre al día); si falla, la copia publicada en Pages (tarda 1–2 min en actualizarse).
    try { const r = await fetch(`${API}/contents/admin/config.json?t=${Date.now()}`, { cache: 'no-store', headers: { Accept: 'application/vnd.github.raw+json' } }); if (r.ok) CONFIG = await r.json(); } catch (e) { }
    if (!CONFIG) { try { const r = await fetch('admin/config.json?t=' + Date.now(), { cache: 'no-store' }); if (r.ok) CONFIG = await r.json(); } catch (e) { } }
    if (!CONFIG) { $('vSetup').hidden = false; return; }
    const guardada = store.get('granja_pass');
    if (guardada) { try { const r = await entrar(guardada); TOKEN = r.token; USER = r.user; return abrir(); } catch (e) { store.del('granja_pass'); } }
    $('vLogin').hidden = false; $('pass').focus();
  }
  $('fLogin').addEventListener('submit', async e => {
    e.preventDefault();
    const p = $('pass').value, btn = qs('button', e.target); btn.disabled = true;
    try { const r = await entrar(p); TOKEN = r.token; USER = r.user; store.set('granja_pass', p, $('recordar').checked); $('vLogin').hidden = true; $('toast').className = 'toast'; abrir(); }
    catch (err) { toast('Contraseña incorrecta', true); }
    btn.disabled = false;
  });
  $('fSetup').addEventListener('submit', async e => {
    e.preventDefault();
    const tok = $('sToken').value.trim(), p = $('sPass').value, p2 = $('sPass2').value, nombre = $('sNombre').value.trim(), btn = qs('button', e.target);
    if (p !== p2) return toast('Las contraseñas no coinciden', true);
    btn.disabled = true;
    try {
      const r = await gh('', {}, tok); const repo = await r.json();
      if (!r.ok || !repo.permissions || !repo.permissions.push) throw new Error('El token no tiene permiso de escritura en el repositorio');
      const cfg = { v: 2, usuarios: [{ nombre, admin: true, ...(await cifrar(tok, p)) }] };
      const ex = await gh('/contents/admin/config.json', {}, tok); const sha = ex.ok ? (await ex.json()).sha : undefined;
      const w = await gh('/contents/admin/config.json', { method: 'PUT', body: JSON.stringify({ message: 'Configurar pantalla de captura', content: utf8b64(JSON.stringify(cfg)), sha }) }, tok);
      if (!w.ok) throw new Error('No se pudo guardar la configuración');
      CONFIG = cfg; TOKEN = tok; USER = cfg.usuarios[0]; store.set('granja_pass', p, false);
      $('sToken').value = ''; $('vSetup').hidden = true; toast('Configuración guardada'); abrir();
    } catch (err) { toast(err.message, true); }
    btn.disabled = false;
  });
  $('salir').addEventListener('click', () => { store.del('granja_pass'); TOKEN = null; location.reload(); });

  async function abrir() {
    $('vApp').hidden = false; $('whoBox').hidden = false;
    $('usuario').textContent = USER.nombre;
    $('vUsuarios').hidden = !USER.admin; if (USER.admin) pintarUsuarios();
    qsa('input[type=date]').forEach(i => { if (!i.value && i.name !== 'refuerzo' && i.name !== 'vence') i.value = hoy(); });
    try { DATA = await (await fetch('data.json?t=' + Date.now(), { cache: 'no-store' })).json(); } catch (e) { DATA = {}; }
    llenarListas(); tipoDinero(); pintarConteo(); refrescar(); setInterval(refrescar, 20000);
  }
  const quien = () => USER ? USER.nombre : 'sin nombre';

  /* ---------- administrar usuarios ---------- */
  function pintarUsuarios() {
    $('listaUsuarios').innerHTML = usuarios(CONFIG).map(u => `<div class="item"><div><b>${esc(u.nombre)}</b>${u.admin ? ' <span class="badge good">administra</span>' : ''}${u.nombre === USER.nombre ? ' <span class="muted">(tú)</span>' : ''}</div>${u.nombre === USER.nombre ? '' : `<button type="button" data-quitar="${esc(u.nombre)}">Quitar</button>`}</div>`).join('');
  }
  $('fNuevoUsuario').addEventListener('submit', async e => {
    e.preventDefault(); const f = e.target, btn = qs('button', f);
    const nombre = f.nombre.value.trim(), p = f.pass.value;
    if (p !== f.pass2.value) return toast('Las contraseñas no coinciden', true);
    const lista = usuarios(CONFIG);
    if (lista.some(u => u.nombre.toLowerCase() === nombre.toLowerCase())) return toast('Ya existe un usuario con ese nombre', true);
    btn.disabled = true;
    try {
      try { await entrar(p); btn.disabled = false; return toast('Esa contraseña ya la usa otro usuario; elige otra', true); } catch (x) { }
      await guardarConfig([...lista, { nombre, admin: f.admin.checked, ...(await cifrar(TOKEN, p)) }], `Agregar usuario ${nombre}`);
      f.reset(); pintarUsuarios(); toast(`Usuario ${nombre} creado ✓`);
    } catch (err) { toast(err.message, true); }
    btn.disabled = false;
  });
  document.addEventListener('click', async e => {
    const b = e.target.closest('[data-quitar]'); if (!b) return;
    if (!USER.admin) return;
    if (!b.dataset.ok) { b.dataset.ok = 1; b.textContent = '¿Seguro? Toca otra vez'; setTimeout(() => { delete b.dataset.ok; b.textContent = 'Quitar'; }, 4000); return; }
    b.disabled = true;
    try { await guardarConfig(usuarios(CONFIG).filter(u => u.nombre !== b.dataset.quitar), `Quitar usuario ${b.dataset.quitar}`); pintarUsuarios(); toast(`Usuario ${b.dataset.quitar} quitado`); }
    catch (err) { toast(err.message, true); b.disabled = false; }
  });
  $('fMiPass').addEventListener('submit', async e => {
    e.preventDefault(); const f = e.target, btn = qs('button', f), p = f.pass.value;
    if (p !== f.pass2.value) return toast('Las contraseñas no coinciden', true);
    btn.disabled = true;
    try {
      const otros = usuarios(CONFIG).filter(u => u.nombre !== USER.nombre);
      for (const u of otros) { try { await descifrar(u, p); throw new Error('Esa contraseña ya la usa otro usuario; elige otra'); } catch (x) { if (x.message.startsWith('Esa')) throw x; } }
      const nuevo = { nombre: USER.nombre, admin: !!USER.admin, ...(await cifrar(TOKEN, p)) };
      await guardarConfig(usuarios(CONFIG).map(u => u.nombre === USER.nombre ? nuevo : u), `Cambiar contraseña de ${USER.nombre}`);
      USER = nuevo; let persist = false; try { persist = !!localStorage.getItem('granja_pass'); } catch (x) { } store.set('granja_pass', p, persist); f.reset(); toast('Contraseña cambiada ✓');
    } catch (err) { toast(err.message, true); }
    btn.disabled = false;
  });

  /* ---------- pestañas ---------- */
  function irA(tab, sub) {
    qsa('#tabs button').forEach(x => x.setAttribute('aria-pressed', x.dataset.t === tab));
    qsa('[data-panel]').forEach(p => p.hidden = p.dataset.panel !== tab);
    if (sub) { const seg = qs(`[data-panel=${tab}] .seg.sub`); qsa('button', seg).forEach(x => x.setAttribute('aria-pressed', x.dataset.s === sub)); qsa('[data-sp]', seg.parentElement).forEach(f => f.hidden = f.dataset.sp !== sub); }
  }
  qsa('#tabs button').forEach(b => b.addEventListener('click', () => { if (EDIT) cancelarEdicion(); irA(b.dataset.t); }));
  qsa('.seg.sub').forEach(seg => qsa('button', seg).forEach(b => b.addEventListener('click', () => {
    if (EDIT) cancelarEdicion();
    qsa('button', seg).forEach(x => x.setAttribute('aria-pressed', x === b));
    qsa('[data-sp]', seg.parentElement).forEach(f => f.hidden = f.dataset.sp !== b.dataset.s);
  })));

  /* ---------- corregir o anular (hasta 1 hora después) ---------- */
  const VENTANA_MIN = 60;
  const DONDE = { dinero: ['dinero'], monta: ['cerdas', 'monta'], parto: ['cerdas', 'parto'], muerte_lechones: ['cerdas', 'muerte_lechones'], venta_lechones: ['cerdas', 'venta_lechones'],
    hato_alta: ['hato', 'hato_alta'], hato_baja: ['hato', 'hato_baja'], engorde: ['hato', 'engorde'], vacuna: ['sanidad', 'vacuna'], medicina: ['sanidad', 'medicina'], concentrado: ['sanidad', 'concentrado'] };
  let EDIT = null, LOG = [], OBJ_PEND = new Set();
  const minutosDesde = iso => (Date.now() - new Date(iso)) / 60000;
  function editable(i) {
    if (i.estado !== 'ok' || !i.cambios || !i.cambios.length || !DONDE[i.tipo] || !USER) return false;
    const dueno = i.dueno || i.quien;
    return minutosDesde(i.inicio || i.creado) < VENTANA_MIN && (dueno === USER.nombre || USER.admin) && !OBJ_PEND.has(i.id);
  }
  function poner(f, k, v) {
    const el = f.elements[k]; if (!el || v == null) return;
    if (el instanceof RadioNodeList && !(el instanceof HTMLSelectElement)) { [...el].forEach(r => r.checked = r.value === v); return; }
    if (el.type === 'checkbox') { el.checked = !!v; return; }
    if (el.tagName === 'SELECT' && ![...el.options].some(o => o.value === String(v))) el.insertAdjacentHTML('beforeend', `<option value="${esc(v)}">${esc(v)}</option>`);
    el.value = v;
  }
  function editar(i) {
    const [tab, sub] = DONDE[i.tipo]; irA(tab, sub);
    const f = qs(`form[data-tipo=${i.tipo}]`), d = { ...i.datos };
    f.reset(); qsa('input[type=date]', f).forEach(x => x.value = '');
    if (i.tipo === 'dinero') { poner(f, 'movimiento', d.movimiento); tipoDinero(); }
    if (i.tipo === 'medicina' && d.vence) d.vence = d.vence.slice(0, 7);
    if (i.tipo === 'venta_lechones') d.conDinero = !!d.monto;
    Object.entries(d).forEach(([k, v]) => poner(f, k, v));
    if (i.tipo === 'dinero') tipoDinero();
    if (f.monto) f.monto.dataset.touched = 1;
    f.dispatchEvent(new Event('change', { bubbles: true }));
    EDIT = { id: i.id, tipo: i.tipo, resumen: i.resumen, form: f };
    const ban = $('editBanner'); ban.hidden = false;
    $('editTxt').innerHTML = `Corrigiendo: <b>${esc(i.resumen)}</b> (de ${esc(i.dueno || i.quien)}). Cambia lo necesario y guarda.`;
    qs('button[type=submit]', f).textContent = 'Guardar corrección';
    ban.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }
  function cancelarEdicion() {
    if (!EDIT) return;
    const b = qs('button[type=submit]', EDIT.form); b.textContent = b.dataset.txt || 'Guardar';
    EDIT.form.reset(); qsa('input[type=date]', EDIT.form).forEach(i => { if (i.name !== 'refuerzo' && i.name !== 'vence') i.value = hoy(); });
    if (EDIT.tipo === 'dinero') tipoDinero();
    EDIT = null; $('editBanner').hidden = true; llenarListas();
  }
  qsa('form[data-tipo] button[type=submit]').forEach(b => b.dataset.txt = b.textContent);

  /* ---------- listas desde data.json ---------- */
  const TIPOS = { Sale: ['Concentrado', 'Sanidad y medicinas', 'Materiales y mantenimiento', 'Flete / comisión', 'Mano de obra', 'Animales', 'Servicios', 'Otro gasto'],
    Entra: ['Venta de lechones', 'Venta de cerdos', 'Aporte de socio', 'Otro ingreso'] };
  function tipoDinero() {
    const f = qs('form[data-tipo=dinero]'); const mv = qs('input[name=movimiento]:checked', f).value;
    const sel = f.tipo, prev = sel.value; sel.innerHTML = TIPOS[mv].map(t => `<option>${t}</option>`).join('');
    if (TIPOS[mv].includes(prev)) sel.value = prev;
    qs('[data-show=aporte]', f).hidden = sel.value !== 'Aporte de socio';
  }
  qsa('form[data-tipo=dinero] input[name=movimiento]').forEach(i => i.addEventListener('change', tipoDinero));
  qs('form[data-tipo=dinero] select[name=tipo]').addEventListener('change', tipoDinero);

  function opts(sel, items, vacio) {
    const prev = sel.value;
    sel.innerHTML = (vacio ? `<option value="">${vacio}</option>` : '') + items.map(i => typeof i === 'string' ? `<option>${esc(i)}</option>` : `<option value="${esc(i.v)}">${esc(i.t)}</option>`).join('');
    if (prev && [...sel.options].some(o => o.value === prev)) sel.value = prev;
  }
  function llenarListas() {
    const D = DATA || {};
    const hato = D.hato || [];
    const activas = hato.filter(h => /^activ/i.test(h.estado || 'Activa'));
    const cerdas = [...new Set([...activas.filter(h => !/verraco/i.test(h.tipo)).map(h => h.codigo), ...(D.celos || []).map(c => c.cerda), ...(D.partos || []).map(p => p.cerda)])].filter(Boolean);
    const verracos = [...new Set([...activas.filter(h => /verraco/i.test(h.tipo)).map(h => h.codigo), 'Inseminación'])];
    qsa('select[data-list=cerdas]').forEach(s => opts(s, cerdas));
    qsa('select[data-list=verracos]').forEach(s => opts(s, verracos, '—'));
    const camadas = (D.lechones || []).map(l => ({ c: l.cerdas[0], f: l.fecha, q: (l.vivos || 0) - (l.muertes || 0) - (l.ventas || 0) })).filter(l => l.q > 0);
    qsa('select[data-list=camadas]').forEach(s => opts(s, camadas.map(l => ({ v: l.c, t: `${l.c} · parto ${fmtD(l.f)} · quedan ${l.q}` }))));
    qsa('select[data-list=hatoActivos]').forEach(s => opts(s, activas.map(h => ({ v: h.codigo, t: `${h.codigo} · ${h.tipo}` }))));
    const lotes = [...new Set((D.engorde || []).map(m => m.lote))];
    qsa('select[data-list=lotes]').forEach(s => { opts(s, [...lotes, { v: '__nuevo', t: 'Lote nuevo…' }]); s.dispatchEvent(new Event('change')); });
    $('dlCerdas').innerHTML = [...cerdas, ...lotes].map(c => `<option value="${esc(c)}">`).join('');
    $('dlProductos').innerHTML = ['Farrowsure', 'E. coli (Porcilis Coliclos)', 'Porcilis PCV', 'Ferricol 200', 'Collzuril', 'Minoxel LA', 'Apetovit', 'Desparasitante', 'Vitaminas', ...(D.medicamentos || []).map(m => m.nombre)].map(c => `<option value="${esc(c)}">`).join('');
    $('dlMedicinas').innerHTML = (D.medicamentos || []).map(m => `<option value="${esc(m.nombre)}">`).join('');
    $('dlConcentrados').innerHTML = (D.concentrado || []).map(m => `<option value="${esc(m.tipo)}">`).join('');
    const precio = (D.costo && D.costo.precio) || 2300;
    const fv = qs('form[data-tipo=venta_lechones]'); if (!fv.precio.value) fv.precio.value = precio;
    hints();
  }
  function hints() {
    const D = DATA || {};
    const fm = qs('form[data-tipo=monta]'), fp = qs('form[data-tipo=parto]');
    const c1 = fm.cerda.value, pend = (D.celos || []).filter(c => c.cerda === c1);
    qs('[data-hint=monta]', fm).innerHTML = fm.fecha.value ? `Parto esperado: <b>${fmtD(addDays(fm.fecha.value, 114))}</b>` + (pend.length ? ` · Ojo: la ${esc(c1)} ya tiene una monta sin parto (${fmtD(pend[pend.length - 1].monta)}).` : '') : '';
    const c2 = fp.cerda.value, p2 = (D.celos || []).filter(c => c.cerda === c2);
    qs('[data-hint=parto]', fp).innerHTML = p2.length ? `Se anotará en la monta del <b>${fmtD(p2[p2.length - 1].monta)}</b> (parto esperado ${fmtD(p2[p2.length - 1].partoEsperado)}).` : `La ${esc(c2)} no tiene monta pendiente: se creará una fila nueva.`;
    const fmd = qs('form[data-tipo=medicina]'), m = (D.medicamentos || []).find(x => (x.nombre || '').toLowerCase() === fmd.nombre.value.trim().toLowerCase());
    qs('[data-hint=medicina]', fmd).innerHTML = m ? `Hay <b>${m.cantidad ?? 0}</b> frasco(s) según el Excel.` : (fmd.nombre.value ? 'Medicina nueva: se agregará a Bodega.' : '');
    const fc = qs('form[data-tipo=concentrado]'), k = (D.concentrado || []).find(x => (x.tipo || '').toLowerCase() === fc.tipo.value.trim().toLowerCase());
    qs('[data-hint=concentrado]', fc).innerHTML = k ? `Hay <b>${k.bolsas ?? 0}</b> bolsa(s) según el Excel.` : (fc.tipo.value ? 'Concentrado nuevo: se agregará a Bodega.' : '');
  }
  document.addEventListener('input', e => { if (e.target.closest('form[data-tipo]')) hints(); });
  document.addEventListener('change', e => { if (e.target.closest('form[data-tipo]')) hints(); });
  // venta de lechones: total automático
  (() => { const f = qs('form[data-tipo=venta_lechones]'); const calc = () => { if (f.cantidad.value && f.precio.value && !f.monto.dataset.touched) f.monto.value = f.cantidad.value * f.precio.value; };
    f.cantidad.addEventListener('input', calc); f.precio.addEventListener('input', calc); f.monto.addEventListener('input', () => f.monto.dataset.touched = 1); })();
  // hato baja: precio solo si vendida
  (() => { const f = qs('form[data-tipo=hato_baja]'); const s = () => qs('[data-show=ventaHato]', f).hidden = f.estado.value !== 'Vendida'; f.estado.addEventListener('change', s); s(); })();
  // engorde: lote nuevo y monto
  (() => { const f = qs('form[data-tipo=engorde]'); const s = () => { qs('[data-show=loteNuevo]', f).hidden = f.lote.value !== '__nuevo'; qs('[data-show=montoEng]', f).hidden = !['Venta', 'Compra'].includes(f.movimiento.value); };
    f.lote.addEventListener('change', s); f.movimiento.addEventListener('change', s); s(); })();
  // refuerzo rápido
  qsa('[data-ref]').forEach(a => a.addEventListener('click', e => { e.preventDefault(); const f = a.closest('form'); f.refuerzo.value = addDays(f.fecha.value || hoy(), +a.dataset.ref); }));

  /* ---------- conteo de animales ---------- */
  function pintarConteo() {
    const D = DATA || {}, T = hoy(), f = $('fConteo');
    if (!f.fecha.value) f.fecha.value = T;
    const filas = [];
    const camadas = (D.lechones || []).map(l => ({ cerda: l.cerdas[0], fecha: l.fecha, q: (l.vivos || 0) - (l.muertes || 0) - (l.ventas || 0) }))
      .filter(l => l.q > 0 || (new Date(T) - new Date(l.fecha)) / 864e5 < 90);
    if (camadas.length) { filas.push({ g: 'Lechones (por camada)' }); camadas.forEach(l => filas.push({ grupo: 'lechones', id: l.cerda, txt: `Camada de la ${l.cerda} <span class="muted">· parió ${fmtD(l.fecha)}</span>`, excel: l.q })); }
    const lotes = {}; (D.engorde || []).forEach(m => { const l = lotes[m.lote] = lotes[m.lote] || 0; const q = m.cantidad || 0, mv = (m.movimiento || '').toLowerCase(); lotes[m.lote] = l + (/compra|paso/.test(mv) ? q : /venta|muerte/.test(mv) ? -q : 0); });
    if (Object.keys(lotes).length) { filas.push({ g: 'Cerdos de engorde' }); Object.entries(lotes).forEach(([k, v]) => filas.push({ grupo: 'engorde', id: k, txt: k, excel: v })); }
    const act = (D.hato || []).filter(h => /^activ/i.test(h.estado || 'Activa'));
    filas.push({ g: 'Pie de cría' });
    filas.push({ grupo: 'cerdas', id: 'Cerdas', txt: 'Cerdas (incluye reemplazo)', excel: act.filter(h => !/verraco/i.test(h.tipo)).length });
    filas.push({ grupo: 'verracos', id: 'Verracos', txt: 'Verracos', excel: act.filter(h => /verraco/i.test(h.tipo)).length });
    $('tConteo').innerHTML = '<thead><tr><th>Qué se cuenta</th><th class="num">Según el Excel hay</th><th class="num">Contados</th><th class="num">Diferencia</th><th>¿Por qué?</th></tr></thead><tbody>' +
      filas.map((r, i) => r.g ? `<tr class="grupo"><td colspan="5">${r.g}</td></tr>` :
        `<tr data-i="${i}"><td>${r.txt}</td><td class="num"><b>${r.excel}</b></td><td class="num"><input type="number" min="0" step="1" inputmode="numeric" data-c="${i}"></td><td class="num" data-d="${i}"></td><td data-m="${i}"></td></tr>`).join('') + '</tbody>';
    $('tConteo')._filas = filas;
    qsa('#tConteo input[data-c]').forEach(inp => inp.addEventListener('input', () => motivoConteo(+inp.dataset.c)));
  }
  function motivoConteo(i) {
    const r = $('tConteo')._filas[i], inp = qs(`#tConteo input[data-c="${i}"]`), dcell = qs(`[data-d="${i}"]`), mcell = qs(`[data-m="${i}"]`);
    if (inp.value === '') { dcell.innerHTML = ''; mcell.innerHTML = ''; resumenConteo(); return; }
    const dif = +inp.value - r.excel;
    dcell.innerHTML = dif === 0 ? '<span class="dif-ok">✓ cuadra</span>' : `<span class="${dif < 0 ? 'dif-neg' : 'dif-pos'}">${dif > 0 ? '+' : ''}${dif}</span>`;
    const prev = qs('select', mcell)?.value;
    if (dif === 0) mcell.innerHTML = '';
    else if (dif < 0 && (r.grupo === 'lechones' || r.grupo === 'engorde')) mcell.innerHTML = `<select data-mo="${i}"><option value="murieron">Se murieron</option><option value="vendieron">Se vendieron (no estaba anotado)</option><option value="error">Estaba mal anotado</option></select>`;
    else if (r.grupo === 'cerdas' || r.grupo === 'verracos') mcell.innerHTML = '<span class="muted" style="font-size:12.5px">Usa "Entra / Sale un animal" en Hato y engorde para decir cuál</span>';
    else mcell.innerHTML = '<select data-mo="' + i + '"><option value="error">Estaba mal anotado</option></select>';
    if (prev && qs('select', mcell)) qs('select', mcell).value = prev;
    resumenConteo();
  }
  function resumenConteo() {
    const filas = $('tConteo')._filas || []; let n = 0, d = 0;
    filas.forEach((r, i) => { const inp = qs(`#tConteo input[data-c="${i}"]`); if (inp && inp.value !== '') { n++; if (+inp.value !== r.excel) d++; } });
    $('conteoResumen').textContent = n ? `${n} contado(s) · ${d} con diferencia` : '';
  }
  $('fConteo').addEventListener('submit', async e => {
    e.preventDefault();
    const f = e.target, filasT = $('tConteo')._filas || [], filas = [];
    filasT.forEach((r, i) => {
      const inp = qs(`#tConteo input[data-c="${i}"]`); if (!inp || inp.value === '') return;
      const mo = qs(`select[data-mo="${i}"]`);
      filas.push({ grupo: r.grupo, id: r.id, que: r.txt.replace(/<[^>]+>/g, ''), excel: r.excel, contados: +inp.value, motivo: mo ? mo.value : (+inp.value === r.excel ? null : 'solo_conteo') });
    });
    if (!filas.length) return toast('Escribe al menos un número en Contados', true);
    const btn = qs('button[type=submit]', f); btn.disabled = true;
    const ahora = new Date(), id = `${ahora.toISOString().replace(/[-:T]/g, '').slice(0, 14)}-${Math.random().toString(36).slice(2, 7)}`;
    const dif = filas.filter(x => x.contados !== x.excel).length;
    const cap = { id, creado: ahora.toISOString(), quien: quien(), tipo: 'conteo', datos: { fecha: f.fecha.value, nota: f.nota.value.trim() || null, filas }, resumen: `Conteo de animales: ${filas.length} contado(s), ${dif} con diferencia` };
    try {
      const r = await gh(`/contents/pendientes/${id}.json`, { method: 'PUT', body: JSON.stringify({ message: cap.resumen, content: utf8b64(JSON.stringify(cap, null, 1)) }) });
      if (!r.ok) throw new Error('No se pudo guardar');
      toast('Conteo guardado ✓ Se pasa al Excel en 1–3 minutos'); f.nota.value = ''; pintarConteo(); resumenConteo(); refrescar();
    } catch (err) { toast('No se guardó: ' + err.message, true); }
    btn.disabled = false;
  });

  /* ---------- enviar ---------- */
  function datos(f) {
    const d = {};
    new FormData(f).forEach((v, k) => { v = String(v).trim(); if (v !== '') d[k] = v; });
    qsa('input[type=checkbox]', f).forEach(c => d[c.name] = c.checked);
    return d;
  }
  function resumen(tipo, d) {
    switch (tipo) {
      case 'dinero': return `${d.movimiento === 'Entra' ? 'Entra' : 'Sale'} ${L(d.monto)} · ${d.tipo} · ${d.descripcion}`;
      case 'monta': return `Monta de la cerda ${d.cerda}${d.verraco ? ' con ' + d.verraco : ''} (${fmtD(d.fecha)})`;
      case 'parto': return `Parto de la ${d.cerda}: ${d.vivos} vivos (${fmtD(d.fecha)})`;
      case 'muerte_lechones': return `Murieron ${d.cantidad} lechón(es) de la ${d.cerda}`;
      case 'venta_lechones': return `Venta de ${d.cantidad} lechones de la ${d.cerda}${d.monto ? ' por ' + L(d.monto) : ''}`;
      case 'hato_alta': return `Entra ${d.tipo || 'cerda'} ${d.codigo}`;
      case 'hato_baja': return `${d.codigo}: ${d.estado}${d.monto ? ' por ' + L(d.monto) : ''}`;
      case 'engorde': return `Engorde ${d.lote}: ${d.movimiento} de ${d.cantidad}${d.monto ? ' por ' + L(d.monto) : ''}`;
      case 'vacuna': return `${d.producto} a ${d.cerda} (${fmtD(d.fecha)})`;
      case 'medicina': return `${d.nombre}: ${d.modo === 'sumar' ? '+' : '='}${d.cantidad} frascos`;
      case 'concentrado': return `${d.tipo}: ${d.modo === 'sumar' ? '+' : '='}${d.cantidad} bolsas`;
    }
    return tipo;
  }
  qsa('form[data-tipo]').forEach(f => f.addEventListener('submit', async e => {
    e.preventDefault();
    const tipo = f.dataset.tipo, d = datos(f);
    if (tipo === 'venta_lechones' && !d.conDinero) delete d.monto;
    if (tipo === 'engorde' && d.lote === '__nuevo') { if (!d.loteNuevo) return toast('Escribe el nombre del lote nuevo', true); d.lote = d.loteNuevo; }
    if (tipo === 'medicina' && d.vence) d.vence = d.vence + '-01';
    if (tipo === 'dinero' && d.tipo !== 'Aporte de socio') { delete d.socio; delete d.tipoAporte; }
    const btn = qs('button[type=submit]', f); btn.disabled = true;
    const ahora = new Date(), id = `${ahora.toISOString().replace(/[-:T]/g, '').slice(0, 14)}-${Math.random().toString(36).slice(2, 7)}`;
    const cap = EDIT && EDIT.tipo === tipo
      ? { id, creado: ahora.toISOString(), quien: quien(), tipo: 'editar', datos: { objetivo: EDIT.id, tipo, datos: d }, resumen: 'Corrección: ' + resumen(tipo, d) }
      : { id, creado: ahora.toISOString(), quien: quien(), tipo, datos: d, resumen: resumen(tipo, d) };
    try {
      const r = await gh(`/contents/pendientes/${id}.json`, { method: 'PUT', body: JSON.stringify({ message: `Captura: ${cap.resumen}`.slice(0, 120), content: utf8b64(JSON.stringify(cap, null, 1)) }) });
      if (!r.ok) throw new Error('No se pudo guardar');
      toast(cap.tipo === 'editar' ? 'Corrección guardada ✓ Se aplica en 1–3 minutos' : 'Guardado ✓ Se pasa al Excel en 1–3 minutos');
      if (cap.tipo === 'editar') { cancelarEdicion(); }
      const keep = ['fecha', 'movimiento', 'cerda', 'lote', 'precio', 'conDinero', 'modo'];
      qsa('input,select,textarea', f).forEach(i => { if (!keep.includes(i.name) && i.type !== 'radio' && i.type !== 'checkbox' && i.tagName !== 'SELECT') i.value = ''; });
      delete (f.monto || {}).dataset?.touched;
      refrescar();
    } catch (err) { toast('No se guardó: ' + err.message + '. Revisa tu conexión e inténtalo de nuevo.', true); }
    btn.disabled = false;
  }));

  /* ---------- listas de pendientes y aplicadas ---------- */
  async function refrescar() {
    if (!TOKEN) return;
    try {
      const r = await gh('/contents/pendientes');
      const arr = r.ok ? (await r.json()).filter(x => x.name.endsWith('.json')) : [];
      const items = await Promise.all(arr.map(async x => { try { const j = await (await gh('/contents/' + x.path, { headers: { Accept: 'application/vnd.github.raw+json' } })).json(); return { ...j, sha: x.sha, path: x.path }; } catch (e) { return { id: x.name, resumen: x.name, sha: x.sha, path: x.path }; } }));
      items.sort((a, b) => (a.creado || '') < (b.creado || '') ? 1 : -1);
      OBJ_PEND = new Set(items.filter(i => i.datos && i.datos.objetivo).map(i => i.datos.objetivo));
      $('pend').innerHTML = items.length ? items.map(i => `<div class="item"><div>${esc(i.resumen)}<div class="m">${esc(i.quien || '')} · ${i.creado ? new Date(i.creado).toLocaleString('es-HN', { dateStyle: 'short', timeStyle: 'short' }) : ''}</div></div><button type="button" data-del="${esc(i.path)}" data-sha="${esc(i.sha)}">Borrar</button></div>`).join('') : '<p class="muted" style="font-size:13px">Nada pendiente.</p>';
    } catch (e) { $('pend').innerHTML = '<p class="muted" style="font-size:13px">No se pudo consultar.</p>'; }
    try {
      const r = await gh('/contents/capturas.json', { headers: { Accept: 'application/vnd.github.raw+json' } });
      const log = r.ok ? await r.json() : [];
      LOG = log; pintarHechas();
    } catch (e) { }
  }
  function pintarHechas() {
    const icono = i => i.estado === 'ok' ? '✓' : i.estado === 'corregido' ? '✎' : i.estado === 'anulado' ? '⊘' : '<b style="color:var(--bad)">✗</b>';
    const nota = i => i.estado === 'ok' ? '' : i.estado === 'corregido' ? ' · corregido después' : i.estado === 'anulado' ? ' · anulado' : ' · ' + esc(i.mensaje);
    $('hechas').innerHTML = LOG.length ? LOG.slice(0, 20).map(i => {
      const ed = editable(i), resta = Math.max(1, Math.ceil(VENTANA_MIN - minutosDesde(i.inicio || i.creado)));
      return `<div class="item"><div style="${i.estado === 'anulado' || i.estado === 'corregido' ? 'opacity:.6' : ''}">${icono(i)} ${esc(i.resumen || i.tipo)}<div class="m">${esc(i.quien || '')} · ${new Date(i.aplicado).toLocaleString('es-HN', { dateStyle: 'short', timeStyle: 'short' })}${nota(i)}${ed ? ` · se puede corregir ${resta} min más` : ''}</div></div>${ed ? `<div style="display:flex;gap:6px;flex-shrink:0"><button type="button" data-editar="${esc(i.id)}" style="color:var(--text)">Editar</button><button type="button" data-anular="${esc(i.id)}">Anular</button></div>` : ''}</div>`;
    }).join('') : '<p class="muted" style="font-size:13px">Todavía no hay capturas.</p>';
  }
  setInterval(() => { if (LOG.length) pintarHechas(); }, 30000);
  $('cancelEdit').addEventListener('click', cancelarEdicion);
  document.addEventListener('click', async e => {
    const be = e.target.closest('[data-editar]');
    if (be) { const i = LOG.find(x => x.id === be.dataset.editar); if (i && editable(i)) editar(i); return; }
    const ba = e.target.closest('[data-anular]');
    if (ba) {
      const i = LOG.find(x => x.id === ba.dataset.anular); if (!i || !editable(i)) return;
      if (!ba.dataset.ok) { ba.dataset.ok = 1; ba.textContent = '¿Seguro?'; setTimeout(() => { delete ba.dataset.ok; ba.textContent = 'Anular'; }, 4000); return; }
      ba.disabled = true;
      const ahora = new Date(), id = `${ahora.toISOString().replace(/[-:T]/g, '').slice(0, 14)}-${Math.random().toString(36).slice(2, 7)}`;
      const cap = { id, creado: ahora.toISOString(), quien: quien(), tipo: 'anular', datos: { objetivo: i.id }, resumen: 'Anular: ' + (i.resumen || i.tipo) };
      try { const r = await gh(`/contents/pendientes/${id}.json`, { method: 'PUT', body: JSON.stringify({ message: cap.resumen.slice(0, 120), content: utf8b64(JSON.stringify(cap, null, 1)) }) });
        if (!r.ok) throw new Error(); toast('Se anulará en el Excel en 1–3 minutos'); }
      catch (err) { toast('No se pudo anular; inténtalo de nuevo', true); }
      refrescar(); return;
    }
    const b = e.target.closest('[data-del]'); if (!b) return;
    b.disabled = true;
    try { const r = await gh('/contents/' + b.dataset.del, { method: 'DELETE', body: JSON.stringify({ message: 'Borrar captura', sha: b.dataset.sha }) });
      if (!r.ok) throw new Error(); toast('Captura borrada'); }
    catch (err) { toast('Ya se estaba pasando al Excel o no se pudo borrar', true); }
    refrescar();
  });

  init();
})();
