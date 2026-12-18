/* Versión GitHub Pages: guarda los datos en Supabase (base de datos compartida, con usuario y contraseña).
 * Reemplaza el almacenamiento de Claude (window.claude) con la misma interfaz, así el resto de la página no cambia.
 * Se configura en config.js (URL del proyecto y clave pública "anon"). Solo se activa fuera de Claude. */
(function () {
  'use strict';
  if (window.claude) return;
  const CFG = window.CP_CONFIG || {};
  if (!CFG.supabaseUrl || !CFG.supabaseAnonKey || !window.supabase) {
    document.addEventListener('DOMContentLoaded', () => { document.body.innerHTML = '<div style="padding:40px;font-family:sans-serif;color:#eee;background:#1a0f1f;min-height:100vh"><h1>Falta configurar Supabase</h1><p>Complete <code>config.js</code> con la URL del proyecto y la clave pública (anon) de Supabase.</p></div>'; });
    return;
  }
  const sb = window.supabase.createClient(CFG.supabaseUrl, CFG.supabaseAnonKey, { auth: { persistSession: true, autoRefreshToken: true, detectSessionInUrl: true } });
  window.__sb = sb;
  const colDe = (path) => path.slice(0, path.lastIndexOf('/'));
  const err = (e) => { const x = new Error(e.message || String(e)); x.code = e.code || 'unavailable'; return x; };
  let sesion = null;
  // Tablas propias de esta página (el proyecto de Supabase es el mismo de Cuentas por pagar, pero datos y usuarios van aparte).
  const T = { docs: 'cp_docs', blobs: 'cp_blobs', perfiles: 'cp_perfiles', miembros: 'cp_miembros' };
  let nombres = {};

  // ── inicio de sesión ──
  const estilos = '#cp-login{position:fixed;inset:0;z-index:999;display:grid;place-items:center;background:#1a0f1f;font-family:system-ui,sans-serif;color:#f3e9f7}#cp-login form{background:#241a2b;border:1px solid #3a2d44;border-radius:14px;padding:28px;width:min(360px,90vw);display:grid;gap:12px}#cp-login h1{font-size:20px;margin:0}#cp-login p{margin:0;color:#b9a9c6;font-size:13px}#cp-login input{padding:10px;border-radius:8px;border:1px solid #3a2d44;background:#120a16;color:#f3e9f7;font-size:15px}#cp-login button{padding:10px;border-radius:8px;border:0;background:#ff8fa3;color:#1a0f1f;font-weight:600;font-size:15px;cursor:pointer}#cp-login .link{background:none;color:#b9a9c6;font-weight:400;font-size:13px;padding:0}#cp-login .msg{color:#ffb4a2;font-size:13px;min-height:1em}#cp-sesion{position:fixed;left:12px;bottom:12px;z-index:50;font-size:12px;color:#b9a9c6;background:#241a2b;border:1px solid #3a2d44;border-radius:10px;padding:6px 10px;max-width:225px}#cp-sesion button{font-size:12px;margin-left:6px;padding:2px 8px}';
  function pantallaLogin(modo) {
    return new Promise((ok) => {
      const st = document.createElement('style'); st.textContent = estilos; document.head.append(st);
      const div = document.createElement('div'); div.id = 'cp-login';
      const pintar = (m) => {
        div.innerHTML = m === 'nueva'
          ? '<form><h1>Nueva contraseña</h1><p>Escriba su nueva contraseña.</p><input type="password" name="p" placeholder="Nueva contraseña" autocomplete="new-password" minlength="8" required><button>Guardar</button><div class="msg"></div></form>'
          : m === 'olvido'
            ? '<form><h1>Recuperar contraseña</h1><p>Le enviaremos un correo para crear una nueva.</p><input type="email" name="e" placeholder="Correo" required><button>Enviar correo</button><button type="button" class="link" data-a="login">Volver</button><div class="msg"></div></form>'
            : '<form><h1>Control presupuestario</h1><p>Provagro Pack SpA · ingrese con su correo y contraseña</p><input type="email" name="e" placeholder="Correo" autocomplete="username" required><input type="password" name="p" placeholder="Contraseña" autocomplete="current-password" required><button>Ingresar</button><button type="button" class="link" data-a="olvido">Olvidé mi contraseña</button><div class="msg"></div></form>';
        const f = div.querySelector('form'), msg = div.querySelector('.msg');
        div.querySelectorAll('[data-a]').forEach((b) => (b.onclick = () => pintar(b.dataset.a)));
        f.onsubmit = async (ev) => {
          ev.preventDefault(); msg.textContent = 'Un momento…';
          try {
            if (m === 'nueva') { const { error } = await sb.auth.updateUser({ password: f.p.value }); if (error) throw error; history.replaceState(null, '', location.pathname); }
            else if (m === 'olvido') { const { error } = await sb.auth.resetPasswordForEmail(f.e.value.trim(), { redirectTo: location.origin + location.pathname }); if (error) throw error; msg.textContent = 'Listo: revise su correo.'; return; }
            else { const { error } = await sb.auth.signInWithPassword({ email: f.e.value.trim(), password: f.p.value }); if (error) throw error; }
            const { data } = await sb.auth.getSession(); sesion = data.session; div.remove(); ok();
          } catch (e) { msg.textContent = /Invalid login/i.test(e.message) ? 'Correo o contraseña incorrectos.' : e.message; }
        };
      };
      pintar(modo);
      const poner = () => document.body.append(div);
      if (document.body) poner(); else document.addEventListener('DOMContentLoaded', poner);
    });
  }
  const listo = (async () => {
    const recuperar = /type=recovery/.test(location.hash);
    const { data } = await sb.auth.getSession();
    sesion = data.session;
    if (recuperar) await new Promise((r) => setTimeout(r, 300)).then(async () => { const s = await sb.auth.getSession(); sesion = s.data.session; });
    if (!sesion || recuperar) await pantallaLogin(recuperar && sesion ? 'nueva' : 'login');
    // Solo entran los correos registrados en la tabla miembros (lista propia de esta página).
    const { data: mi, error: eMi } = await sb.from(T.miembros).select('email,nombre,rol').ilike('email', sesion.user.email).maybeSingle();
    if (eMi || !mi) {
      const msg = eMi ? 'No se pudo verificar el acceso: ' + eMi.message : 'Su correo (' + sesion.user.email + ') no está autorizado. Pida que lo agreguen a los usuarios de esta página (tabla cp_miembros).';
      await sb.auth.signOut();
      await new Promise(() => { const pon = () => { document.body.innerHTML = '<div style="padding:40px;font-family:sans-serif;color:#eee;background:#1a0f1f;min-height:100vh"><h1>Sin acceso</h1><p></p><button onclick="location.reload()">Volver</button></div>'; document.querySelector('p').textContent = msg; }; if (document.body) pon(); else document.addEventListener('DOMContentLoaded', pon); });
    }
    window.__cpRol = mi.rol;
    try { await sb.from(T.perfiles).upsert({ id: sesion.user.id, email: sesion.user.email, nombre: mi.nombre || null }); } catch (e) { /* opcional */ }
    const pie = () => { const d = document.createElement('div'); d.id = 'cp-sesion'; d.textContent = sesion.user.email + (window.__cpRol === 'lector' ? ' (solo lectura)' : ''); const b = document.createElement('button'); b.textContent = 'Salir'; b.onclick = async () => { await sb.auth.signOut(); location.reload(); }; d.append(b); document.body.append(d); };
    if (document.body) pie(); else document.addEventListener('DOMContentLoaded', pie);
  })();

  // ── traspaso desde la versión anterior (archivo de respaldo .json) ──
  window.__cpImportar = async (texto, prog) => {
    const r = JSON.parse(texto);
    if (!r || r.formato !== 'cp-respaldo' || !Array.isArray(r.docs)) throw new Error('El archivo no es un respaldo del control presupuestario.');
    const filas = r.docs.filter((d) => d && typeof d.path === 'string' && d.path.includes('/') && d.data && typeof d.data === 'object')
      .map((d) => ({ path: d.path, col: colDe(d.path), data: d.data, updated_at: new Date().toISOString() }));
    // no reemplaza lo que ya exista en la página nueva
    const existentes = new Set();
    for (let i = 0; ; i += PAG) { const { data, error } = await sb.from(T.docs).select('path').range(i, i + PAG - 1); if (error) throw err(error); (data || []).forEach((x) => existentes.add(x.path)); if (!data || data.length < PAG) break; }
    const nuevas = filas.filter((x) => !existentes.has(x.path));
    for (let i = 0; i < nuevas.length; i += 50) {
      prog && prog('Traspasando ' + Math.min(i + 50, nuevas.length) + ' de ' + nuevas.length + '…');
      const { error } = await sb.from(T.docs).insert(nuevas.slice(i, i + 50)); if (error) throw err(error);
    }
    return nuevas.length;
  };

  // ── base de datos (misma interfaz que la de Claude) ──
  const PAG = 1000;
  function query(col, filters, order, lim) {
    return {
      where: (f, op, v) => query(col, filters.concat([[f, op, v]]), order, lim),
      orderBy: (f, d) => query(col, filters, [f, d || 'asc'], lim),
      limit: (n) => query(col, filters, order, n),
      doc: (id) => docRef(col + '/' + id),
      get: async () => {
        const out = [];
        for (let desde = 0; ; desde += PAG) {
          let q = sb.from(T.docs).select('path,data').eq('col', col);
          filters.forEach(([f, op, v]) => { const c = 'data->>' + f; q = op === '==' ? q.eq(c, String(v)) : op === '>' ? q.gt(c, String(v)) : op === '<' ? q.lt(c, String(v)) : op === '>=' ? q.gte(c, String(v)) : op === '<=' ? q.lte(c, String(v)) : q; });
          q = q.order(order ? 'data->>' + order[0] : 'path', { ascending: !order || order[1] !== 'desc' });
          const n = lim ? Math.min(PAG, lim - out.length) : PAG;
          const { data, error } = await q.range(desde, desde + n - 1);
          if (error) throw err(error);
          data.forEach((r) => out.push(r));
          if (data.length < n || (lim && out.length >= lim)) break;
        }
        const docs = out.map((r) => ({ id: r.path.split('/').pop(), exists: true, data: () => JSON.parse(JSON.stringify(r.data)), metadata: { fromCache: false } }));
        return { docs, size: docs.length, empty: !docs.length, metadata: { fromCache: false } };
      },
    };
  }
  function docRef(path) {
    return {
      id: path.split('/').pop(), path,
      get: async () => { const { data, error } = await sb.from(T.docs).select('data').eq('path', path).maybeSingle(); if (error) throw err(error); return { id: path.split('/').pop(), exists: !!data, data: () => (data ? data.data : undefined), metadata: { fromCache: false } }; },
      set: async (d) => { const { error } = await sb.from(T.docs).upsert({ path, col: colDe(path), data: d, updated_at: new Date().toISOString() }); if (error) throw err(error); },
      update: async (d) => { const g = await docRef(path).get(); await docRef(path).set(Object.assign(g.data() || {}, d)); },
      delete: async () => { const { error } = await sb.from(T.docs).delete().eq('path', path); if (error) throw err(error); },
    };
  }
  const db = { doc: docRef, collection: (c) => query(c, [], null, null) };
  const assets = { upload: async (b) => { const id = 'a' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); const { error } = await sb.from(T.blobs).insert({ id, content: await b.text() }); if (error) throw err(error); return { id, url: '/_blob/' + id }; } };
  const downloads = { save: async ({ filename, data }) => { const blob = data instanceof Blob ? data : new Blob([data]); const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); return { status: 'saved' }; } };
  const user = {
    id: async () => (sesion ? sesion.user.id : ''),
    canEdit: async () => true,
    profiles: async (ids) => { const out = {}; try { const { data } = await sb.from(T.perfiles).select('id,email,nombre').in('id', ids.filter((i) => /^[0-9a-f-]{36}$/.test(i))); (data || []).forEach((p) => (out[p.id] = { name: p.nombre || p.email })); } catch (e) { /* sin perfiles */ } ids.forEach((i) => { if (!out[i]) out[i] = { name: i === 'claude' ? 'Claude' : i }; }); return out; },
  };
  const origFetch = window.fetch.bind(window);
  window.fetch = (u, o) => { const s = String(u); const i = s.indexOf('/_blob/'); if (i >= 0 && !/^https?:\/\/[^/]*supabase/.test(s)) { const id = s.slice(i + 7); return sb.from(T.blobs).select('content').eq('id', id).maybeSingle().then(({ data }) => new Response(data ? data.content : '')); } return origFetch(u, o); };
  window.claude = { use: async (n) => { await listo; return { db, assets, downloads, user }[n] || null; } };
})();
