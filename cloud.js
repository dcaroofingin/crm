/* DCA Roofing · App del vendedor y CRM en Microsoft 365 (SharePoint)
   - Inicio de sesión con la cuenta de Microsoft de DCA (MSAL, redirección).
   - Vendedores: su carpeta en la biblioteca "Vendedores" (datos_vendedor.json, asignaciones.json, expediente/).
   - Oficina (CRM): biblioteca "Oficina" (DCA_CRM_datos.json, Expedientes/, Respaldos/) y lectura de "Vendedores".
   - Sin señal: los cambios quedan en el equipo (bandeja de salida) y se envían solos al volver internet.
   - Si dos equipos guardan el CRM a la vez, no se pisan: se avisa y se elige qué versión conservar. */
(function () {
  'use strict';
  const C = window.DCA_CONFIG || {};
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const S_VEND = ['User.Read', 'Sites.ReadWrite.All'];
  const S_ADMIN = ['User.Read', 'Sites.ReadWrite.All', 'Sites.Manage.All'];
  const CHUNK = 320 * 1024 * 10; // 3.2 MB, múltiplo de 320 KiB
  const SMALL = 3.5 * 1024 * 1024;
  const OFFICE_LIB = 'Oficina', CRM_FILE = 'DCA_CRM_datos.json';
  const H = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
  const APP_ROOT = location.origin + location.pathname.replace(/[^/]*$/, '');
  const IS_CRM = /oficina\.html$/i.test(location.pathname);

  if (!window.msal) { document.addEventListener('DOMContentLoaded', () => { document.body.innerHTML = '<p style="font:16px system-ui;padding:24px">No se pudo cargar el inicio de sesión de Microsoft. Revise su internet y recargue la página.</p>'; }); return; }
  const PCA = new msal.PublicClientApplication({
    auth: {clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: APP_ROOT, postLogoutRedirectUri: APP_ROOT, navigateToLoginRequestUrl: false},
    cache: {cacheLocation: 'localStorage', storeAuthStateInCookie: false}
  });
  let account = null, scopes = S_VEND, pending = 0, flushing = false, lastErr = '', conflict = null;
  const etags = new Map();

  /* ---------- tokens y llamadas a Microsoft Graph ---------- */
  async function token(force) {
    try { return (await PCA.acquireTokenSilent({scopes, account, forceRefresh: !!force})).accessToken; }
    catch (e) {
      if (!navigator.onLine) throw new TypeError('sin internet');
      const code = (e && (e.errorCode || e.name)) || '';
      if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required|no_tokens_found|token_refresh_required/.test(code)) {
        await PCA.acquireTokenRedirect({scopes, account, redirectStartPage: location.href}); await new Promise(() => {});
      }
      throw e;
    }
  }
  async function g(method, url, body, headers) {
    if (!/^https:/.test(url)) url = GRAPH + url;
    for (let i = 0; i < 4; i++) {
      const h = Object.assign({Authorization: 'Bearer ' + await token(i === 1)}, headers || {});
      let b = body;
      if (body && !(body instanceof Blob) && typeof body === 'object') { b = JSON.stringify(body); h['Content-Type'] = 'application/json'; }
      const r = await fetch(url, {method, headers: h, body: b});
      if (r.status === 401 && i === 0) continue;
      if ((r.status === 429 || r.status === 503 || r.status === 504) && i < 3) { await new Promise(s => setTimeout(s, 1000 * (Number(r.headers.get('Retry-After')) || 2 ** i))); continue; }
      return r;
    }
  }
  async function gj(method, url, body) {
    const r = await g(method, url, body);
    if (!r.ok) { let m = ''; try { m = (await r.json()).error.message; } catch (e) { /**/ } const err = new Error(`SharePoint ${r.status}${m ? ': ' + m : ''}`); err.status = r.status; throw err; }
    return r.status === 204 ? null : r.json();
  }
  const enc = p => p.split('/').map(encodeURIComponent).join('/');
  const itemUrl = (base, path) => `${base}:/${enc(path)}:`;
  const ekey = (base, path) => base + '|' + path;

  /* ---------- bandeja de salida sin señal (IndexedDB) ---------- */
  function odb() {
    return new Promise((res, rej) => { const r = indexedDB.open('dcaCloud', 1); r.onupgradeneeded = () => r.result.createObjectStore('outbox'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
  }
  const okey = (base, path) => (account ? account.localAccountId : '') + '|' + base + '|' + path;
  const OB = {
    async set(base, path, blob, cond) { const d = await odb(); await new Promise(r => { const t = d.transaction('outbox', 'readwrite'); t.objectStore('outbox').put({base, path, blob, cond: !!cond, at: Date.now()}, okey(base, path)); t.oncomplete = r; t.onerror = r; }); },
    async get(base, path) { try { const d = await odb(); return await new Promise(r => { const q = d.transaction('outbox').objectStore('outbox').get(okey(base, path)); q.onsuccess = () => r(q.result || null); q.onerror = () => r(null); }); } catch (e) { return null; } },
    async del(base, path) { try { const d = await odb(); await new Promise(r => { const t = d.transaction('outbox', 'readwrite'); t.objectStore('outbox').delete(okey(base, path)); t.oncomplete = r; t.onerror = r; }); } catch (e) { /**/ } },
    async all() {
      try { const d = await odb(); const pre = (account ? account.localAccountId : '') + '|';
        return await new Promise(r => { const out = [], q = d.transaction('outbox').objectStore('outbox').openCursor();
          q.onsuccess = () => { const c = q.result; if (c) { if (String(c.key).startsWith(pre)) out.push(c.value); c.continue(); } else r(out.sort((a, b) => a.at - b.at)); }; q.onerror = () => r(out); });
      } catch (e) { return []; }
    }
  };
  class Conflict extends Error {}
  async function upload(base, path, blob, cond) {
    const hdr = {}, et = cond ? etags.get(ekey(base, path)) : null;
    if (cond) hdr['If-Match'] = et || '*';
    let item;
    if (blob.size <= SMALL) {
      let r = await g('PUT', itemUrl(base, path) + '/content', blob, Object.assign({'Content-Type': blob.type || 'application/octet-stream'}, hdr));
      if (r.status === 412 && cond && !et) r = await g('PUT', itemUrl(base, path) + '/content', blob, {'Content-Type': blob.type || 'application/octet-stream'}); // el archivo aún no existía
      if (r.status === 412) throw new Conflict('Cambiado desde otro equipo');
      if (!r.ok) throw new Error('SharePoint ' + r.status);
      item = await r.json().catch(() => null);
    } else {
      const sr = await g('POST', itemUrl(base, path) + '/createUploadSession', {item: {'@microsoft.graph.conflictBehavior': 'replace'}}, et ? {'If-Match': et} : {});
      if (sr.status === 412) throw new Conflict('Cambiado desde otro equipo');
      if (!sr.ok) throw new Error('SharePoint ' + sr.status);
      const s = await sr.json();
      for (let off = 0; off < blob.size; off += CHUNK) {
        const part = blob.slice(off, Math.min(off + CHUNK, blob.size));
        const r = await fetch(s.uploadUrl, {method: 'PUT', headers: {'Content-Range': `bytes ${off}-${off + part.size - 1}/${blob.size}`}, body: part});
        if (!r.ok && r.status !== 202) throw new Error('SharePoint ' + r.status);
        if (r.status === 200 || r.status === 201) item = await r.json().catch(() => null);
      }
    }
    if (item && item.eTag) etags.set(ekey(base, path), item.eTag);
  }
  // Un archivo a la vez: dos guardados seguidos del mismo archivo esperan su turno (si no, el segundo usa una versión vieja y parece un conflicto)
  const locks = new Map();
  function withLock(k, fn) { const prev = locks.get(k) || Promise.resolve(); const p = prev.then(fn, fn); locks.set(k, p.catch(() => {})); return p; }
  async function countPending() { pending = (await OB.all()).length; refreshUi(); }
  function put(base, path, blob, cond) { return withLock(ekey(base, path), () => put1(base, path, blob, cond)); }
  async function put1(base, path, blob, cond) {
    try {
      if (!navigator.onLine) throw new TypeError('sin internet');
      await upload(base, path, blob, cond); await OB.del(base, path); lastErr = '';
    } catch (e) {
      if (e instanceof Conflict) { await OB.set(base, path, blob, cond); showConflict(base, path); }
      else { await OB.set(base, path, blob, cond); lastErr = navigator.onLine ? (e.message || String(e)) : ''; setTimeout(flush, 20000); }
    }
    await countPending();
  }
  async function flush() {
    if (flushing || !account || !navigator.onLine || conflict) return;
    flushing = true;
    try {
      for (const it of await OB.all()) {
        try { await withLock(ekey(it.base, it.path), async () => { const cur = await OB.get(it.base, it.path); if (!cur) return; await upload(cur.base, cur.path, cur.blob, cur.cond); if ((await OB.get(it.base, it.path) || {}).at === cur.at) await OB.del(it.base, it.path); }); lastErr = ''; }
        catch (e) { if (e instanceof Conflict) { showConflict(it.base, it.path); break; } lastErr = e.message || String(e); break; }
      }
    } finally { flushing = false; await countPending(); }
  }
  function refreshUi() {
    try { if (typeof window.saveStatus === 'function') window.saveStatus(); } catch (e) { /**/ }
    try { if (typeof window.updateSaveStatus === 'function') window.updateSaveStatus(); } catch (e) { /**/ }
  }

  /* ---------- carpeta en SharePoint con la misma forma que una carpeta local ---------- */
  class GFile {
    constructor(base, path, name, opts) { this.base = base; this.path = path; this.name = name; this.kind = 'file'; this.cond = !!(opts && opts.cond); }
    async queryPermission() { return 'granted'; }
    async requestPermission() { return 'granted'; }
    async getFile() {
      const p = await OB.get(this.base, this.path);
      if (p) return new File([p.blob], this.name, {type: p.blob.type});
      const r = await g('GET', itemUrl(this.base, this.path) + '/content');
      if (r.status === 404) throw new DOMException('No existe', 'NotFoundError');
      if (!r.ok) throw new Error('SharePoint ' + r.status);
      const b = await r.blob(); return new File([b], this.name, {type: b.type});
    }
    async createWritable() {
      const parts = [], self = this;
      return {async write(d) { parts.push(d && d.data !== undefined ? d.data : d); }, async close() { await put(self.base, self.path, new Blob(parts, {type: parts[0] && parts[0].type || ''}), self.cond); }, async abort() { /**/ }};
    }
  }
  class GDir {
    constructor(base, rel, name) { this.base = base; this.rel = rel; this.name = name; this.kind = 'directory'; }
    p(n) { return (this.rel ? this.rel + '/' : '') + n; }
    async queryPermission() { return 'granted'; }
    async requestPermission() { return 'granted'; }
    async getDirectoryHandle(n) { return new GDir(this.base, this.p(n), n); }
    async getFileHandle(n, o) {
      const path = this.p(n);
      if (!(o && o.create)) {
        if (await OB.get(this.base, path)) return new GFile(this.base, path, n);
        const r = await g('GET', itemUrl(this.base, path) + '?$select=id');
        if (r.status === 404) throw new DOMException('No existe', 'NotFoundError');
        if (!r.ok) throw new Error('SharePoint ' + r.status);
      }
      return new GFile(this.base, path, n);
    }
    async removeEntry(n) { const path = this.p(n); await OB.del(this.base, path); try { await g('DELETE', itemUrl(this.base, path)); } catch (e) { /**/ } countPending(); }
    async *entries() {
      let url = (this.rel ? itemUrl(this.base, this.rel) : this.base) + '/children?$select=name,folder,file&$top=200';
      while (url) {
        const r = await g('GET', url);
        if (r.status === 404) return;
        if (!r.ok) throw new Error('SharePoint ' + r.status);
        const j = await r.json();
        for (const it of j.value || []) yield [it.name, it.folder ? new GDir(this.base, this.p(it.name), it.name) : new GFile(this.base, this.p(it.name), it.name)];
        url = j['@odata.nextLink'] || null;
      }
    }
  }

  /* ---------- pantallas propias ---------- */
  const CSS = `<style>.cl-wrap{min-height:100vh;display:flex;align-items:center;justify-content:center;background:#F4F5F7;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;padding:20px;box-sizing:border-box}
    .cl-card{background:#fff;border-radius:14px;box-shadow:0 6px 24px rgba(0,0,0,.08);padding:28px;max-width:760px;width:100%;color:#1E2430}
    .cl-card h1{font-size:22px;margin:0 0 6px}.cl-card p{line-height:1.5;color:#4A5262}.cl-btn{display:inline-block;border:0;border-radius:9px;padding:12px 18px;font-size:15px;font-weight:600;cursor:pointer;background:#E9ECF1;color:#1E2430;margin:4px 6px 4px 0;text-decoration:none}
    .cl-pri{background:#1F3864;color:#fff}.cl-card table{width:100%;border-collapse:collapse;margin:10px 0}.cl-card td,.cl-card th{border-bottom:1px solid #E3E6EB;padding:7px 6px;text-align:left;font-size:14px}
    .cl-card input{width:100%;box-sizing:border-box;padding:8px;border:1px solid #C9CED6;border-radius:7px;font-size:14px}.cl-log{background:#F7F8FA;border-radius:8px;padding:10px;font:13px/1.5 ui-monospace,Consolas,monospace;white-space:pre-wrap;max-height:260px;overflow:auto}
    .cl-ok{color:#1B7F4B}.cl-bad{color:#B42318}.cl-help{background:#FFF8E6;border:1px solid #F1DB9C;border-radius:9px;padding:10px 12px;font-size:14px;line-height:1.5;margin-top:12px}textarea.cl-cfg{width:100%;height:170px;font:12px ui-monospace,Consolas,monospace}
    #clConflict{position:fixed;left:50%;top:12px;transform:translateX(-50%);z-index:99999;max-width:640px;width:calc(100% - 24px);background:#FFF4E5;border:2px solid #E8772E;border-radius:12px;padding:14px 16px;font:14px/1.45 system-ui,Segoe UI,sans-serif;color:#1E2430;box-shadow:0 8px 30px rgba(0,0,0,.2)}
    #clConflict button{margin:8px 8px 0 0;border:0;border-radius:8px;padding:9px 14px;font-weight:600;cursor:pointer;background:#E9ECF1}#clConflict button.pri{background:#1F3864;color:#fff}</style>`;
  function loginScreen(msg, office) {
    document.body.innerHTML = CSS + `<div class="cl-wrap notr"><div class="cl-card" style="max-width:420px;text-align:center">
      <h1>DCA Roofing</h1><p>${office ? 'CRM de la oficina' : 'App del vendedor'}</p>
      ${msg ? `<p class="cl-bad">${H(msg)}</p>` : ''}
      <button class="cl-btn cl-pri" id="clLogin" style="width:100%">Iniciar sesión con Microsoft</button>
      <p style="font-size:13px">Use su cuenta <b>@dcaroofingin.com</b>.</p></div></div>`;
    document.getElementById('clLogin').onclick = () => PCA.loginRedirect({scopes: office ? S_ADMIN : S_VEND, prompt: 'select_account', state: office ? 'crm' : 'app'});
  }
  function logout() {
    if (pending && !confirm(`Hay ${pending} cambio(s) que todavía no llegan a SharePoint. Si cierra sesión se enviarán la próxima vez que entre con esta cuenta. ¿Cerrar sesión?`)) return;
    PCA.logoutRedirect({account, postLogoutRedirectUri: APP_ROOT});
  }
  function showConflict(base, path) {
    conflict = {base, path};
    if (document.getElementById('clConflict')) return;
    const d = document.createElement('div'); d.id = 'clConflict'; d.className = 'notr';
    d.innerHTML = `<b>⚠️ Los datos del CRM se guardaron desde otro equipo mientras usted trabajaba.</b><br>
      Para no borrar el trabajo de nadie, sus últimos cambios todavía <b>no</b> se subieron. Elija qué hacer:<br>
      <button class="pri" id="clUseRemote">Usar lo más reciente de SharePoint</button><button id="clKeepMine">Subir mis cambios encima</button><button id="clDlMine">⬇ Descargar mi copia</button>
      <div style="font-size:12px;color:#6B7280;margin-top:6px">Si no está seguro: primero “Descargar mi copia”, luego “Usar lo más reciente”.</div>`;
    document.body.appendChild(d);
    document.getElementById('clDlMine').onclick = async () => { const it = await OB.get(base, path); if (it) { const a = document.createElement('a'); a.href = URL.createObjectURL(it.blob); a.download = 'DCA_CRM_mi_copia_' + new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-') + '.json'; a.click(); } };
    document.getElementById('clUseRemote').onclick = async () => {
      if (!confirm('Se cargará la versión de SharePoint y se descartarán sus cambios que no se subieron. ¿Continuar?')) return;
      await OB.del(base, path); try { localStorage.removeItem(window.__CRM_KEY); } catch (e) { /**/ } location.reload();
    };
    document.getElementById('clKeepMine').onclick = async () => {
      if (!confirm('Sus cambios reemplazarán lo que se guardó desde el otro equipo. ¿Continuar?')) return;
      const it = await OB.get(base, path);
      try { etags.delete(ekey(base, path)); if (it) await upload(base, path, it.blob, false); await OB.del(base, path); conflict = null; d.remove(); await countPending(); flush(); }
      catch (e) { alert('No se pudo subir: ' + (e.message || e)); }
    };
  }

  /* ---------- Administración: preparar SharePoint para los vendedores ---------- */
  async function adminScreen() {
    scopes = S_ADMIN;
    const rows = Object.entries(C.vendors || {}).map(([email, v]) => ({email, rep: v.rep}));
    if (!rows.length) rows.push({email: 'sales1@dcaroofingin.com', rep: ''}, {email: 'sales2@dcaroofingin.com', rep: ''});
    const draw = () => {
      document.body.innerHTML = CSS + `<div class="cl-wrap notr"><div class="cl-card">
        <h1>Administración · App del vendedor</h1>
        <p>Sesión: <b>${H(account.username)}</b>.${C.driveId ? ' <a class="cl-btn" href="oficina.html">← Volver al CRM</a>' : ''}</p>
        <h3>Vendedores</h3>
        <p style="font-size:14px">Cada cuenta de vendedor tiene su carpeta. Use nombres generales (<b>Sales 1</b>, <b>Sales 2</b>…): si cambia la persona, la cuenta y el historial se quedan. Para agregar un vendedor nuevo, primero cree su cuenta en Microsoft 365 con licencia.</p>
        <table><tr><th>Cuenta</th><th>Nombre (carpeta)</th><th></th></tr>
        ${rows.map((r, i) => `<tr><td><input data-i="${i}" data-k="email" value="${H(r.email)}"></td><td><input data-i="${i}" data-k="rep" value="${H(r.rep)}"></td><td><button class="cl-btn" data-del="${i}">✕</button></td></tr>`).join('')}</table>
        <button class="cl-btn" id="clAdd">＋ Agregar vendedor</button>
        <button class="cl-btn cl-pri" id="clRun">Preparar SharePoint</button>
        <button class="cl-btn" id="clOut">Cerrar sesión</button>
        <div id="clRes"></div></div></div>`;
      document.querySelectorAll('input[data-i]').forEach(el => el.oninput = () => { rows[el.dataset.i][el.dataset.k] = el.value; });
      document.querySelectorAll('[data-del]').forEach(el => el.onclick = () => { rows.splice(+el.dataset.del, 1); draw(); });
      document.getElementById('clAdd').onclick = () => { rows.push({email: '', rep: ''}); draw(); };
      document.getElementById('clOut').onclick = logout;
      document.getElementById('clRun').onclick = () => prepare(rows.filter(r => r.email.trim() && r.rep.trim()));
    };
    draw();
  }
  async function prepare(rows) {
    const out = document.getElementById('clRes'), logs = [];
    const say = (t, cls) => { logs.push(`<span class="${cls || ''}">${H(t)}</span>`); out.innerHTML = `<h3>Resultado</h3><div class="cl-log">${logs.join('\n')}</div>`; };
    if (!rows.length) { say('Agregue al menos un vendedor con cuenta y nombre.', 'cl-bad'); return; }
    const bad = rows.find(r => /[\\/:*?"<>|#%]/.test(r.rep) || !/@dcaroofingin\.com$/i.test(r.email.trim()));
    if (bad) { say(`Revise “${bad.email} / ${bad.rep}”: la cuenta debe terminar en @dcaroofingin.com y el nombre no puede tener \\ / : * ? " < > | # %`, 'cl-bad'); return; }
    try {
      say('Buscando el sitio DCA CRM…');
      const site = await gj('GET', `/sites/${C.siteHost}:${C.sitePath}?$select=id,webUrl`);
      say('✔ Sitio encontrado: ' + site.webUrl, 'cl-ok');
      const drive = await ensureLibrary(site.id, C.library, say);
      const vendors = {};
      for (const r of rows) {
        const email = r.email.trim().toLowerCase(), rep = r.rep.trim();
        const prev = (C.vendors || {})[email];
        let folder = null;
        if (prev && prev.folderId) { const pr = await g('GET', `/drives/${drive.id}/items/${prev.folderId}?$select=id,name`); if (pr.ok) folder = await pr.json(); }
        if (folder && folder.name !== rep) { folder = await gj('PATCH', `/drives/${drive.id}/items/${folder.id}`, {name: rep}); say(`✔ Carpeta renombrada a “${rep}” (se conserva todo lo guardado).`, 'cl-ok'); }
        if (!folder) {
          const fr = await g('GET', `/drives/${drive.id}/root:/${encodeURIComponent(rep)}?$select=id,name`);
          if (fr.ok) { folder = await fr.json(); say(`✔ Carpeta “${rep}” ya existe.`, 'cl-ok'); }
          else {
            folder = await gj('POST', `/drives/${drive.id}/root/children`, {name: rep, folder: {}, '@microsoft.graph.conflictBehavior': 'fail'});
            await gj('POST', `/drives/${drive.id}/items/${folder.id}/children`, {name: 'expediente', folder: {}, '@microsoft.graph.conflictBehavior': 'replace'});
            say(`✔ Carpeta “${rep}” creada.`, 'cl-ok');
          }
        } else if (folder.name === rep) say(`✔ Carpeta “${rep}” ya existe.`, 'cl-ok');
        await gj('POST', `/drives/${drive.id}/items/${folder.id}/invite`, {recipients: [{email}], requireSignIn: true, sendInvitation: false, roles: ['write']});
        say(`✔ ${email} tiene acceso solo a la carpeta “${rep}”.`, 'cl-ok');
        vendors[email] = {rep, folderId: folder.id};
      }
      const cfg = Object.assign({}, C, {driveId: drive.id, vendors});
      const text = `/* Configuración de la App del vendedor DCA Roofing en Microsoft 365.\n   No contiene contraseñas: estos datos son públicos y solo funcionan con cuentas @dcaroofingin.com.\n   Generado por la pantalla de Administración el ${new Date().toLocaleString()}. */\nwindow.DCA_CONFIG = ${JSON.stringify(cfg, null, 2)};\n`;
      say('\nListo. Falta un paso: subir el archivo config.js nuevo a GitHub.', 'cl-ok');
      out.insertAdjacentHTML('beforeend', `<h3>config.js nuevo</h3><textarea class="cl-cfg" readonly>${H(text)}</textarea>
        <button class="cl-btn cl-pri" id="clDl">⬇ Descargar config.js</button>
        <div class="cl-help"><b>Siguiente:</b> en GitHub (repositorio <b>crm</b>) presione <b>Add file → Upload files</b>, suba este <b>config.js</b> (reemplaza al anterior) y presione <b>Commit changes</b>. En 1–2 minutos los vendedores ya pueden entrar.</div>`);
      document.getElementById('clDl').onclick = () => { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], {type: 'text/javascript'})); a.download = 'config.js'; a.click(); };
    } catch (e) { say('✖ ' + (e.message || e), 'cl-bad'); if (e.status === 403) say('Esta cuenta no tiene permiso de administrador en el sitio DCA CRM. Entre con office@dcaroofingin.com.', 'cl-bad'); }
  }
  async function ensureLibrary(siteId, name, say) {
    const drives = (await gj('GET', `/sites/${siteId}/drives?$select=id,name,webUrl`)).value;
    let drive = drives.find(d => d.name === name);
    if (!drive) {
      say && say(`Creando la biblioteca “${name}”…`);
      const list = await gj('POST', `/sites/${siteId}/lists`, {displayName: name, list: {template: 'documentLibrary'}});
      drive = await gj('GET', `/sites/${siteId}/lists/${list.id}/drive?$select=id,name,webUrl`);
      say && say('✔ Biblioteca creada.', 'cl-ok');
    } else say && say(`✔ La biblioteca “${name}” ya existe.`, 'cl-ok');
    return drive;
  }

  /* ---------- arranque común ---------- */
  async function signIn(office) {
    let res = null;
    try { res = await PCA.handleRedirectPromise(); } catch (e) { loginScreen('No se pudo iniciar sesión: ' + (e.errorMessage || e.message || e), office); return null; }
    account = (res && res.account) || PCA.getActiveAccount() || PCA.getAllAccounts()[0] || null;
    if (!account) { loginScreen('', office); return null; }
    PCA.setActiveAccount(account);
    if (res && res.state === 'crm' && !IS_CRM) { location.replace('oficina.html'); return null; }
    return account;
  }
  const vendorOf = () => (C.vendors || {})[String(account.username || '').toLowerCase()];

  /* ---------- App del vendedor (index.html) ---------- */
  async function boot() {
    if (!(await signIn(false))) return null;
    const v = vendorOf();
    const wantAdmin = /[?&]admin=1/.test(location.search);
    if (!v || !C.driveId || wantAdmin) {
      if (!C.driveId || wantAdmin) { await adminScreen(); return null; }
      location.replace('oficina.html'); return null; // cuenta de oficina: va al CRM
    }
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
    return {key: account.localAccountId, rep: v.rep, dir: new GDir(`/drives/${C.driveId}/items/${v.folderId}`, '', 'SharePoint · ' + v.rep)};
  }

  /* ---------- CRM de la oficina (oficina.html) ---------- */
  const savedAtOf = t => { try { const o = JSON.parse(t); return (o && o.meta && o.meta.savedAt) || null; } catch (e) { return null; } };
  async function bootCrm(baseKey) {
    scopes = S_ADMIN;
    if (!(await signIn(true))) return null;
    if (vendorOf()) { location.replace('./'); return null; }
    const key = baseKey + '.' + account.localAccountId; window.__CRM_KEY = key;
    const cacheKey = 'dcaCloud.crm.' + account.localAccountId;
    let ids = null; try { ids = JSON.parse(localStorage.getItem(cacheKey) || 'null'); } catch (e) { /**/ }
    if (navigator.onLine) {
      try {
        const site = await gj('GET', `/sites/${C.siteHost}:${C.sitePath}?$select=id,webUrl`);
        const off = await ensureLibrary(site.id, OFFICE_LIB);
        ids = {siteId: site.id, office: off.id, officeUrl: off.webUrl}; localStorage.setItem(cacheKey, JSON.stringify(ids));
      } catch (e) {
        if (e.status === 403 || e.status === 404) { loginScreen('Esta cuenta no tiene acceso al CRM de la oficina (' + (e.message || e) + '). Entre con office@dcaroofingin.com.', true); return null; }
        if (!ids) { loginScreen('No se pudo conectar con SharePoint: ' + (e.message || e) + '. Revise su internet y recargue.', true); return null; }
      }
    }
    if (!ids) { loginScreen('Sin internet. La primera vez que abre el CRM en este equipo necesita conexión.', true); return null; }
    const base = `/drives/${ids.office}/root`;
    const pend = await OB.get(base, CRM_FILE);
    if (navigator.onLine) {
      try {
        const m = await g('GET', itemUrl(base, CRM_FILE) + '?$select=id,eTag,size');
        if (m.ok) {
          const meta = await m.json(); etags.set(ekey(base, CRM_FILE), meta.eTag);
          if (!pend) {
            const tx = await (await g('GET', itemUrl(base, CRM_FILE) + '/content')).text();
            const local = localStorage.getItem(key), lAt = savedAtOf(local), rAt = savedAtOf(tx);
            if (!local || !lAt || !rAt || rAt >= lAt) localStorage.setItem(key, tx);
          }
        }
      } catch (e) { console.warn('No se pudo leer el CRM de SharePoint', e); }
    }
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
    const st = document.createElement('style');
    st.textContent = `[data-act=linkNew],[data-act=linkOpen],[data-act=unlink],[data-act=reconnect],[data-act=pickExpDir],[data-act=expAllow],[data-act=pickDir],[data-act=unlinkDir],[data-act=pickVendDir],[data-act=prepVend],[data-act=viewOpen],[data-act=dlVendApp],#reconnect{display:none!important}`;
    document.head.appendChild(st);
    return {
      key, officeUrl: ids.officeUrl,
      reps: Object.values(C.vendors || {}).map(v => v.rep),
      fileHandle: new GFile(base, CRM_FILE, 'SharePoint · ' + CRM_FILE, {cond: true}),
      backupDir: new GDir(base, 'Respaldos', 'SharePoint · Oficina/Respaldos'),
      expDir: new GDir(base, 'Expedientes', 'SharePoint · Oficina/Expedientes'),
      vendDir: C.driveId ? new GDir(`/drives/${C.driveId}/root`, '', 'SharePoint · ' + C.library) : null
    };
  }

  function after() {
    countPending(); flush();
    window.addEventListener('online', () => { flush(); refreshUi(); });
    window.addEventListener('offline', refreshUi);
    setInterval(flush, 60000);
  }
  function statusHtml() {
    if (conflict && !document.getElementById('clConflict')) setTimeout(() => conflict && showConflict(conflict.base, conflict.path), 0); // si la pantalla se redibujó, vuelve a mostrar el aviso
    const who = account ? `<br>👤 ${H(account.username)} · <a data-act="logout" style="color:inherit;text-decoration:underline;cursor:pointer">Salir</a>` : '';
    if (conflict) return `<br>⚠️ Cambios en otro equipo: elija versión` + who;
    if (!navigator.onLine) return `<br>📴 Sin señal${pending ? ` · ${pending} por subir` : ''}` + who;
    if (pending) return `<br>⏳ ${pending} por subir${lastErr ? ' (reintentando)' : ''}` + who;
    return `<br>☁️ Todo en SharePoint` + calHtml() + who;
  }

  /* ---------- avisos de actividades: sonido, vibración y notificación ---------- */
  let AC = null;
  const unlock = () => {
    try { AC = AC || new (window.AudioContext || window.webkitAudioContext)(); if (AC.state === 'suspended') AC.resume(); } catch (e) { /**/ }
    try { if ('Notification' in window && Notification.permission === 'default') Notification.requestPermission(); } catch (e) { /**/ }
  };
  document.addEventListener('pointerdown', unlock, {once: true, capture: true});
  function beep() {
    try {
      AC = AC || new (window.AudioContext || window.webkitAudioContext)(); if (AC.state === 'suspended') AC.resume();
      const t = AC.currentTime;
      [0, 0.32, 0.64, 1.3, 1.62, 1.94].forEach(d => {
        const o = AC.createOscillator(), v = AC.createGain(); o.type = 'sine'; o.frequency.value = d < 1 ? 880 : 1046;
        v.gain.setValueAtTime(0.0001, t + d); v.gain.exponentialRampToValueAtTime(0.5, t + d + 0.02); v.gain.exponentialRampToValueAtTime(0.0001, t + d + 0.26);
        o.connect(v); v.connect(AC.destination); o.start(t + d); o.stop(t + d + 0.28);
      });
    } catch (e) { /**/ }
  }
  async function alertAct(title, body, tag) {
    beep();
    try { if (navigator.vibrate) navigator.vibrate([400, 150, 400, 150, 400]); } catch (e) { /**/ }
    try {
      if (!('Notification' in window) || Notification.permission !== 'granted') return;
      const opt = {body, tag, renotify: true, requireInteraction: true, vibrate: [400, 150, 400, 150, 400], icon: 'icon-192.png', badge: 'icon-192.png', data: {url: location.href}};
      const reg = 'serviceWorker' in navigator ? await navigator.serviceWorker.getRegistration() : null;
      if (reg) await reg.showNotification(title, opt); else new Notification(title, opt);
    } catch (e) { /**/ }
  }
  // cada aviso sale una sola vez en este equipo (cada equipo avisa por su cuenta)
  function once(k) {
    let m = {}; try { m = JSON.parse(localStorage.getItem('dcaAvisos') || '{}'); } catch (e) { /**/ }
    if (m[k]) return false;
    const old = Date.now() - 4 * 86400000; Object.keys(m).forEach(x => { if (m[x] < old) delete m[x]; });
    m[k] = Date.now(); try { localStorage.setItem('dcaAvisos', JSON.stringify(m)); } catch (e) { /**/ }
    return true;
  }

  /* ---------- actividades en el calendario de Outlook (recordatorio 30 min antes) ---------- */
  const S_CAL = ['Calendars.ReadWrite'], CAL_PROP = 'String {6f1c2a3e-8b4d-4c1a-9e2f-3d5b7a9c1e04} Name dcaKey', REMIND = 30;
  let calState = '', calBusy = false, calNext = null, calLast = '', calAt = 0;
  const calKey = () => 'dcaCal.' + (account ? account.homeAccountId : '');
  function calMap() { try { return JSON.parse(localStorage.getItem(calKey()) || '{}'); } catch (e) { return {}; } }
  function calSave(m) { try { localStorage.setItem(calKey(), JSON.stringify(m)); } catch (e) { /**/ } }
  async function calToken() {
    try { return (await PCA.acquireTokenSilent({scopes: S_CAL, account})).accessToken; } catch (e) { calState = navigator.onLine ? 'need' : calState; return null; }
  }
  async function cg(method, url, body, tk) {
    for (let i = 0; i < 3; i++) {
      const r = await fetch(/^https:/.test(url) ? url : GRAPH + url, {method, headers: Object.assign({Authorization: 'Bearer ' + tk}, body ? {'Content-Type': 'application/json'} : {}), body: body ? JSON.stringify(body) : undefined});
      if ((r.status === 429 || r.status === 503) && i < 2) { await new Promise(s => setTimeout(s, 1500 * (i + 1))); continue; }
      return r;
    }
  }
  async function calFind(key, tk) {
    const f = `singleValueExtendedProperties/Any(ep: ep/id eq '${CAL_PROP}' and ep/value eq '${key.replace(/'/g, "''")}')`;
    const r = await cg('GET', `/me/events?$filter=${encodeURIComponent(f)}&$select=id&$top=5`, null, tk);
    if (!r.ok) return [];
    return ((await r.json()).value || []).map(x => x.id);
  }
  async function calSync(items) {
    if (!account || !navigator.onLine) return;
    if (calBusy) { calNext = items; return; }
    calBusy = true;
    try {
      const tk = await calToken(); if (!tk) return;
      const m = calMap(), seen = new Set(), now = Date.now();
      for (const it of items) {
        const st = new Date(it.start); if (isNaN(st)) continue;
        seen.add(it.key);
        const cur = m[it.key];
        if (!it.live) {
          if (cur && cur.gone) continue;
          const ids = cur && cur.id ? [cur.id] : await calFind(it.key, tk);
          for (const id of ids) await cg('DELETE', '/me/events/' + encodeURIComponent(id), null, tk);
          m[it.key] = {gone: true, t: st.getTime()}; continue;
        }
        const sig = [it.title, it.start, it.body].join('|');
        if (cur && !cur.gone && cur.sig === sig) continue;
        const en = new Date(st.getTime() + 30 * 60000), iso = d => d.toISOString().slice(0, 19);
        const ev = {subject: it.title.replace(/\s*—\s*$/, ''), body: {contentType: 'text', content: (it.body ? it.body + '\n\n' : '') + 'DCA Roofing · CRM'},
          start: {dateTime: iso(st), timeZone: 'UTC'}, end: {dateTime: iso(en), timeZone: 'UTC'}, isReminderOn: true, reminderMinutesBeforeStart: REMIND, showAs: 'busy'};
        let id = cur && !cur.gone ? cur.id : (await calFind(it.key, tk))[0], r = null;
        if (id) { r = await cg('PATCH', '/me/events/' + encodeURIComponent(id), ev, tk); if (r.status === 404) r = null; }
        if (!r) { ev.singleValueExtendedProperties = [{id: CAL_PROP, value: it.key}]; r = await cg('POST', '/me/events', ev, tk); }
        if (r.status === 401 || r.status === 403) { calState = 'need'; calSave(m); return; }
        if (r.ok) { const j = await r.json(); m[it.key] = {id: j.id, sig, t: st.getTime()}; }
      }
      // actividades que ya no existen (borradas): se quitan del calendario si todavía no pasaron
      for (const k of Object.keys(m)) {
        if (seen.has(k)) continue;
        const e = m[k];
        if (!e.gone && e.id && e.t > now) await cg('DELETE', '/me/events/' + encodeURIComponent(e.id), null, tk);
        if (e.gone || e.t > now || e.t < now - 3 * 86400000) delete m[k];
      }
      calSave(m); calState = 'ok';
    } catch (e) { calState = 'err'; }
    finally { calBusy = false; refreshUi(); if (calNext) { const n = calNext; calNext = null; calSync(n); } }
  }
  function calQueue(items) {
    const sigAll = JSON.stringify(items);
    if (sigAll === calLast && Date.now() - calAt < 10 * 60000) return;
    calLast = sigAll; calAt = Date.now(); calSync(items);
  }
  function calConnect() { PCA.acquireTokenRedirect({scopes: S_CAL, account, redirectStartPage: location.href}); }
  function calHtml() {
    if (calState === 'ok') return '<br>📅 Avisos en Outlook activos';
    if (calState === 'need') return '<br>📅 <a onclick="CLOUD.calConnect()" style="color:inherit;text-decoration:underline;cursor:pointer">Conectar calendario de Outlook</a>';
    return '';
  }
  /* ---------- correo al cliente con Outlook ---------- */
  function mail(to, name) {
    if (!to) return;
    const subj = 'DCA Roofing & Construction', first = String(name || '').trim().split(/\s+/)[0] || '';
    const body = `Hello${first ? ' ' + first : ''},\n\n`;
    const q = `subject=${encodeURIComponent(subj)}&body=${encodeURIComponent(body)}`;
    if (/Android|iPhone|iPad|iPod/i.test(navigator.userAgent)) location.href = `mailto:${encodeURIComponent(to)}?${q}`;
    else window.open(`https://outlook.office.com/mail/deeplink/compose?to=${encodeURIComponent(to)}&${q}`, '_blank');
  }
  window.CLOUD = {mail, boot, bootCrm, after, logout, statusHtml, flush, alert: alertAct, once, calQueue, calConnect, get reps() { return Object.values(C.vendors || {}).map(v => v.rep); }, get pending() { return pending; }, get user() { return account ? account.username : ''; }};
})();
