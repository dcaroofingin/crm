/* DCA Roofing · App del vendedor en Microsoft 365 (SharePoint)
   - Inicio de sesión con la cuenta de Microsoft de DCA (MSAL, redirección).
   - Guarda la carpeta del vendedor en la biblioteca "Vendedores" del sitio DCA CRM, con la misma
     estructura que usaba OneDrive: datos_vendedor.json, asignaciones.json y expediente/<prospecto>/.
   - Sin señal: los cambios quedan en el teléfono (bandeja de salida) y se envían solos al volver internet.
   - Si la cuenta no es de un vendedor, muestra la pantalla de Administración. */
(function () {
  'use strict';
  const C = window.DCA_CONFIG || {};
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const S_VEND = ['User.Read', 'Sites.ReadWrite.All'];
  const S_ADMIN = ['User.Read', 'Sites.ReadWrite.All', 'Sites.Manage.All'];
  const CHUNK = 320 * 1024 * 10; // 3.2 MB, múltiplo de 320 KiB
  const SMALL = 3.5 * 1024 * 1024;
  const H = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
  const redirectUri = location.origin + location.pathname.replace(/[^/]*$/, '');

  if (!window.msal) { document.addEventListener('DOMContentLoaded', () => { document.body.innerHTML = '<p style="font:16px system-ui;padding:24px">No se pudo cargar el inicio de sesión de Microsoft. Revise su internet y recargue la página.</p>'; }); return; }
  const PCA = new msal.PublicClientApplication({
    auth: {clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri, postLogoutRedirectUri: redirectUri, navigateToLoginRequestUrl: false},
    cache: {cacheLocation: 'localStorage', storeAuthStateInCookie: false}
  });
  let account = null, scopes = S_VEND, pending = 0, flushing = false, lastErr = '', lastSync = null;

  /* ---------- tokens y llamadas a Microsoft Graph ---------- */
  async function token(force) {
    try { return (await PCA.acquireTokenSilent({scopes, account, forceRefresh: !!force})).accessToken; }
    catch (e) {
      if (!navigator.onLine) throw new TypeError('sin internet');
      const code = (e && (e.errorCode || e.name)) || '';
      if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required|no_tokens_found|token_refresh_required/.test(code)) {
        await PCA.acquireTokenRedirect({scopes, account}); await new Promise(() => {});
      }
      throw e;
    }
  }
  async function g(method, url, body, headers) {
    if (!/^https:/.test(url)) url = GRAPH + url;
    for (let i = 0; i < 4; i++) {
      const h = Object.assign({Authorization: 'Bearer ' + await token(i > 0 && i === 1)}, headers || {});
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

  /* ---------- bandeja de salida sin señal (IndexedDB) ---------- */
  function odb() {
    return new Promise((res, rej) => { const r = indexedDB.open('dcaCloud', 1); r.onupgradeneeded = () => r.result.createObjectStore('outbox'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
  }
  const okey = (base, path) => (account ? account.localAccountId : '') + '|' + base + '|' + path;
  const OB = {
    async set(base, path, blob) { const d = await odb(); await new Promise(r => { const t = d.transaction('outbox', 'readwrite'); t.objectStore('outbox').put({base, path, blob, at: Date.now()}, okey(base, path)); t.oncomplete = r; t.onerror = r; }); },
    async get(base, path) { try { const d = await odb(); return await new Promise(r => { const q = d.transaction('outbox').objectStore('outbox').get(okey(base, path)); q.onsuccess = () => r(q.result || null); q.onerror = () => r(null); }); } catch (e) { return null; } },
    async del(base, path) { try { const d = await odb(); await new Promise(r => { const t = d.transaction('outbox', 'readwrite'); t.objectStore('outbox').delete(okey(base, path)); t.oncomplete = r; t.onerror = r; }); } catch (e) { /**/ } },
    async all() {
      try { const d = await odb(); const pre = (account ? account.localAccountId : '') + '|';
        return await new Promise(r => { const out = [], q = d.transaction('outbox').objectStore('outbox').openCursor();
          q.onsuccess = () => { const c = q.result; if (c) { if (String(c.key).startsWith(pre)) out.push(c.value); c.continue(); } else r(out.sort((a, b) => a.at - b.at)); }; q.onerror = () => r(out); });
      } catch (e) { return []; }
    }
  };
  async function upload(base, path, blob) {
    if (blob.size <= SMALL) {
      const r = await g('PUT', itemUrl(base, path) + '/content', blob, {'Content-Type': blob.type || 'application/octet-stream'});
      if (!r.ok) throw new Error('SharePoint ' + r.status);
      return;
    }
    const s = await gj('POST', itemUrl(base, path) + '/createUploadSession', {item: {'@microsoft.graph.conflictBehavior': 'replace'}});
    for (let off = 0; off < blob.size; off += CHUNK) {
      const part = blob.slice(off, Math.min(off + CHUNK, blob.size));
      const r = await fetch(s.uploadUrl, {method: 'PUT', headers: {'Content-Range': `bytes ${off}-${off + part.size - 1}/${blob.size}`}, body: part});
      if (!r.ok && r.status !== 202) throw new Error('SharePoint ' + r.status);
    }
  }
  async function countPending() { pending = (await OB.all()).length; refreshUi(); }
  async function put(base, path, blob) {
    try { if (!navigator.onLine) throw new TypeError('sin internet'); await upload(base, path, blob); await OB.del(base, path); lastSync = new Date(); lastErr = ''; }
    catch (e) { await OB.set(base, path, blob); lastErr = navigator.onLine ? (e.message || String(e)) : ''; setTimeout(flush, 20000); }
    await countPending();
  }
  async function flush() {
    if (flushing || !account || !navigator.onLine) return;
    flushing = true;
    try {
      for (const it of await OB.all()) {
        try { await upload(it.base, it.path, it.blob); await OB.del(it.base, it.path); lastSync = new Date(); lastErr = ''; }
        catch (e) { lastErr = e.message || String(e); break; }
      }
    } finally { flushing = false; await countPending(); }
  }
  function refreshUi() { try { if (typeof window.saveStatus === 'function') window.saveStatus(); } catch (e) { /**/ } }

  /* ---------- carpeta en SharePoint con la misma forma que una carpeta local ---------- */
  class GFile {
    constructor(base, path, name) { this.base = base; this.path = path; this.name = name; this.kind = 'file'; }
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
      return {async write(d) { parts.push(d && d.data !== undefined ? d.data : d); }, async close() { await put(self.base, self.path, new Blob(parts, {type: parts[0] && parts[0].type || ''})); }, async abort() { /**/ }};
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
  }

  /* ---------- pantallas propias ---------- */
  const CSS = `<style>.cl-wrap{min-height:100vh;display:flex;align-items:center;justify-content:center;background:#F4F5F7;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;padding:20px;box-sizing:border-box}
    .cl-card{background:#fff;border-radius:14px;box-shadow:0 6px 24px rgba(0,0,0,.08);padding:28px;max-width:760px;width:100%;color:#1E2430}
    .cl-card h1{font-size:22px;margin:0 0 6px}.cl-card p{line-height:1.5;color:#4A5262}.cl-btn{display:inline-block;border:0;border-radius:9px;padding:12px 18px;font-size:15px;font-weight:600;cursor:pointer;background:#E9ECF1;color:#1E2430;margin:4px 6px 4px 0}
    .cl-pri{background:#1F3864;color:#fff}.cl-card table{width:100%;border-collapse:collapse;margin:10px 0}.cl-card td,.cl-card th{border-bottom:1px solid #E3E6EB;padding:7px 6px;text-align:left;font-size:14px}
    .cl-card input{width:100%;box-sizing:border-box;padding:8px;border:1px solid #C9CED6;border-radius:7px;font-size:14px}.cl-log{background:#F7F8FA;border-radius:8px;padding:10px;font:13px/1.5 ui-monospace,Consolas,monospace;white-space:pre-wrap;max-height:260px;overflow:auto}
    .cl-ok{color:#1B7F4B}.cl-bad{color:#B42318}.cl-help{background:#FFF8E6;border:1px solid #F1DB9C;border-radius:9px;padding:10px 12px;font-size:14px;line-height:1.5;margin-top:12px}textarea.cl-cfg{width:100%;height:170px;font:12px ui-monospace,Consolas,monospace}</style>`;
  function loginScreen(msg) {
    document.body.innerHTML = CSS + `<div class="cl-wrap notr"><div class="cl-card" style="max-width:420px;text-align:center">
      <h1>DCA Roofing</h1><p>App del vendedor</p>
      ${msg ? `<p class="cl-bad">${H(msg)}</p>` : ''}
      <button class="cl-btn cl-pri" id="clLogin" style="width:100%">Iniciar sesión con Microsoft</button>
      <p style="font-size:13px">Use su cuenta <b>@dcaroofingin.com</b>.</p></div></div>`;
    document.getElementById('clLogin').onclick = () => PCA.loginRedirect({scopes: S_VEND, prompt: 'select_account'});
  }
  function logout() {
    if (pending && !confirm(`Hay ${pending} cambio(s) que todavía no llegan a la oficina. Si cierra sesión se enviarán la próxima vez que entre con esta cuenta. ¿Cerrar sesión?`)) return;
    PCA.logoutRedirect({account, postLogoutRedirectUri: redirectUri});
  }

  /* ---------- Administración: preparar SharePoint ---------- */
  async function adminScreen() {
    scopes = S_ADMIN;
    const rows = Object.entries(C.vendors || {}).map(([email, v]) => ({email, rep: v.rep}));
    if (!rows.length) rows.push({email: 'sales1@dcaroofingin.com', rep: ''}, {email: 'sales2@dcaroofingin.com', rep: ''});
    const draw = () => {
      document.body.innerHTML = CSS + `<div class="cl-wrap notr"><div class="cl-card">
        <h1>Administración · App del vendedor</h1>
        <p>Sesión: <b>${H(account.username)}</b>. Esta cuenta no está registrada como vendedor, por eso ve esta pantalla.</p>
        <h3>Vendedores</h3>
        <p style="font-size:14px">Escriba el nombre de cada vendedor <b>exactamente igual</b> que en la lista de usuarios del CRM. Ese nombre será su carpeta.</p>
        <table><tr><th>Cuenta</th><th>Nombre en el CRM</th><th></th></tr>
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
      const drives = (await gj('GET', `/sites/${site.id}/drives?$select=id,name,webUrl`)).value;
      let drive = drives.find(d => d.name === C.library);
      if (!drive) {
        say(`Creando la biblioteca “${C.library}”…`);
        const list = await gj('POST', `/sites/${site.id}/lists`, {displayName: C.library, list: {template: 'documentLibrary'}});
        drive = await gj('GET', `/sites/${site.id}/lists/${list.id}/drive?$select=id,name,webUrl`);
        say('✔ Biblioteca creada.', 'cl-ok');
      } else say(`✔ La biblioteca “${C.library}” ya existe.`, 'cl-ok');
      const vendors = {};
      for (const r of rows) {
        const email = r.email.trim().toLowerCase(), rep = r.rep.trim();
        let folder;
        const fr = await g('GET', `/drives/${drive.id}/root:/${encodeURIComponent(rep)}?$select=id,name`);
        if (fr.ok) { folder = await fr.json(); say(`✔ Carpeta “${rep}” ya existe.`, 'cl-ok'); }
        else {
          folder = await gj('POST', `/drives/${drive.id}/root/children`, {name: rep, folder: {}, '@microsoft.graph.conflictBehavior': 'fail'});
          await gj('POST', `/drives/${drive.id}/items/${folder.id}/children`, {name: 'expediente', folder: {}, '@microsoft.graph.conflictBehavior': 'replace'});
          say(`✔ Carpeta “${rep}” creada.`, 'cl-ok');
        }
        await gj('POST', `/drives/${drive.id}/items/${folder.id}/invite`, {recipients: [{email}], requireSignIn: true, sendInvitation: false, roles: ['write']});
        say(`✔ ${email} tiene acceso solo a la carpeta “${rep}”.`, 'cl-ok');
        vendors[email] = {rep, folderId: folder.id};
      }
      const cfg = Object.assign({}, C, {driveId: drive.id, vendors});
      const text = `/* Configuración de la App del vendedor DCA Roofing en Microsoft 365.\n   No contiene contraseñas: estos datos son públicos y solo funcionan con cuentas @dcaroofingin.com.\n   Generado por la pantalla de Administración el ${new Date().toLocaleString()}. */\nwindow.DCA_CONFIG = ${JSON.stringify(cfg, null, 2)};\n`;
      say('\nListo. Falta un paso: subir el archivo config.js nuevo a GitHub.', 'cl-ok');
      out.insertAdjacentHTML('beforeend', `<h3>config.js nuevo</h3><textarea class="cl-cfg" readonly>${H(text)}</textarea>
        <button class="cl-btn cl-pri" id="clDl">⬇ Descargar config.js</button>
        <div class="cl-help"><b>Siguiente:</b> en GitHub (repositorio <b>crm</b>) presione <b>Add file → Upload files</b>, suba este <b>config.js</b> (reemplaza al anterior) y presione <b>Commit changes</b>. En 1–2 minutos los vendedores ya pueden entrar.<br><br>
        <b>Para el CRM de la oficina:</b> abra la biblioteca <a href="${H(drive.webUrl)}" target="_blank">${H(C.library)}</a> y presione <b>Sincronizar</b>. En el CRM, conecte la carpeta de vendedores a esa carpeta sincronizada (“${H(C.library)}”) y todo llega como antes.</div>`);
      document.getElementById('clDl').onclick = () => { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], {type: 'text/javascript'})); a.download = 'config.js'; a.click(); };
    } catch (e) { say('✖ ' + (e.message || e), 'cl-bad'); if (e.status === 403) say('Esta cuenta no tiene permiso de administrador en el sitio DCA CRM. Entre con office@dcaroofingin.com.', 'cl-bad'); }
  }

  /* ---------- arranque ---------- */
  async function boot() {
    let res = null;
    try { res = await PCA.handleRedirectPromise(); } catch (e) { loginScreen('No se pudo iniciar sesión: ' + (e.errorMessage || e.message || e)); return null; }
    account = (res && res.account) || PCA.getAllAccounts()[0] || null;
    if (!account) { loginScreen(); return null; }
    PCA.setActiveAccount(account);
    const email = String(account.username || '').toLowerCase();
    const v = (C.vendors || {})[email];
    if (!v || !C.driveId) { await adminScreen(); return null; }
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
    return {key: account.localAccountId, rep: v.rep, dir: new GDir(`/drives/${C.driveId}/items/${v.folderId}`, '', 'SharePoint · ' + v.rep)};
  }
  function after() {
    countPending(); flush();
    window.addEventListener('online', () => { flush(); refreshUi(); });
    window.addEventListener('offline', refreshUi);
    setInterval(flush, 60000);
  }
  function statusHtml() {
    const who = account ? `<br>👤 ${H(account.username)} · <a data-act="logout" style="color:inherit;text-decoration:underline;cursor:pointer">Salir</a>` : '';
    if (!navigator.onLine) return `<br>📴 Sin señal${pending ? ` · ${pending} por enviar` : ''}` + who;
    if (pending) return `<br>⏳ ${pending} por enviar${lastErr ? ' (reintentando)' : ''}` + who;
    return `<br>☁️ Al día con la oficina` + who;
  }
  window.CLOUD = {boot, after, logout, statusHtml, flush, get pending() { return pending; }};
})();
