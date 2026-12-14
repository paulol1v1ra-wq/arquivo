/* Arquivo — documentos de trabalho (OneDrive da EPN) e pessoais (Google Drive),
 * no telemóvel e no computador.
 *
 * Segurança:
 *  - Não há servidor intermédio: o browser fala directamente com a Microsoft e com a Google.
 *  - O início de sessão acontece nas páginas da Microsoft e da Google, com a verificação em
 *    dois passos de cada conta. A app nunca vê nem guarda palavras-passe.
 *  - Microsoft: OAuth 2.0 com código de autorização + PKCE. Google: OAuth para apps de browser.
 *  - Os documentos vão directamente do OneDrive / Google Drive para o dispositivo.
 *  - A sessão fecha-se sozinha após alguns minutos sem utilização (ver config.js).
 */
(() => {
  'use strict';

  const CFG = window.ARQUIVO_CONFIG || {};
  const MSC = CFG.microsoft || {};
  const GC = CFG.google || {};
  const APP_URL = new URL('./', location.href).href;
  const DEMO = new URLSearchParams(location.search).has('demo');
  const LOCK_MIN = CFG.lockMinutes || 15;
  const LOCK_MS = LOCK_MIN * 60 * 1000;
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const GDRIVE = 'https://www.googleapis.com/drive/v3';
  const GUPLOAD = 'https://www.googleapis.com/upload/drive/v3';
  const MS_AUTH = 'https://login.microsoftonline.com/' + encodeURIComponent(MSC.tenant || 'organizations') + '/oauth2/v2.0';
  const MS_SCOPES = 'openid profile offline_access User.Read Files.ReadWrite';
  const G_SCOPES = 'https://www.googleapis.com/auth/drive';
  const FOLDER_MIME = 'application/vnd.google-apps.folder';
  const ORDER = ['ms', 'g'];
  const LS = window.localStorage;
  const SS = window.sessionStorage;
  const $ = (s) => document.querySelector(s);
  const isSet = (v) => typeof v === 'string' && v.length > 8 && !/^COLOCAR/.test(v);

  // ------------------------------------------------------------------ utilidades
  const fmtDate = new Intl.DateTimeFormat('pt-PT', { day: '2-digit', month: '2-digit', year: 'numeric' });
  const fmtNum = new Intl.NumberFormat('pt-PT', { maximumFractionDigits: 1 });
  const collator = new Intl.Collator('pt', { numeric: true, sensitivity: 'base' });
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const JUNK = /^(\.ds_store|thumbs\.db|desktop\.ini|~\$.*|\._.*)$/i;

  function fmtSize(b) {
    if (b == null || isNaN(b)) return '';
    if (b < 1024) return b + ' B';
    const u = ['KB', 'MB', 'GB', 'TB'];
    let i = -1;
    do { b /= 1024; i++; } while (b >= 1024 && i < u.length - 1);
    return fmtNum.format(b) + ' ' + u[i];
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }
  function b64url(bytes) {
    let s = '';
    for (let i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  function rand(n) { const a = new Uint8Array(n || 32); crypto.getRandomValues(a); return b64url(a); }
  async function sha256(s) { return new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s))); }
  function jwtClaims(t) {
    try {
      let p = String(t).split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      p += '='.repeat((4 - (p.length % 4)) % 4);
      const bin = atob(p);
      return JSON.parse(new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0))));
    } catch (e) { return {}; }
  }
  function extOf(n) { const i = n.lastIndexOf('.'); return i > 0 ? n.slice(i + 1).toLowerCase() : ''; }
  const KINDS = {
    pdf: ['pdf'],
    doc: ['doc', 'docx', 'docm', 'dot', 'dotx', 'odt', 'rtf', 'txt', 'md', 'pages'],
    xls: ['xls', 'xlsx', 'xlsm', 'xlsb', 'csv', 'ods', 'numbers'],
    ppt: ['ppt', 'pptx', 'pps', 'ppsx', 'odp', 'key'],
    img: ['jpg', 'jpeg', 'png', 'gif', 'heic', 'heif', 'webp', 'tif', 'tiff', 'bmp', 'svg'],
    vid: ['mp4', 'mov', 'm4v', 'avi', 'mkv', 'wmv', 'mp3', 'm4a', 'wav', 'aac', 'ogg'],
    zip: ['zip', 'rar', '7z', 'gz', 'tar'],
    mail: ['eml', 'msg']
  };
  const KIND_LABEL = { pdf: 'PDF', doc: 'DOC', xls: 'XLS', ppt: 'PPT', img: 'IMG', vid: 'MEDIA', zip: 'ZIP', mail: 'MAIL', file: 'FICH' };
  function kindOf(it) {
    if (it.isFolder) return 'folder';
    const m = it.mime || '';
    if (m === 'application/vnd.google-apps.document') return 'doc';
    if (m === 'application/vnd.google-apps.spreadsheet') return 'xls';
    if (m === 'application/vnd.google-apps.presentation') return 'ppt';
    const e = extOf(it.name);
    for (const k in KINDS) if (KINDS[k].indexOf(e) >= 0) return k;
    if (/^image\//.test(m)) return 'img';
    if (/^(video|audio)\//.test(m)) return 'vid';
    return 'file';
  }
  function sortItems(a) { return a.slice().sort((x, y) => (Number(y.isFolder) - Number(x.isFolder)) || collator.compare(x.name, y.name)); }

  // ------------------------------------------------------------------ sessões e erros
  const TK = { ms: 'arq.tok.ms', g: 'arq.tok.g' };
  function getTok(p) { try { return JSON.parse(LS.getItem(TK[p]) || 'null'); } catch (e) { return null; } }
  function setTok(p, t) { LS.setItem(TK[p], JSON.stringify(t)); }
  function clearTok(p) { LS.removeItem(TK[p]); }
  function getErr(p) { return SS.getItem('arq.err.' + p) || ''; }
  function setErr(p, m) { if (m) SS.setItem('arq.err.' + p, m); else SS.removeItem('arq.err.' + p); }

  class NeedLogin extends Error { constructor(p) { super('A sessão expirou.'); this.p = p; } }
  class ApiError extends Error { constructor(m, status) { super(m); this.status = status || 0; } }
  async function apiError(r) {
    let m = 'Erro ' + r.status;
    try {
      const j = await r.json();
      const e = j.error;
      m = j.error_description || (e && typeof e === 'object' ? (e.message || e.code) : e) || m;
    } catch (x) { /* resposta sem JSON */ }
    if (r.status === 403) m = 'Sem permissão. ' + m;
    return new ApiError(String(m), r.status);
  }
  function errText(e) {
    if (e instanceof NeedLogin) return 'A sessão expirou. Entre novamente.';
    if (e instanceof TypeError && /fetch|load failed|network/i.test(e.message)) return 'Sem ligação à internet, ou a ligação falhou. Tente novamente.';
    return (e && e.message) || String(e);
  }

  function xhr(method, url, body, headers, onBytes) {
    return new Promise((resolve, reject) => {
      const x = new XMLHttpRequest();
      x.open(method, url);
      Object.keys(headers || {}).forEach((k) => x.setRequestHeader(k, headers[k]));
      if (onBytes && x.upload) x.upload.onprogress = (e) => onBytes(e.loaded);
      x.onload = () => {
        let j = {};
        try { j = x.responseText ? JSON.parse(x.responseText) : {}; } catch (e) { j = {}; }
        if (x.status >= 200 && x.status < 300) { resolve(j); return; }
        const er = j.error;
        reject(new ApiError(String((er && typeof er === 'object' ? er.message : er) || ('Erro ' + x.status)), x.status));
      };
      x.onerror = () => reject(new ApiError('A ligação falhou durante o envio.', 0));
      x.send(body);
    });
  }

  // ------------------------------------------------------------------ Microsoft (OneDrive da EPN)
  const MS = {
    id: 'ms',
    label: MSC.label || 'Trabalho',
    service: MSC.service || 'OneDrive',
    who: 'a conta da EPN (Microsoft)',
    configured: () => isSet(MSC.clientId) && isSet(MSC.tenant),
    async login() {
      const verifier = rand(48);
      const state = 'ms.' + rand(16);
      const challenge = b64url(await sha256(verifier));
      SS.setItem('arq.pending', JSON.stringify({ p: 'ms', state, verifier }));
      const q = new URLSearchParams({
        client_id: MSC.clientId, response_type: 'code', redirect_uri: APP_URL, response_mode: 'query',
        scope: MS_SCOPES, state, code_challenge: challenge, code_challenge_method: 'S256'
      });
      const hint = LS.getItem('arq.hint.ms');
      if (hint) q.set('login_hint', hint);
      // depois do fecho automático ou de «Sair», a Microsoft pede de novo a palavra-passe
      if (LS.getItem('arq.reauth.ms')) q.set('prompt', 'login');
      location.assign(MS_AUTH + '/authorize?' + q.toString());
    },
    async token(params) {
      const r = await fetch(MS_AUTH + '/token', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams(Object.assign({ client_id: MSC.clientId, scope: MS_SCOPES }, params))
      });
      const j = await r.json().catch(() => ({}));
      if (!r.ok) throw new ApiError(j.error_description || j.error || ('Erro ' + r.status), r.status);
      const old = getTok('ms') || {};
      const c = j.id_token ? jwtClaims(j.id_token) : {};
      const t = {
        access: j.access_token,
        refresh: j.refresh_token || old.refresh,
        exp: Date.now() + ((j.expires_in || 3600) - 120) * 1000,
        user: c.preferred_username || c.email || old.user || '',
        name: c.name || old.name || ''
      };
      if (t.user) LS.setItem('arq.hint.ms', t.user);
      setTok('ms', t);
      return t;
    },
    async access() {
      const t = getTok('ms');
      if (!t) throw new NeedLogin('ms');
      if (Date.now() < t.exp) return t.access;
      if (t.refresh) {
        try { return (await MS.token({ grant_type: 'refresh_token', refresh_token: t.refresh })).access; }
        catch (e) { if (e instanceof TypeError) throw e; }
      }
      clearTok('ms');
      throw new NeedLogin('ms');
    },
    async call(url, opts, retry) {
      opts = opts || {};
      const tok = await MS.access();
      const r = await fetch(url.indexOf('https://') === 0 ? url : GRAPH + url,
        Object.assign({}, opts, { headers: Object.assign({}, opts.headers || {}, { Authorization: 'Bearer ' + tok }) }));
      if (r.status === 401 && retry !== false) {
        const t = getTok('ms');
        if (t) { t.exp = 0; setTok('ms', t); }
        return MS.call(url, opts, false);
      }
      if (!r.ok) throw await apiError(r);
      return r.status === 204 ? null : r.json();
    },
    SEL: 'id,name,size,lastModifiedDateTime,webUrl,folder,file',
    item(x) {
      return {
        p: 'ms', id: x.id, name: x.name, isFolder: !!x.folder, size: x.size,
        modified: x.lastModifiedDateTime ? new Date(x.lastModifiedDateTime) : null,
        url: x.webUrl, mime: x.file ? x.file.mimeType : '', count: x.folder ? x.folder.childCount : null
      };
    },
    async root() {
      try {
        const x = await MS.call('/me/drive/root:/' + encodeURIComponent(MSC.root || 'Arquivo Digital') + '?$select=id,name');
        return { id: x.id, name: x.name };
      } catch (e) {
        if (e.status !== 404) throw e;
        const x = await MS.call('/me/drive/root?$select=id');
        return { id: x.id, name: 'OneDrive' };
      }
    },
    async list(id) {
      const out = [];
      let url = '/me/drive/items/' + id + '/children?$top=200&$select=' + MS.SEL;
      while (url) {
        const j = await MS.call(url);
        j.value.forEach((x) => out.push(MS.item(x)));
        url = j['@odata.nextLink'];
      }
      return out;
    },
    async search(q) {
      const s = encodeURIComponent(q.replace(/'/g, "''"));
      const j = await MS.call("/me/drive/root/search(q='" + s + "')?$top=100&$select=" + MS.SEL);
      return j.value.map(MS.item);
    },
    open(it) { window.open(it.url, '_blank', 'noopener'); },
    async blob(it) {
      const x = await MS.call('/me/drive/items/' + it.id);
      const r = await fetch(x['@microsoft.graph.downloadUrl']);
      if (!r.ok) throw await apiError(r);
      return r.blob();
    },
    async mkdir(parentId, name) {
      const x = await MS.call('/me/drive/items/' + parentId + '/children', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'rename' })
      });
      return MS.item(x);
    },
    async upload(parentId, file, progress) {
      const base = '/me/drive/items/' + parentId + ':/' + encodeURIComponent(file.name) + ':';
      if (file.size === 0) {
        await MS.call(base + '/content?@microsoft.graph.conflictBehavior=rename', { method: 'PUT', body: file });
        progress(1);
        return;
      }
      const s = await MS.call(base + '/createUploadSession', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } })
      });
      const CHUNK = 32 * 320 * 1024; // 10 MiB: tem de ser múltiplo de 320 KiB
      let start = 0;
      while (start < file.size) {
        const end = Math.min(start + CHUNK, file.size);
        const from = start;
        await xhr('PUT', s.uploadUrl, file.slice(start, end),
          { 'Content-Range': 'bytes ' + start + '-' + (end - 1) + '/' + file.size },
          (l) => progress((from + l) / file.size));
        start = end;
      }
    }
  };

  // ------------------------------------------------------------------ Google (Google Drive pessoal)
  const G = {
    id: 'g',
    label: GC.label || 'Pessoal',
    service: GC.service || 'Google Drive',
    who: 'a sua conta Google',
    configured: () => isSet(GC.clientId),
    login() {
      const state = 'g.' + rand(16);
      SS.setItem('arq.pending', JSON.stringify({ p: 'g', state }));
      const q = new URLSearchParams({
        client_id: GC.clientId, redirect_uri: APP_URL, response_type: 'token',
        scope: G_SCOPES, include_granted_scopes: 'true', state
      });
      const hint = LS.getItem('arq.hint.g');
      if (hint) q.set('login_hint', hint);
      if (LS.getItem('arq.reauth.g')) q.set('prompt', 'select_account');
      location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + q.toString());
    },
    async access() {
      const t = getTok('g');
      if (t && Date.now() < t.exp) return t.access;
      if (t) clearTok('g');
      throw new NeedLogin('g');
    },
    async call(url, opts) {
      opts = opts || {};
      const tok = await G.access();
      const r = await fetch(url.indexOf('https://') === 0 ? url : GDRIVE + url,
        Object.assign({}, opts, { headers: Object.assign({}, opts.headers || {}, { Authorization: 'Bearer ' + tok }) }));
      if (r.status === 401) { clearTok('g'); throw new NeedLogin('g'); }
      if (!r.ok) throw await apiError(r);
      return r.status === 204 ? null : r.json();
    },
    FIELDS: 'id,name,mimeType,size,modifiedTime,webViewLink',
    item(f) {
      return {
        p: 'g', id: f.id, name: f.name, isFolder: f.mimeType === FOLDER_MIME,
        size: f.size != null ? Number(f.size) : null,
        modified: f.modifiedTime ? new Date(f.modifiedTime) : null,
        url: f.webViewLink, mime: f.mimeType, count: null
      };
    },
    quote(s) { return String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); },
    async root() {
      const q = new URLSearchParams({
        q: "name = '" + G.quote(GC.root || 'Arquivo Pessoal') + "' and mimeType = '" + FOLDER_MIME + "' and 'root' in parents and trashed = false",
        fields: 'files(id,name)', pageSize: '1'
      });
      const j = await G.call('/files?' + q.toString());
      if (j.files && j.files.length) return { id: j.files[0].id, name: j.files[0].name };
      return { id: 'root', name: 'O meu disco' };
    },
    async list(id) {
      const out = [];
      let pageToken = '';
      do {
        const q = new URLSearchParams({
          q: "'" + G.quote(id) + "' in parents and trashed = false",
          fields: 'nextPageToken,files(' + G.FIELDS + ')', pageSize: '1000', orderBy: 'folder,name_natural'
        });
        if (pageToken) q.set('pageToken', pageToken);
        const j = await G.call('/files?' + q.toString());
        (j.files || []).forEach((f) => out.push(G.item(f)));
        pageToken = j.nextPageToken || '';
      } while (pageToken);
      return out;
    },
    async search(text) {
      const s = G.quote(text);
      const q = new URLSearchParams({
        q: "(name contains '" + s + "' or fullText contains '" + s + "') and trashed = false",
        fields: 'files(' + G.FIELDS + ')', pageSize: '100'
      });
      const j = await G.call('/files?' + q.toString());
      return (j.files || []).map(G.item);
    },
    open(it) { window.open(it.url, '_blank', 'noopener'); },
    async blob(it) {
      if ((it.mime || '').indexOf('application/vnd.google-apps.') === 0) { G.open(it); return null; }
      const tok = await G.access();
      const r = await fetch(GDRIVE + '/files/' + encodeURIComponent(it.id) + '?alt=media', { headers: { Authorization: 'Bearer ' + tok } });
      if (r.status === 401) { clearTok('g'); throw new NeedLogin('g'); }
      if (!r.ok) throw await apiError(r);
      return r.blob();
    },
    async mkdir(parentId, name) {
      const f = await G.call('/files?fields=' + G.FIELDS, {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, mimeType: FOLDER_MIME, parents: [parentId] })
      });
      return G.item(f);
    },
    async upload(parentId, file, progress) {
      const tok = await G.access();
      const type = file.type || 'application/octet-stream';
      const meta = JSON.stringify({ name: file.name, parents: [parentId] });
      if (file.size <= 5 * 1024 * 1024) {
        const b = 'arquivo' + rand(12).replace(/[^A-Za-z0-9]/g, '');
        const body = new Blob([
          '--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n--' + b + '\r\nContent-Type: ' + type + '\r\n\r\n',
          file,
          '\r\n--' + b + '--'
        ]);
        await xhr('POST', GUPLOAD + '/files?uploadType=multipart&fields=id', body,
          { Authorization: 'Bearer ' + tok, 'Content-Type': 'multipart/related; boundary=' + b },
          (l) => progress(l / body.size));
        return;
      }
      const r = await fetch(GUPLOAD + '/files?uploadType=resumable&fields=id', {
        method: 'POST',
        headers: {
          Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json; charset=UTF-8',
          'X-Upload-Content-Type': type, 'X-Upload-Content-Length': String(file.size)
        },
        body: meta
      });
      if (r.status === 401) { clearTok('g'); throw new NeedLogin('g'); }
      if (!r.ok) throw await apiError(r);
      const loc = r.headers.get('Location');
      if (!loc) throw new ApiError('O Google Drive não indicou para onde enviar o ficheiro.', 0);
      await xhr('PUT', loc, file, { 'Content-Type': type }, (l) => progress(l / file.size));
    }
  };

  // ------------------------------------------------------------------ demonstração (?demo)
  function makeDemo(p) {
    let n = 0;
    const nodes = new Map();
    const mk = (name, isFolder, size, days) => {
      const x = { p, id: p + (++n), name, isFolder, size: size || null, modified: new Date(Date.now() - (days || 0) * 864e5), url: '#', mime: '', kids: isFolder ? [] : null };
      nodes.set(x.id, x);
      return x;
    };
    const add = (parent, x) => { parent.kids.push(x); return x; };
    const root = mk(p === 'ms' ? 'Arquivo Digital' : 'Arquivo Pessoal', true);
    const tree = p === 'ms' ? [
      ['01 Projectos', ['Proposta técnica.pdf', 'Cronograma.xlsx', 'Apresentação ao Conselho.pptx']],
      ['02 Actas e Reuniões', ['Acta da reunião de Novembro.docx', 'Convocatória.pdf']],
      ['03 Relatórios', ['Relatório de actividades.pdf', 'Memorando.docx']],
      ['04 Contratos', ['Contrato de prestação de serviços.pdf']],
      ['99 Por Classificar', ['Fotografia do evento.jpg', 'Documento digitalizado.pdf']]
    ] : [
      ['01 Identificação', ['Passaporte.pdf', 'Bilhete de identidade.jpg']],
      ['02 Família', ['Certidão.pdf']],
      ['03 Saúde', ['Análises.pdf']],
      ['04 Casa e Finanças', ['Contrato de arrendamento.pdf', 'Comprovativo.pdf']]
    ];
    tree.forEach((t, i) => {
      const f = add(root, mk(t[0], true, null, 5 + i));
      t[1].forEach((nm, j) => add(f, mk(nm, false, 40000 + 91234 * (j + 1) * (i + 1), 2 + i * 7 + j)));
    });
    const pub = (x) => ({ p: x.p, id: x.id, name: x.name, isFolder: x.isFolder, size: x.size, modified: x.modified, url: x.url, mime: x.mime, count: x.isFolder ? x.kids.length : null });
    return {
      id: p,
      label: p === 'ms' ? MS.label : G.label,
      service: p === 'ms' ? MS.service : G.service,
      who: p === 'ms' ? MS.who : G.who,
      configured: () => true,
      login() { toast('Demonstração: aqui abria o início de sessão.'); },
      async root() { await sleep(120); return { id: root.id, name: root.name }; },
      async list(id) { await sleep(160); const x = nodes.get(id); return x && x.kids ? x.kids.map(pub) : []; },
      async search(q) { await sleep(220); const s = q.toLowerCase(); return Array.from(nodes.values()).filter((x) => x !== root && x.name.toLowerCase().indexOf(s) >= 0).map(pub); },
      open() { toast('Demonstração: aqui abria o documento.'); },
      async blob(it) { return new Blob(['Ficheiro de demonstração: ' + it.name], { type: 'text/plain' }); },
      async mkdir(pid, name) { await sleep(150); return pub(add(nodes.get(pid), mk(name, true))); },
      async upload(pid, file, progress) {
        for (let i = 1; i <= 10; i++) { await sleep(90); progress(i / 10); }
        add(nodes.get(pid), mk(file.name, false, file.size, 0));
      }
    };
  }

  // ------------------------------------------------------------------ estado e ecrãs
  const P = {};
  const S = { tab: 'ms', stack: { ms: [], g: [] }, cache: new Map(), q: '', view: [], seq: 0, sel: null };
  let pendingDest = null;
  const enabled = () => ORDER.filter((p) => DEMO || P[p].configured());
  const hasTok = (p) => DEMO || !!getTok(p);
  const cur = (p) => { const st = S.stack[p]; return st[st.length - 1]; };
  const invalidate = (p, id) => S.cache.delete(p + ':' + id);
  const show = (el, on) => { el.hidden = !on; };

  const FOLDER_SVG = '<svg class="fold" viewBox="0 0 24 24" aria-hidden="true"><path d="M10 4H4c-1.1 0-2 .9-2 2v12c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V8c0-1.1-.9-2-2-2h-8l-2-2z"/></svg>';
  const REFRESH_SVG = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M17.65 6.35A7.96 7.96 0 0 0 12 4a8 8 0 1 0 7.73 10h-2.08A6 6 0 1 1 12 6c1.66 0 3.14.69 4.22 1.78L13 11h7V4l-2.35 2.35z"/></svg>';

  let toastTimer = 0;
  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg;
    show(t, true);
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => show(t, false), 3400);
  }

  function showLogin(msg) {
    show($('#login'), true); show($('#top'), false); show($('#main'), false); show($('#fab'), false);
    if (!DEMO && !enabled().length) msg = 'A app ainda não está configurada: faltam os identificadores da Microsoft e da Google em config.js.';
    const m = $('#loginMsg');
    m.textContent = msg || '';
    show(m, !!msg);
  }
  function showMain() {
    show($('#login'), false); show($('#top'), true); show($('#main'), true); show($('#fab'), true);
    show($('#demoTag'), DEMO);
    updateAvatar();
    show($('#iosHint'), isIOS() && !isStandalone() && !LS.getItem('arq.iosHint'));
  }
  function isIOS() { return /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1); }
  function isStandalone() { return window.navigator.standalone === true || window.matchMedia('(display-mode: standalone)').matches; }

  function setList(html) { $('#list').innerHTML = html; }
  function loadingHtml(t) { return '<div class="notice"><div class="spin"></div>' + esc(t || 'A carregar…') + '</div>'; }
  function rowHtml(it, i) {
    const k = kindOf(it);
    const icon = k === 'folder' ? FOLDER_SVG : '<span class="badge b-' + k + '">' + KIND_LABEL[k] + '</span>';
    let meta;
    if (it.isFolder) meta = it.count != null ? it.count + (it.count === 1 ? ' item' : ' itens') : 'Pasta';
    else meta = [it.modified && !isNaN(it.modified) ? fmtDate.format(it.modified) : '', fmtSize(it.size)].filter(Boolean).join(' · ');
    const tail = it.isFolder
      ? '<div class="chev" aria-hidden="true">›</div>'
      : '<button class="more" type="button" data-act="more" aria-label="Opções do documento">⋯</button>';
    return '<div class="row" data-i="' + i + '" role="button" tabindex="0"><div class="ic">' + icon + '</div>' +
      '<div class="nm"><div class="t">' + esc(it.name) + '</div><div class="m">' + esc(meta) + '</div></div>' + tail + '</div>';
  }
  function renderItems(items, emptyMsg) {
    S.view = items;
    setList(items.length ? items.map((it, i) => rowHtml(it, i)).join('') : '<div class="notice">' + esc(emptyMsg) + '</div>');
  }
  function connectHtml(p, note) {
    const prov = P[p];
    const err = getErr(p);
    const msg = err ? '<p class="err">' + esc(err) + '</p>' : '<p>' + esc(note || ('Para ver estes documentos, entre com ' + prov.who + '.')) + '</p>';
    return '<div class="connect"><h2>' + esc(prov.label) + ' · ' + esc(prov.service) + '</h2>' + msg +
      '<button class="primary" type="button" data-login="' + p + '">Entrar com ' + esc(prov.who) + '</button></div>';
  }
  function showError(e) {
    S.view = [];
    if (e instanceof NeedLogin) { setList(connectHtml(e.p, 'A sessão expirou. Entre novamente para continuar.')); return; }
    setList('<div class="notice err">' + esc(errText(e)) + '</div><div class="notice"><button class="primary" type="button" data-act="retry">Tentar novamente</button></div>');
  }
  function renderTabs() {
    const en = enabled();
    document.querySelectorAll('.tab').forEach((b) => {
      const p = b.dataset.tab;
      b.hidden = en.indexOf(p) < 0;
      b.classList.toggle('on', p === S.tab && !S.q);
      b.setAttribute('aria-selected', String(p === S.tab && !S.q));
      b.querySelector('.tl').textContent = P[p].label;
      b.querySelector('small').textContent = P[p].service;
    });
  }
  function renderCrumbs() {
    const el = $('#crumbs');
    if (S.q) {
      el.innerHTML = '<div class="path">Resultados para «<b>' + esc(S.q) + '</b>»</div><button class="sq" type="button" data-act="clearq" aria-label="Limpar a pesquisa">×</button>';
      return;
    }
    const st = S.stack[S.tab];
    if (!st.length || !hasTok(S.tab)) { el.innerHTML = ''; return; }
    const parts = st.map((c, i) => (i === st.length - 1
      ? '<span class="cur">' + esc(c.name) + '</span>'
      : '<button class="c" type="button" data-crumb="' + i + '">' + esc(c.name) + '</button><span class="sep">›</span>')).join('');
    el.innerHTML = (st.length > 1 ? '<button class="sq" type="button" data-act="up" aria-label="Voltar à pasta anterior">‹</button>' : '') +
      '<div class="path">' + parts + '</div>' +
      '<button class="sq" type="button" data-act="refresh" aria-label="Actualizar">' + REFRESH_SVG + '</button>';
    const path = el.querySelector('.path');
    path.scrollLeft = path.scrollWidth;
  }

  async function render() {
    const seq = ++S.seq;
    renderTabs();
    renderCrumbs();
    if (S.q) { await renderSearch(seq); return; }
    const p = S.tab;
    if (!hasTok(p)) { S.view = []; setList(connectHtml(p)); return; }
    try {
      if (!S.stack[p].length) {
        setList(loadingHtml());
        const root = await P[p].root();
        if (seq !== S.seq) return;
        S.stack[p] = [root];
        replaceView();
        renderCrumbs();
      }
      const folder = cur(p);
      const key = p + ':' + folder.id;
      let items = S.cache.get(key);
      if (!items) {
        setList(loadingHtml());
        items = sortItems(await P[p].list(folder.id));
        S.cache.set(key, items);
      }
      if (seq !== S.seq) return;
      renderItems(items, 'Esta pasta está vazia. Use o botão + para acrescentar documentos.');
    } catch (e) {
      if (seq === S.seq) showError(e);
    }
  }

  async function renderSearch(seq) {
    const q = S.q;
    const provs = enabled().filter(hasTok);
    if (!provs.length) { S.view = []; setList('<div class="notice">Entre primeiro para poder procurar.</div>'); return; }
    setList(loadingHtml('A procurar…'));
    const results = await Promise.all(provs.map(async (p) => {
      try {
        if (!S.stack[p].length) S.stack[p] = [await P[p].root()];
        return { p, items: await P[p].search(q) };
      } catch (e) { return { p, error: e }; }
    }));
    if (seq !== S.seq) return;
    const flat = [];
    let html = '';
    results.forEach((r) => {
      html += '<div class="section">' + esc(P[r.p].label) + ' · ' + esc(P[r.p].service) + (r.items ? ' (' + r.items.length + ')' : '') + '</div>';
      if (r.error) {
        html += r.error instanceof NeedLogin ? connectHtml(r.p, 'A sessão expirou.') : '<div class="notice err">' + esc(errText(r.error)) + '</div>';
        return;
      }
      if (!r.items.length) { html += '<div class="notice">Nada encontrado.</div>'; return; }
      r.items.forEach((it) => { html += rowHtml(it, flat.length); flat.push(it); });
    });
    S.view = flat;
    setList(html);
  }

  // ------------------------------------------------------------------ navegação
  function snapshot() { return { tab: S.tab, stack: { ms: S.stack.ms.slice(), g: S.stack.g.slice() } }; }
  function saveView() { try { SS.setItem('arq.view', JSON.stringify(snapshot())); } catch (e) { /* sem espaço */ } }
  function pushView() { try { history.pushState({ v: snapshot() }, ''); } catch (e) { /* file:// */ } saveView(); }
  function replaceView() { try { history.replaceState({ v: snapshot() }, ''); } catch (e) { /* file:// */ } saveView(); }
  function restoreView() {
    try {
      const v = JSON.parse(SS.getItem('arq.view') || 'null');
      if (v && v.stack) { S.tab = v.tab === 'g' ? 'g' : 'ms'; S.stack = { ms: v.stack.ms || [], g: v.stack.g || [] }; }
    } catch (e) { /* ignorar */ }
  }
  function onPop(e) {
    const v = e.state && e.state.v;
    if (!v) return;
    S.tab = v.tab === 'g' ? 'g' : 'ms';
    S.stack = { ms: v.stack.ms || [], g: v.stack.g || [] };
    clearSearch(false);
    closeSheets();
    saveView();
    render();
  }
  function openFolder(it) {
    const p = it.p;
    const node = { id: it.id, name: it.name };
    if (S.q) {
      const root = S.stack[p][0];
      S.stack[p] = root && root.id !== it.id ? [root, node] : [node];
      S.tab = p;
      clearSearch(false);
    } else {
      S.stack[p] = S.stack[p].concat([node]);
    }
    pushView();
    render();
    window.scrollTo(0, 0);
  }
  function goCrumb(i) { S.stack[S.tab] = S.stack[S.tab].slice(0, i + 1); pushView(); render(); }
  function goUp() { const st = S.stack[S.tab]; if (st.length > 1) goCrumb(st.length - 2); }
  function switchTab(p) { if (S.tab === p && !S.q) return; S.tab = p; clearSearch(false); pushView(); render(); }
  function clearSearch(rerender) { S.q = ''; $('#q').value = ''; if (rerender) render(); }
  function openItem(it) { touch(); P[it.p].open(it); }

  // ------------------------------------------------------------------ início de sessão
  function startLogin() {
    ORDER.forEach((p) => setErr(p, ''));
    if (!enabled().length) { toast('A app ainda não está configurada.'); return; }
    SS.setItem('arq.chain', '[]');
    continueChain();
  }
  function loginOne(p) { setErr(p, ''); saveView(); P[p].login(); }
  function continueChain() {
    const raw = SS.getItem('arq.chain');
    if (raw == null) return false;
    let failed = [];
    try { failed = JSON.parse(raw); } catch (e) { failed = []; }
    const next = enabled().find((p) => !getTok(p) && failed.indexOf(p) < 0);
    if (next) { saveView(); P[next].login(); return true; }
    SS.removeItem('arq.chain');
    return false;
  }
  function chainFail(p) {
    const raw = SS.getItem('arq.chain');
    if (raw == null) return;
    let f = [];
    try { f = JSON.parse(raw); } catch (e) { f = []; }
    if (f.indexOf(p) < 0) f.push(p);
    SS.setItem('arq.chain', JSON.stringify(f));
  }
  function friendlyAuthError(p, err, desc) {
    const d = desc || '';
    if (p === 'ms' && (/AADSTS(65001|90094|90095)/.test(d) || err === 'consent_required')) {
      return 'A EPN ainda não autorizou a app «Arquivo» a abrir o OneDrive. Peça à equipa de informática da EPN que aprove a app (consentimento de administrador).';
    }
    if (err === 'access_denied') return 'O início de sessão foi cancelado ou recusado.';
    if (err === 'interaction_required' || err === 'login_required') return 'É preciso iniciar sessão novamente.';
    return 'Não foi possível entrar (' + err + ')' + (d ? ': ' + d.split('\n')[0].slice(0, 240) : '.');
  }
  async function handleRedirect() {
    const u = new URL(location.href);
    const qs = u.searchParams;
    const hs = new URLSearchParams(u.hash.replace(/^#/, ''));
    const got = qs.has('code') || qs.has('error') || hs.has('access_token') || hs.has('error');
    if (!got) return false;
    try { history.replaceState(null, '', APP_URL); } catch (e) { /* ignorar */ }
    let pend = null;
    try { pend = JSON.parse(SS.getItem('arq.pending') || 'null'); } catch (e) { pend = null; }
    SS.removeItem('arq.pending');
    if (!pend) throw new Error('Resposta de início de sessão inesperada. Tente entrar de novo.');
    const state = qs.get('state') || hs.get('state');
    if (state !== pend.state) { chainFail(pend.p); throw new Error('Resposta de início de sessão inválida. Tente entrar de novo.'); }
    const err = qs.get('error') || hs.get('error');
    if (err) {
      chainFail(pend.p);
      setErr(pend.p, friendlyAuthError(pend.p, err, qs.get('error_description') || hs.get('error_description') || ''));
      return true;
    }
    try {
      if (pend.p === 'ms') {
        await MS.token({ grant_type: 'authorization_code', code: qs.get('code'), redirect_uri: APP_URL, code_verifier: pend.verifier });
      } else {
        const t = { access: hs.get('access_token'), exp: Date.now() + ((Number(hs.get('expires_in')) || 3600) - 120) * 1000, user: '', name: '' };
        setTok('g', t);
        try {
          const a = await G.call('/about?fields=user(displayName,emailAddress)');
          t.user = (a.user && a.user.emailAddress) || '';
          t.name = (a.user && a.user.displayName) || '';
          setTok('g', t);
          if (t.user) LS.setItem('arq.hint.g', t.user);
        } catch (e) { /* o nome serve apenas para mostrar */ }
      }
      setErr(pend.p, '');
      LS.removeItem('arq.reauth.' + pend.p);
      LS.setItem('arq.last', String(Date.now()));
    } catch (e) {
      chainFail(pend.p);
      setErr(pend.p, friendlyAuthError(pend.p, 'token', errText(e)));
    }
    return true;
  }

  // ------------------------------------------------------------------ folhas, conta e menu
  function openSheet(sel) { closeSheets(); show($(sel), true); }
  function closeSheets() { document.querySelectorAll('.sheet').forEach((s) => { s.hidden = true; }); }
  function renderAccounts() {
    const lines = enabled().map((p) => {
      const t = getTok(p);
      const who = DEMO ? 'demonstração' : (t ? (t.user || t.name || 'ligado') : 'sem sessão');
      return '<div>' + esc(P[p].label) + ' · ' + esc(P[p].service) + ': <b>' + esc(who) + '</b></div>';
    });
    lines.push('<div>A sessão fecha-se sozinha após ' + LOCK_MIN + ' minutos sem utilização.</div>');
    $('#accounts').innerHTML = lines.join('');
  }
  function updateAvatar() {
    const t = getTok('ms') || getTok('g');
    const n = DEMO ? 'Demo' : ((t && (t.name || t.user)) || '');
    const ini = n.split(/[\s@._-]+/).filter(Boolean).slice(0, 2).map((w) => w.charAt(0).toUpperCase()).join('');
    $('#btnMenu').textContent = ini || '··';
  }
  function destination() {
    const p = S.tab;
    if (S.q || !hasTok(p) || !S.stack[p].length) return null;
    const f = cur(p);
    return { p, folder: f, label: P[p].label + ' › ' + f.name };
  }
  function openAdd() {
    const d = destination();
    if (!d) { toast(S.q ? 'Saia da pesquisa e abra a pasta onde quer guardar.' : 'Entre primeiro e abra a pasta onde quer guardar.'); return; }
    pendingDest = d;
    $('#destName').textContent = d.label;
    openSheet('#addSheet');
  }
  function onSheet(s, e) {
    if (e.target === s) { closeSheets(); return; }
    const b = e.target.closest('[data-act]');
    if (!b) return;
    const act = b.dataset.act;
    if (act === 'close') { closeSheets(); return; }
    if (s.id === 'addSheet') {
      const d = pendingDest;
      closeSheets();
      if (!d) return;
      if (act === 'files') $('#pickFiles').click();
      else if (act === 'camera') $('#pickCamera').click();
      else if (act === 'folder') $('#pickFolder').click();
      else if (act === 'mkdir') newFolder(d);
    } else if (s.id === 'itemSheet') {
      const it = S.sel;
      closeSheets();
      if (!it) return;
      if (act === 'open') openItem(it);
      else if (act === 'download') downloadItem(it);
    } else if (s.id === 'menuSheet') {
      if (act === 'refresh') { closeSheets(); S.cache.clear(); render(); toast('Lista actualizada.'); }
      else if (act === 'install') openSheet('#installSheet');
      else if (act === 'logout') { closeSheets(); signOut(); }
    }
  }
  async function newFolder(d) {
    const name = (window.prompt('Nome da nova pasta:', '') || '').trim();
    if (!name) return;
    if (/[\\/:*?"<>|]/.test(name)) { toast('O nome não pode ter estes caracteres: \\ / : * ? " < > |'); return; }
    try {
      await P[d.p].mkdir(d.folder.id, name);
      invalidate(d.p, d.folder.id);
      toast('Pasta «' + name + '» criada.');
      render();
    } catch (e) { toast(errText(e)); }
  }
  async function downloadItem(it) {
    toast('A preparar «' + it.name + '»…');
    try {
      const blob = await P[it.p].blob(it);
      if (!blob) return;
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = it.name;
      document.body.appendChild(a);
      a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 60000);
    } catch (e) {
      if (e instanceof NeedLogin) render();
      toast(errText(e));
    }
  }

  // ------------------------------------------------------------------ envio de documentos
  const Q = [];
  let running = 0;
  const busyUploads = () => Q.some((j) => j.st === 'wait' || j.st === 'run');
  function enqueue(entries, dest) {
    if (!dest) { toast('Abra primeiro a pasta onde quer guardar.'); return; }
    entries = entries.filter((x) => x && x.f && !JUNK.test(x.f.name));
    if (!entries.length) return;
    const made = new Map();
    const folderFor = (path) => {
      let prom = Promise.resolve(dest.folder.id);
      let key = '';
      path.forEach((part) => {
        key += '/' + part;
        if (!made.has(key)) {
          const parent = prom;
          made.set(key, parent.then((pid) => P[dest.p].mkdir(pid, part)).then((it) => it.id));
        }
        prom = made.get(key);
      });
      return prom;
    };
    entries.forEach((x) => Q.push({ f: x.f, path: x.path || [], dest, folderFor, pct: 0, st: 'wait', err: '', told: false }));
    renderUploads();
    pump();
  }
  function pump() {
    while (running < 2) {
      const job = Q.find((j) => j.st === 'wait');
      if (!job) break;
      job.st = 'run';
      running++;
      runJob(job)
        .then(() => { job.st = 'ok'; job.pct = 1; }, (e) => { job.st = 'err'; job.err = errText(e); })
        .then(() => {
          running--;
          invalidate(job.dest.p, job.dest.folder.id);
          renderUploads();
          pump();
          if (!busyUploads()) uploadsFinished();
        });
    }
  }
  async function runJob(job) {
    const parentId = job.path.length ? await job.folderFor(job.path) : job.dest.folder.id;
    await P[job.dest.p].upload(parentId, job.f, (fr) => {
      job.pct = Math.max(0, Math.min(1, fr));
      touch();
      renderUploadsSoon();
    });
  }
  function uploadsFinished() {
    const ok = Q.filter((j) => j.st === 'ok' && !j.told).length;
    const bad = Q.filter((j) => j.st === 'err' && !j.told).length;
    Q.forEach((j) => { j.told = true; });
    if (ok || bad) toast(ok + (ok === 1 ? ' documento guardado' : ' documentos guardados') + (bad ? ' · ' + bad + ' com erro' : '') + '.');
    if (!Q.some((j) => j.st === 'err')) {
      // tudo correu bem: o painel de envio fecha-se sozinho; com erros, fica à vista
      setTimeout(() => { if (!busyUploads() && !Q.some((j) => j.st === 'err')) { Q.length = 0; renderUploads(); } }, 5000);
    }
    render();
  }
  let upTimer = 0;
  function renderUploadsSoon() { if (!upTimer) upTimer = setTimeout(() => { upTimer = 0; renderUploads(); }, 200); }
  function renderUploads() {
    const el = $('#uploads');
    if (!Q.length) { el.hidden = true; el.innerHTML = ''; return; }
    const ok = Q.filter((j) => j.st === 'ok').length;
    const bad = Q.filter((j) => j.st === 'err').length;
    const busy = busyUploads();
    const head = busy ? 'A guardar… ' + ok + ' de ' + Q.length : ok + ' de ' + Q.length + ' guardado(s)' + (bad ? ' · ' + bad + ' com erro' : '');
    const rows = Q.slice(-60).map((j) => {
      const label = (j.path.length ? j.path.join('/') + '/' : '') + j.f.name;
      const state = j.st === 'ok' ? 'Guardado' : j.st === 'err' ? (j.err || 'Erro').slice(0, 70) : j.st === 'run' ? Math.round(j.pct * 100) + '%' : 'Em espera';
      return '<div class="up ' + j.st + '"><div class="n"><span>' + esc(label) + '</span><span>' + esc(state) + '</span></div>' +
        '<div class="bar"><i data-w="' + Math.round(j.pct * 100) + '"></i></div></div>';
    }).join('');
    el.innerHTML = '<div class="up-head"><span>' + esc(head) + '</span>' + (busy ? '' : '<button type="button" data-act="upclose">Fechar</button>') + '</div>' + rows;
    el.querySelectorAll('.bar i').forEach((i) => { i.style.width = i.dataset.w + '%'; });
    el.hidden = false;
  }
  function onPicked(e, isFolder, isCamera) {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    const entries = files.map((f) => ({
      f: isCamera ? renameCamera(f) : f,
      path: isFolder ? (f.webkitRelativePath || f.name).split('/').slice(0, -1) : []
    }));
    enqueue(entries, pendingDest);
  }
  function renameCamera(f) {
    const d = new Date();
    const z = (n) => String(n).padStart(2, '0');
    const name = 'Fotografia ' + d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + ' ' +
      z(d.getHours()) + '.' + z(d.getMinutes()) + '.' + z(d.getSeconds()) + '.' + (extOf(f.name) || 'jpg');
    try { return new File([f], name, { type: f.type, lastModified: f.lastModified }); } catch (e) { return f; }
  }

  // arrastar e largar ficheiros e pastas (computador)
  let dragDepth = 0;
  function isFileDrag(e) { return !!(e.dataTransfer && Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') >= 0); }
  function onDragEnter(e) {
    if (!isFileDrag(e)) return;
    e.preventDefault();
    if ($('#main').hidden) return;
    dragDepth++;
    const d = destination();
    $('#dropDest').textContent = d ? d.label : '(abra primeiro uma pasta)';
    show($('#drop'), true);
  }
  function onDragOver(e) { if (isFileDrag(e)) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } }
  function onDragLeave(e) {
    if (!isFileDrag(e)) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) show($('#drop'), false);
  }
  async function onDrop(e) {
    if (!isFileDrag(e)) return;
    e.preventDefault();
    dragDepth = 0;
    show($('#drop'), false);
    if ($('#main').hidden) return;
    const dest = destination();
    if (!dest) { toast('Abra primeiro a pasta onde quer guardar.'); return; }
    const items = Array.from(e.dataTransfer.items || []);
    const roots = items.map((it) => (it.kind === 'file' && it.webkitGetAsEntry ? it.webkitGetAsEntry() : null));
    const plain = Array.from(e.dataTransfer.files || []);
    const entries = [];
    if (roots.length && roots.every(Boolean)) {
      try { for (const r of roots) await readEntry(r, [], entries); }
      catch (err) { toast('Não foi possível ler o que foi largado.'); return; }
    } else {
      plain.forEach((f) => entries.push({ f, path: [] }));
    }
    enqueue(entries, dest);
  }
  async function readEntry(entry, path, out) {
    if (entry.isFile) { const f = await new Promise((res, rej) => entry.file(res, rej)); out.push({ f, path }); return; }
    if (!entry.isDirectory) return;
    const reader = entry.createReader();
    const sub = path.concat([entry.name]);
    for (;;) {
      const batch = await new Promise((res, rej) => reader.readEntries(res, rej));
      if (!batch.length) break;
      for (const x of batch) await readEntry(x, sub, out);
    }
  }

  // ------------------------------------------------------------------ fecho automático e saída
  let lastTouch = 0;
  function touch() {
    const n = Date.now();
    if (n - lastTouch > 5000) { lastTouch = n; LS.setItem('arq.last', String(n)); }
  }
  function idleTooLong() { return Date.now() - (Number(LS.getItem('arq.last')) || 0) > LOCK_MS; }
  function checkIdle() {
    if (DEMO || $('#main').hidden) return;
    if (busyUploads()) { touch(); return; }
    if ((getTok('ms') || getTok('g')) && idleTooLong()) {
      lockNow('Por segurança, a sessão foi fechada após ' + LOCK_MIN + ' minutos sem utilização.');
    }
  }
  function requireReauth() { LS.setItem('arq.reauth.ms', '1'); LS.setItem('arq.reauth.g', '1'); }
  function lockNow(msg) {
    requireReauth();
    clearTok('ms'); clearTok('g');
    S.cache.clear(); S.view = [];
    closeSheets();
    setList('');
    showLogin(msg);
  }
  async function signOut() {
    const g = getTok('g');
    const hadMs = !!getTok('ms');
    if (g && !DEMO) {
      try {
        await fetch('https://oauth2.googleapis.com/revoke', {
          method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: 'token=' + encodeURIComponent(g.access)
        });
      } catch (e) { /* sem rede: o acesso expira sozinho dentro de uma hora */ }
    }
    if (!DEMO) requireReauth();
    clearTok('ms'); clearTok('g');
    LS.removeItem('arq.last');
    ['arq.view', 'arq.pending', 'arq.chain', 'arq.err.ms', 'arq.err.g'].forEach((k) => SS.removeItem(k));
    S.cache.clear(); S.stack = { ms: [], g: [] }; S.view = [];
    if (hadMs && !DEMO && MS.configured()) {
      location.assign(MS_AUTH + '/logout?post_logout_redirect_uri=' + encodeURIComponent(APP_URL));
      return;
    }
    showLogin('Sessão terminada.');
  }

  // ------------------------------------------------------------------ arranque
  function bind() {
    $('#btnLogin').addEventListener('click', startLogin);
    document.querySelectorAll('.tab').forEach((b) => b.addEventListener('click', () => switchTab(b.dataset.tab)));
    $('#crumbs').addEventListener('click', (e) => {
      const c = e.target.closest('[data-crumb]');
      if (c) { goCrumb(Number(c.dataset.crumb)); return; }
      const a = e.target.closest('[data-act]');
      if (!a) return;
      if (a.dataset.act === 'up') goUp();
      else if (a.dataset.act === 'refresh') { const f = cur(S.tab); if (f) invalidate(S.tab, f.id); render(); }
      else if (a.dataset.act === 'clearq') clearSearch(true);
    });
    $('#list').addEventListener('click', (e) => {
      const t = e.target;
      const lg = t.closest('[data-login]');
      if (lg) { loginOne(lg.dataset.login); return; }
      const act = t.closest('[data-act]');
      if (act && act.dataset.act === 'retry') { render(); return; }
      const row = t.closest('.row');
      if (!row) return;
      const it = S.view[Number(row.dataset.i)];
      if (!it) return;
      if (act && act.dataset.act === 'more') {
        S.sel = it;
        $('#itemName').textContent = it.name;
        openSheet('#itemSheet');
        return;
      }
      if (it.isFolder) openFolder(it); else openItem(it);
    });
    $('#list').addEventListener('keydown', (e) => {
      if ((e.key === 'Enter' || e.key === ' ') && e.target.classList && e.target.classList.contains('row')) { e.preventDefault(); e.target.click(); }
    });
    $('#fab').addEventListener('click', openAdd);
    $('#btnMenu').addEventListener('click', () => { renderAccounts(); openSheet('#menuSheet'); });
    document.querySelectorAll('.sheet').forEach((s) => s.addEventListener('click', (e) => onSheet(s, e)));
    $('#uploads').addEventListener('click', (e) => {
      if (e.target.closest('[data-act="upclose"]')) { Q.length = 0; renderUploads(); }
    });
    $('#pickFiles').addEventListener('change', (e) => onPicked(e, false, false));
    $('#pickCamera').addEventListener('change', (e) => onPicked(e, false, true));
    $('#pickFolder').addEventListener('change', (e) => onPicked(e, true, false));
    let qTimer = 0;
    $('#q').addEventListener('input', (e) => {
      clearTimeout(qTimer);
      const v = e.target.value.trim();
      qTimer = setTimeout(() => {
        if (v.length >= 2) { if (v !== S.q) { S.q = v; render(); } }
        else if (S.q) { S.q = ''; render(); }
      }, 400);
    });
    $('#q').addEventListener('keydown', (e) => {
      if (e.key === 'Escape') clearSearch(true);
      else if (e.key === 'Enter') { e.preventDefault(); e.target.blur(); }
    });
    $('#iosHintClose').addEventListener('click', () => { LS.setItem('arq.iosHint', '1'); show($('#iosHint'), false); });
    window.addEventListener('popstate', onPop);
    window.addEventListener('dragenter', onDragEnter);
    window.addEventListener('dragover', onDragOver);
    window.addEventListener('dragleave', onDragLeave);
    window.addEventListener('drop', onDrop);
    window.addEventListener('beforeunload', (e) => { if (busyUploads()) { e.preventDefault(); e.returnValue = ''; } });
    ['pointerdown', 'keydown', 'touchstart', 'wheel'].forEach((ev) => window.addEventListener(ev, touch, { passive: true }));
    document.addEventListener('visibilitychange', () => { if (!document.hidden) checkIdle(); });
    setInterval(checkIdle, 20000);
  }
  function registerSW() {
    if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
  }
  async function start() {
    P.ms = DEMO ? makeDemo('ms') : MS;
    P.g = DEMO ? makeDemo('g') : G;
    bind();
    let msg = '';
    if (!DEMO && (getTok('ms') || getTok('g')) && idleTooLong()) {
      requireReauth();
      clearTok('ms'); clearTok('g');
      msg = 'Por segurança, a sessão foi fechada após ' + LOCK_MIN + ' minutos sem utilização.';
    }
    if (!DEMO) {
      let returned = false;
      try { returned = await handleRedirect(); } catch (e) { returned = true; msg = errText(e); }
      if (returned) {
        if (continueChain()) return;
      } else {
        // Abriu a app sem vir da Microsoft/Google (ex.: «Voltar» a meio do início de sessão):
        // abandona a sequência, para não reabrir sozinha a página de início de sessão.
        SS.removeItem('arq.chain');
        SS.removeItem('arq.pending');
      }
    }
    restoreView();
    const en = enabled();
    if (en.length && en.indexOf(S.tab) < 0) S.tab = en[0];
    if (en.some((p) => hasTok(p))) {
      if (!hasTok(S.tab)) S.tab = en.find((p) => hasTok(p));
      touch();
      showMain();
      replaceView();
      render();
    } else {
      showLogin(msg || en.map((p) => getErr(p)).filter(Boolean)[0] || '');
    }
    registerSW();
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
  else start();
})();
