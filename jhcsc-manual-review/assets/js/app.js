/* JHCSC Manual Review — shared frontend core. Every page loads config.js then app.js. */
(function () {
  'use strict';
  const CFG = window.MR2_CONFIG || {};
  const KEY_TOKEN = 'mr2.token';
  const ROLE_LABEL = {STAKEHOLDER:'Stakeholder', PROPONENT:'Proponent', ITWG:'ITWG Reviewer', CHAIR:'ITWG Chair', ADMIN:'Administrator'};

  const MR2App = {
    data: null,
    roleLabel: r => ROLE_LABEL[r] || r,

    /* ---------- helpers ---------- */
    esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); },
    qs(name) { return new URLSearchParams(location.search).get(name) || ''; },
    $(sel, root) { return (root || document).querySelector(sel); },
    $$(sel, root) { return Array.from((root || document).querySelectorAll(sel)); },
    fmtDate(v, withTime) {
      if (!v) return '';
      const d = new Date(v); if (isNaN(d)) return String(v);
      return d.toLocaleDateString('en-PH', {year:'numeric', month:'short', day:'numeric'}) + (withTime ? ' ' + d.toLocaleTimeString('en-PH', {hour:'numeric', minute:'2-digit'}) : '');
    },
    /** CSS class suffix for a status string, e.g. "Referred for decision" -> "referred-for-decision" */
    slug(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, ''); },
    badge(text, kind) { return '<span class="badge badge-' + MR2App.slug(kind || text) + '">' + MR2App.esc(text) + '</span>'; },
    can(...roles) { return !!MR2App.data && roles.includes(MR2App.data.role); },

    toast(msg, type) {
      let box = document.getElementById('toasts');
      if (!box) { box = document.createElement('div'); box.id = 'toasts'; box.setAttribute('aria-live', 'polite'); document.body.appendChild(box); }
      const t = document.createElement('div'); t.className = 'toast ' + (type || 'info'); t.textContent = msg; box.appendChild(t);
      setTimeout(() => { t.classList.add('out'); setTimeout(() => t.remove(), 400); }, type === 'error' ? 7000 : 4000);
    },

    /** Run an async action while a button is disabled; shows errors as toasts. Returns result or undefined on error. */
    async busy(btn, fn) {
      const label = btn ? btn.textContent : '';
      if (btn) { btn.disabled = true; btn.dataset.label = label; btn.textContent = 'Please wait…'; }
      try { return await fn(); }
      catch (e) { MR2App.toast(e.message || String(e), 'error'); }
      finally { if (btn) { btn.disabled = false; btn.textContent = btn.dataset.label || label; } }
    },

    /* ---------- session ---------- */
    get token() { return sessionStorage.getItem(KEY_TOKEN) || ''; },
    setSession(token, data) { sessionStorage.setItem(KEY_TOKEN, token); MR2App.data = data; },
    clearSession() { sessionStorage.removeItem(KEY_TOKEN); MR2App.data = null; },
    signOut() { MR2App.clearSession(); location.href = 'index.html'; },

    /* ---------- API ---------- */
    /** POST to Apps Script as text/plain (a "simple" request, so no CORS preflight is needed). */
    async api(action, args, opts) {
      opts = opts || {};
      if (!CFG.API_URL || /PASTE_YOUR/.test(CFG.API_URL)) throw new Error('The system is not connected yet. Set API_URL in assets/js/config.js.');
      let res;
      try {
        res = await fetch(CFG.API_URL, {method:'POST', body:JSON.stringify({action:action, token:opts.noAuth ? '' : MR2App.token, args:args || {}}), headers:{'Content-Type':'text/plain;charset=utf-8'}, redirect:'follow'});
      } catch (e) { throw new Error('Cannot reach the server. Check your internet connection and try again.'); }
      let json;
      try { json = await res.json(); } catch (e) { throw new Error('The server sent an unexpected reply. Check that the Apps Script deployment allows "Anyone" access.'); }
      if (!json.ok) {
        const msg = String(json.error || 'Something went wrong.');
        if (msg.indexOf('SESSION_ENDED') === 0 && !opts.noAuth) {
          MR2App.clearSession();
          sessionStorage.setItem('mr2.next', location.pathname.split('/').pop() + location.search);
          location.href = 'index.html?expired=1';
        }
        throw new Error(msg.replace(/^SESSION_ENDED:\s*/, ''));
      }
      return json.data;
    },
    /** Call a data-returning action, store the fresh data, and toast any "notice". */
    async act(action, args) {
      const d = await MR2App.api(action, args);
      if (d && d.role) { MR2App.data = d; if (d.notice) MR2App.toast(d.notice, 'success'); }
      return d;
    },
    async refresh() { MR2App.data = await MR2App.api('getData'); return MR2App.data; },

    /* ---------- page shell ---------- */
    /**
     * mount({page, roles, public})
     *  - page: nav key to highlight; roles: allowed roles (others see a friendly message)
     *  - Ensures a session (redirects to index.html when absent), loads data, draws header/footer.
     * Resolves with the data object.
     */
    async mount(opts) {
      opts = opts || {};
      const main = document.getElementById('main');
      if (!MR2App.token) {
        sessionStorage.setItem('mr2.next', location.pathname.split('/').pop() + location.search);
        location.href = 'index.html'; return new Promise(() => {});
      }
      if (main) main.innerHTML = '<div class="loading"><div class="spinner"></div><p>Loading…</p></div>';
      try { await MR2App.refresh(); }
      catch (e) { if (main) main.innerHTML = '<div class="card error-card"><h2>Unable to load</h2><p>' + MR2App.esc(e.message) + '</p><p><button class="btn btn-primary" onclick="location.reload()">Try again</button></p></div>'; throw e; }
      MR2App.drawShell(opts.page);
      if (opts.roles && !opts.roles.includes(MR2App.data.role)) {
        main.innerHTML = '<div class="card"><h2>Not available for your role</h2><p>This page is for: <strong>' + opts.roles.map(MR2App.roleLabel).join(', ') + '</strong>. You are signed in as <strong>' + MR2App.roleLabel(MR2App.data.role) + '</strong>.</p><p><a class="btn btn-primary" href="index.html">Switch role</a></p></div>';
        return new Promise(() => {});
      }
      return MR2App.data;
    },

    navItems() {
      const r = MR2App.data.role, items = [
        ['home', 'Home', 'home.html'], ['library', 'Manual library', 'library.html'], ['issues', 'Issues', 'issues.html'], ['submit', 'Submit comment', 'submit.html']];
      if (r === 'STAKEHOLDER') items.push(['access', 'Become a reviewer', 'access.html']);
      if (['PROPONENT', 'ITWG', 'CHAIR', 'ADMIN'].includes(r)) items.push(['workspace', 'Workspace', 'workspace.html']);
      if (['ADMIN', 'CHAIR'].includes(r)) items.push(['admin', r === 'ADMIN' ? 'Admin' : 'Access requests', 'admin.html']);
      return items;
    },

    drawShell(active) {
      const d = MR2App.data, hdr = document.getElementById('app-header'), ftr = document.getElementById('app-footer');
      if (hdr) {
        const logo = '<img class="brand-logo" src="' + MR2App.esc(d.logoUrl ? MR2App.driveImg(d.logoUrl) : 'assets/logo.png') + '" alt="College seal" onerror="this.onerror=null;this.src=\'assets/logo.png\'">';
        hdr.innerHTML = '<header class="site-header"><div class="container header-row">' +
          '<a class="brand" href="home.html">' + logo + '<span><strong>' + MR2App.esc(d.school) + '</strong><small>Manual Review · Stakeholder Consultation</small></span></a>' +
          '<div class="who"><span class="who-name">' + MR2App.esc(d.name || 'Guest') + '</span>' + MR2App.badge(MR2App.roleLabel(d.role), 'role-' + d.role.toLowerCase()) +
          '<button class="btn btn-ghost btn-sm" id="signout">Switch role</button></div></div>' +
          '<nav class="container nav" aria-label="Main">' + MR2App.navItems().map(i => '<a href="' + i[2] + '"' + (i[0] === active ? ' class="active" aria-current="page"' : '') + '>' + i[1] + '</a>').join('') + '</nav></header>';
        document.getElementById('signout').onclick = MR2App.signOut;
      }
      if (ftr) ftr.innerHTML = '<footer class="site-footer"><div class="container"><p>' + MR2App.esc(d.cycleName || '') + (d.cycleDates ? ' · ' + MR2App.esc(d.cycleDates) : '') + '</p><p class="muted">' + MR2App.esc(d.privacyNotice || '') + '</p></div></footer>';
      document.title = (document.title.split('|')[0].trim() || 'JHCSC Manual Review') + ' | ' + d.school;
    },

    /** Convert a Drive share link / file id into a directly embeddable image URL when possible. */
    driveImg(u) {
      const m = String(u || '').match(/[-\w]{25,}/);
      return /^https?:\/\/(?!drive\.google)/.test(u) || !m ? u : 'https://drive.google.com/thumbnail?id=' + m[0] + '&sz=w200';
    },

    /* ---------- reusable UI ---------- */
    modal(html, opts) {
      opts = opts || {};
      const wrap = document.createElement('div'); wrap.className = 'modal-wrap';
      wrap.innerHTML = '<div class="modal ' + (opts.wide ? 'wide' : '') + '" role="dialog" aria-modal="true"><button class="modal-x" aria-label="Close">×</button>' + html + '</div>';
      const close = () => { wrap.remove(); document.removeEventListener('keydown', onKey); if (opts.onClose) opts.onClose(); };
      const onKey = e => { if (e.key === 'Escape') close(); };
      wrap.addEventListener('mousedown', e => { if (e.target === wrap) close(); });
      wrap.querySelector('.modal-x').onclick = close; document.addEventListener('keydown', onKey);
      document.body.appendChild(wrap); return {el: wrap, close: close};
    },
    manualOptions(selected, includeBlank) {
      return (includeBlank ? '<option value="">Choose a manual…</option>' : '') + MR2App.data.manuals.map(m =>
        '<option value="' + MR2App.esc(m['Review ID']) + '"' + (m['Review ID'] === selected ? ' selected' : '') + '>' + MR2App.esc(m['Manual title']) + ' (' + MR2App.esc(m['Review ID']) + ')</option>').join('');
    },
    download(filename, text, mime) {
      const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], {type: mime || 'text/csv'})); a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    },
    readFile(file) { return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result)); r.onerror = () => rej(new Error('Could not read that file.')); r.readAsText(file); }); }
  };
  window.MR2App = MR2App;
})();
