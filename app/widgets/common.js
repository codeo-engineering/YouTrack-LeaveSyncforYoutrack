/* Leave Sync for YouTrack – shared widget helpers (exposed as window.LT). */
(function () {
  const LT = {};

  // ---- tiny DOM builder ----
  LT.h = function (tag, attrs) {
    const el = document.createElement(tag);
    const children = Array.prototype.slice.call(arguments, 2);
    if (attrs) {
      Object.keys(attrs).forEach(function (k) {
        const v = attrs[k];
        if (v === null || v === undefined || v === false) return;
        if (k === 'class') el.className = v;
        else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
        else if (k.indexOf('on') === 0 && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
        else if (k === 'value') el.value = v;
        else if (k === 'checked') el.checked = !!v;
        else if (k === 'html') el.innerHTML = v;
        else el.setAttribute(k, v === true ? '' : v);
      });
    }
    append(el, children);
    return el;
  };
  function append(el, children) {
    children.forEach(function (c) {
      if (c === null || c === undefined || c === false) return;
      if (Array.isArray(c)) return append(el, c);
      el.appendChild(c instanceof Node ? c : document.createTextNode(String(c)));
    });
  }
  LT.clear = function (el) { while (el.firstChild) el.removeChild(el.firstChild); return el; };

  // ---- formatting ----
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  LT.date = function (iso) {
    if (!iso) return '—';
    const p = String(iso).slice(0, 10).split('-');
    return (+p[2]) + ' ' + MONTHS[+p[1] - 1] + ' ' + p[0];
  };
  LT.range = function (a, b) {
    if (!a) return '—';
    if (!b || a === b) return LT.date(a);
    const pa = a.split('-'), pb = b.split('-');
    if (pa[0] === pb[0] && pa[1] === pb[1]) return (+pa[2]) + '–' + LT.date(b);
    if (pa[0] === pb[0]) return (+pa[2]) + ' ' + MONTHS[+pa[1] - 1] + ' – ' + LT.date(b);
    return LT.date(a) + ' – ' + LT.date(b);
  };
  LT.n = function (x) {
    const v = Math.round((+x || 0) * 100) / 100;
    return (Object.is(v, -0) ? 0 : v).toLocaleString('en-US', { maximumFractionDigits: 2 });
  };
  LT.days = function (d) {
    const v = Math.round((+d || 0) * 100) / 100;
    return LT.n(v) + (Math.abs(v) === 1 ? ' day' : ' days');
  };
  LT.hours = function (h) { return LT.n(h) + ' h'; };
  LT.signed = function (d) { const v = +d || 0; return (v > 0 ? '+' : '') + LT.n(v); };
  LT.signedDays = function (d) { const v = +d || 0; return (v > 0 ? '+' : '') + LT.days(v); };
  LT.ago = function (iso) {
    if (!iso) return 'never';
    const s = Math.round((Date.now() - Date.parse(iso)) / 1000);
    if (s < 60) return 'just now';
    if (s < 3600) return Math.round(s / 60) + ' min ago';
    if (s < 86400) return Math.round(s / 3600) + ' h ago';
    return LT.date(iso.slice(0, 10));
  };
  LT.time = function (isoTs, offsetMinutes) {
    const d = new Date(Date.parse(isoTs) + (offsetMinutes || 180) * 60000);
    return String(d.getUTCHours()).padStart(2, '0') + ':' + String(d.getUTCMinutes()).padStart(2, '0');
  };

  // ---- host / API ----
  LT.connect = async function () {
    LT.host = await YTApp.register();
    return LT.host;
  };
  function errorText(e) {
    if (!e) return 'Request failed';
    const d = e.data || e.body || e.response;
    if (d && d.error) return d.error;
    if (typeof d === 'string') { try { return JSON.parse(d).error || d; } catch (x) { return d; } }
    return e.message || String(e);
  }
  LT.api = async function (path, opts) {
    let res;
    try {
      res = await LT.host.fetchApp('api/' + path, opts || {});
    } catch (e) {
      throw new Error(errorText(e));
    }
    if (res && res.ok === false && res.error) throw new Error(res.error);
    return res;
  };
  LT.get = function (path, query) { return LT.api(path, query ? { query: query } : {}); };
  LT.post = function (path, body) { return LT.api(path, { method: 'POST', body: body || {} }); };

  /**
   * Starts a Teams refresh and waits until it has finished. The backend answers at once and talks to
   * Microsoft in the background, so this polls api/sync-status. A refresh that paused at the
   * async-step limit (very large teams) is resumed automatically.
   * In demo mode the refresh finishes inside the request (phase 'done').
   * Resolves to the last status, with ran = true when a refresh actually took place.
   */
  LT.syncAndWait = async function (path, body) {
    const busy = function (p) { return p === 'started' || p === 'resumed' || p === 'running'; };
    let r = await LT.post(path, body);
    const ran = busy(r && r.phase) || (r && (r.phase === 'paused' || r.phase === 'done'));
    const until = Date.now() + 3 * 60000;
    let resumes = 0;
    while (r && Date.now() < until) {
      if (r.phase === 'paused' && resumes < 20) { resumes++; r = await LT.post('sync', {}); continue; }
      if (!busy(r.phase)) break;
      await new Promise(function (res) { setTimeout(res, 2000); });
      r = await LT.get('sync-status');
    }
    return Object.assign({}, r, { ran: !!ran });
  };

  // ---- toast ----
  let toastTimer = null;
  LT.toast = function (msg, isError) {
    let el = document.getElementById('lt-toast');
    if (!el) { el = LT.h('div', { id: 'lt-toast' }); document.body.appendChild(el); }
    el.className = 'toast' + (isError ? ' error' : '');
    el.textContent = msg;
    el.style.display = 'block';
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.style.display = 'none'; }, isError ? 6000 : 2500);
  };

  // ---- theme: follows the theme selected in YouTrack ----
  // YouTrack marks its dark theme with the ring-ui-theme-dark class on <body> inside the app frame.
  // The operating system's prefers-color-scheme is deliberately ignored: YouTrack can be light on a
  // dark OS and the other way round. The class is watched, so switching the theme in YouTrack applies
  // right away. Local previews can pass ?theme=dark to imitate the YouTrack dark theme.
  const DARK_CLASS = 'ring-ui-theme-dark';
  function youTrackDark() {
    return !!((document.body && document.body.classList.contains(DARK_CLASS)) ||
      document.documentElement.classList.contains(DARK_CLASS));
  }
  function applyTheme() {
    const theme = youTrackDark() ? 'dark' : 'light';
    if (document.documentElement.getAttribute('data-theme') !== theme) document.documentElement.setAttribute('data-theme', theme);
  }
  LT.initTheme = function () {
    try {
      if (new URLSearchParams(location.search).get('theme') === 'dark' && document.body) document.body.classList.add(DARK_CLASS);
    } catch (e) { /* ignore */ }
    applyTheme();
    if (window.MutationObserver) {
      const watch = new MutationObserver(applyTheme);
      watch.observe(document.documentElement, { attributes: true, attributeFilter: ['class'] });
      if (document.body) watch.observe(document.body, { attributes: true, attributeFilter: ['class'] });
    }
  };

  window.LT = LT;
})();
