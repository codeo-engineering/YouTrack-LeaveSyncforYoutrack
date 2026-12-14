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
  // Dates follow the date format in the user's YouTrack profile (Profile → General → Date format),
  // e.g. "d MMM yyyy", "dd.MM.yyyy", "MM/dd/yyyy". Loaded once in LT.connect; this is the default.
  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const WEEKDAYS_LONG = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const DEFAULT_PATTERN = 'd MMM yyyy';
  LT.datePattern = DEFAULT_PATTERN;

  /** Splits a Java-style date pattern into tokens: { t: 'd'|'dd'|'M'|'MM'|'MMM'|'MMMM'|'yy'|'yyyy'|'E'|'EEEE' } or { lit }. */
  function tokens(pattern) {
    const out = [];
    const re = /(d+|M+|y+|E+|'[^']*'|.)/g;
    let m;
    while ((m = re.exec(pattern))) {
      const x = m[1], c = x[0];
      if (c === 'd') out.push({ t: x.length >= 2 ? 'dd' : 'd' });
      else if (c === 'M') out.push({ t: x.length >= 4 ? 'MMMM' : x.length === 3 ? 'MMM' : x.length === 2 ? 'MM' : 'M' });
      else if (c === 'y') out.push({ t: x.length === 2 ? 'yy' : 'yyyy' });
      else if (c === 'E') out.push({ t: x.length >= 4 ? 'EEEE' : 'E' });
      else if (c === "'") out.push({ lit: x.slice(1, -1) || "'" });
      else if (/[A-Za-z]/.test(c)) continue; // time letters (H, m, a …) are not used in date patterns
      else out.push({ lit: x });
    }
    return out;
  }
  function usable(pattern) {
    const t = tokens(pattern).map(x => x.t).filter(Boolean);
    return t.some(x => x[0] === 'd') && t.some(x => x[0] === 'M') && t.some(x => x[0] === 'y');
  }
  LT.setDatePattern = function (pattern) {
    LT.datePattern = pattern && usable(String(pattern)) ? String(pattern) : DEFAULT_PATTERN;
  };

  /** Formats an ISO date (yyyy-mm-dd) with the given or the user's pattern. */
  LT.fmt = function (iso, pattern) {
    if (!iso) return '';
    const p = String(iso).slice(0, 10).split('-');
    const y = +p[0], mo = +p[1], d = +p[2];
    if (!y || !mo || !d) return String(iso);
    const wd = new Date(Date.UTC(y, mo - 1, d)).getUTCDay();
    return tokens(pattern || LT.datePattern).map(x => {
      switch (x.t) {
        case 'd': return String(d);
        case 'dd': return String(d).padStart(2, '0');
        case 'M': return String(mo);
        case 'MM': return String(mo).padStart(2, '0');
        case 'MMM': return MONTHS[mo - 1];
        case 'MMMM': return MONTHS_LONG[mo - 1];
        case 'yy': return String(y).slice(-2);
        case 'yyyy': return String(y);
        case 'E': return WEEKDAYS[wd];
        case 'EEEE': return WEEKDAYS_LONG[wd];
        default: return x.lit;
      }
    }).join('');
  };

  /** "dd.mm.yyyy, e.g. 31.12.2026" – used in error messages. */
  LT.dateExample = function () { return LT.patternHint() + ', e.g. ' + LT.fmt('2026-12-31'); };

  /** How the pattern reads in an input placeholder, e.g. "dd.mm.yyyy" or "d mmm yyyy". */
  LT.patternHint = function (pattern) {
    return tokens(pattern || LT.datePattern).filter(x => !(x.t && x.t[0] === 'E')).map(x => x.t ? x.t.toLowerCase() : x.lit).join('').replace(/^[^a-z0-9]+|[^a-z0-9]+$/g, '');
  };

  /**
   * Parses a typed date in the user's pattern (separators are flexible, month names can be short or
   * long). ISO yyyy-mm-dd is always accepted. Returns yyyy-mm-dd, or null if it isn't a real date.
   */
  LT.parseDate = function (text, pattern) {
    const s = String(text || '').trim();
    if (!s) return null;
    let y, mo, d;
    const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
    if (iso) { y = +iso[1]; mo = +iso[2]; d = +iso[3]; }
    else {
      const order = [];
      let rx = '';
      tokens(pattern || LT.datePattern).forEach(x => {
        if (!x.t) { rx += /\s/.test(x.lit) || /[.\/\-,]/.test(x.lit) ? '[\\s.\\/\\-,]*' : x.lit.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); return; }
        if (x.t[0] === 'E') { rx += '(?:[A-Za-z]+[\\s,.]*)?'; return; }
        order.push(x.t);
        rx += x.t === 'yyyy' ? '(\\d{4})' : x.t === 'yy' ? '(\\d{2}|\\d{4})' : (x.t === 'MMM' || x.t === 'MMMM') ? '([A-Za-z]+|\\d{1,2})' : '(\\d{1,2})';
      });
      const m = new RegExp('^\\s*' + rx + '\\s*$').exec(s);
      if (!m) return null;
      order.forEach((t, k) => {
        const v = m[k + 1];
        if (t[0] === 'd') d = +v;
        else if (t[0] === 'y') { y = +v; if (v.length === 2) y += y < 70 ? 2000 : 1900; }
        else if (/^\d+$/.test(v)) mo = +v;
        else {
          const k3 = v.slice(0, 3).toLowerCase();
          mo = MONTHS.findIndex(n => n.toLowerCase() === k3) + 1;
        }
      });
    }
    if (!y || !mo || !d || mo > 12 || d > 31) return null;
    const dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null; // e.g. 31 Feb
    return String(y).padStart(4, '0') + '-' + String(mo).padStart(2, '0') + '-' + String(d).padStart(2, '0');
  };

  LT.date = function (iso) {
    if (!iso) return '—';
    return LT.fmt(iso);
  };
  LT.range = function (a, b) {
    if (!a) return '—';
    if (!b || a === b) return LT.date(a);
    if (LT.datePattern === DEFAULT_PATTERN) { // compact form for the default "d MMM yyyy" pattern
      const pa = a.split('-'), pb = b.split('-');
      if (pa[0] === pb[0] && pa[1] === pb[1]) return (+pa[2]) + '–' + LT.date(b);
      if (pa[0] === pb[0]) return (+pa[2]) + ' ' + MONTHS[+pa[1] - 1] + ' – ' + LT.date(b);
    }
    return LT.date(a) + ' – ' + LT.date(b);
  };

  /**
   * A date field that can be typed in the user's date format, with a calendar button.
   * The element's .value is the ISO date (yyyy-mm-dd) or '' when empty or not a valid date, so it can
   * be used like <input type="date">. A 'change' event fires when a new date is committed.
   * opts: { value, 'aria-label', required, onchange(iso) }
   */
  LT.dateInput = function (opts) {
    opts = opts || {};
    let iso = opts.value ? String(opts.value).slice(0, 10) : '';
    const text = LT.h('input', { type: 'text', class: 'date-text', placeholder: LT.patternHint(), value: iso ? LT.fmt(iso) : '',
      'aria-label': opts['aria-label'] || 'Date', autocomplete: 'off', spellcheck: 'false' });
    const picker = LT.h('input', { type: 'date', class: 'date-picker', tabindex: '-1', 'aria-hidden': 'true', value: iso });
    const btn = LT.h('button', { type: 'button', class: 'date-btn', title: 'Pick a date', 'aria-label': 'Pick a date' });
    btn.innerHTML = '<svg viewBox="0 0 20 20" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="2.75" y="4" width="14.5" height="13" rx="2"/><path d="M2.75 8h14.5M6.5 2.5v3M13.5 2.5v3"/></svg>';
    const wrap = LT.h('span', { class: 'date-field' }, text, btn, picker);
    function setInvalid(bad) {
      wrap.classList.toggle('invalid', bad);
      text.setAttribute('aria-invalid', bad ? 'true' : 'false');
      text.title = bad ? 'Enter a date like ' + LT.fmt('2026-12-31') : '';
    }
    function commit(next, fromText) {
      if (next === iso) { if (!fromText && next) text.value = LT.fmt(next); return; }
      iso = next;
      picker.value = iso;
      if (iso) text.value = LT.fmt(iso);
      if (opts.onchange) opts.onchange(iso);
      wrap.dispatchEvent(new Event('change'));
    }
    function fromText() {
      const raw = text.value.trim();
      if (!raw) { setInvalid(!!opts.required); commit('', true); return; }
      const parsed = LT.parseDate(raw);
      setInvalid(!parsed);
      if (parsed) commit(parsed, true);
    }
    text.addEventListener('blur', fromText);
    text.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); fromText(); } });
    text.addEventListener('input', () => { if (wrap.classList.contains('invalid') && LT.parseDate(text.value)) setInvalid(false); });
    btn.addEventListener('click', () => {
      try { if (picker.showPicker) { picker.showPicker(); return; } } catch (e) { /* fall through */ }
      picker.focus(); picker.click();
    });
    picker.addEventListener('change', () => { setInvalid(false); commit(picker.value || '', false); });
    Object.defineProperty(wrap, 'value', {
      get: () => (wrap.classList.contains('invalid') ? '' : iso),
      set: v => { iso = v ? String(v).slice(0, 10) : ''; picker.value = iso; text.value = iso ? LT.fmt(iso) : ''; setInvalid(false); }
    });
    /** True when the field holds text that isn't a valid date. */
    wrap.isInvalid = () => wrap.classList.contains('invalid');
    return wrap;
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
    await loadDateFormat();
    return LT.host;
  };
  /** Reads the date format from the user's YouTrack profile. Falls back to "d MMM yyyy". */
  async function loadDateFormat() {
    let pattern = null;
    try { pattern = new URLSearchParams(location.search).get('datePattern'); } catch (e) { /* ignore */ }
    if (!pattern) {
      try {
        const me = await LT.host.fetchYouTrack('users/me?fields=profiles(general(dateFieldFormat(datePattern,pattern)))');
        const f = me && me.profiles && me.profiles.general && me.profiles.general.dateFieldFormat;
        pattern = f && (f.datePattern || (f.pattern ? String(f.pattern).replace(/[\sT,]*[Hhkm].*$/, '') : null));
      } catch (e) { /* keep the default */ }
    }
    LT.setDatePattern(pattern);
  }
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
  LT.syncAndWait = async function (path, body, resumePath) {
    const busy = function (p) { return p === 'started' || p === 'resumed' || p === 'running'; };
    let r = await LT.post(path, body);
    const ran = busy(r && r.phase) || (r && (r.phase === 'paused' || r.phase === 'done'));
    const until = Date.now() + 3 * 60000;
    let resumes = 0;
    while (r && Date.now() < until) {
      if (r.phase === 'paused' && resumes < 20) { resumes++; r = await LT.post(resumePath || 'sync', {}); continue; }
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
