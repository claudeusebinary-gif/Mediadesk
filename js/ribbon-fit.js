(function () {
  var tools = document.getElementById('doctools'); if (!tools) return;
  var docs = document.getElementById('docs');
  var docbody = document.getElementById('docbody');
  var docside = document.getElementById('docside');
  var KMIN = 0.82, SMIN = 0.5, SMAX = 1.3;
  var busy = false, raf = 0, tmr = 0, H = 0, lastW = 0, doneW = new WeakMap(), fitCache = new WeakMap();
  var lastSide = docs ? (docs.classList.contains('sidehide') && !docs.classList.contains('sideopen')) : false;

  function target(w) { return Math.max(0.9, Math.min(1.0, (w || tools.clientWidth) / 1700)); }
  function maxFit(lo, hi, apply, fits) {
    for (var i = 0; i < 5; i++) { var m = (lo + hi) / 2; apply(m); if (fits()) lo = m; else hi = m; }
    apply(lo); return lo;
  }

  function getCached(p, w) {
    var m = fitCache.get(p); if (!m) return null;
    var key = Math.round(w / 2) * 2;
    return m[key] || null;
  }
  function setCached(p, w, k, s) {
    var m = fitCache.get(p); if (!m) { m = Object.create(null); fitCache.set(p, m); }
    var key = Math.round(w / 2) * 2;
    m[key] = { k: k, s: s };
  }

  function fitPane(p, opts) {
    if (!p || p.hidden || !p.clientWidth) return;
    var animate = !!(opts && opts.animate);
    var targetW = (opts && opts.targetW > 0) ? opts.targetW : tools.clientWidth;
    if (!targetW) return;
    var prevW = doneW.get(p);
    if (prevW && Math.abs(prevW - targetW) <= 1) return;               /* already fitted at this width */

    var home = p.getAttribute('data-p') === 'home';
    function put(kv, sv) {
      p.style.setProperty('--k', kv.toFixed(3)); p.style.setProperty('--s', sv.toFixed(3));
    }

    /* Fast path: cached (k, s) for this pane & width -> zero synchronous layout thrash */
    var cached = getCached(p, targetW);
    if (cached) {
      if (!animate) p.classList.add('rf-measuring');
      put(cached.k, cached.s);
      if (!animate) { void p.offsetWidth; p.classList.remove('rf-measuring'); }
      doneW.set(p, targetW);
      return;
    }

    var cs = getComputedStyle(p);
    var oldK = parseFloat(cs.getPropertyValue('--k')); if (!isFinite(oldK)) oldK = 1;
    var oldS = parseFloat(cs.getPropertyValue('--s')); if (!isFinite(oldS)) oldS = 1;

    p.classList.add('rf-measuring');
    var pinnedW = (opts && opts.targetW > 0 && Math.abs(opts.targetW - p.clientWidth) > 1);
    if (pinnedW) { p.style.boxSizing = 'border-box'; p.style.width = targetW + 'px'; }

    var K = target(targetW), k = K, s = 1;
    function fits() { return p.scrollWidth <= p.clientWidth + 1; }
    put(k, s);
    if (!fits()) {
      s = SMIN; put(k, s);
      if (fits()) { maxFit(SMIN, 1, function (v) { s = v; put(k, s); }, fits); }
      else { s = SMIN; maxFit(KMIN, K, function (v) { k = v; put(k, s); }, fits); }
    } else if (!home) {
      maxFit(1, SMAX, function (v) { s = v; put(k, s); }, fits);
    }

    if (pinnedW) { p.style.width = ''; p.style.boxSizing = ''; }
    setCached(p, targetW, k, s);

    if (animate && (Math.abs(k - oldK) > 0.001 || Math.abs(s - oldS) > 0.001)) {
      put(oldK, oldS);
      void p.offsetWidth;                                               /* commit start values before transition */
      p.classList.remove('rf-measuring');
      put(k, s);
    } else {
      put(k, s);
      p.classList.remove('rf-measuring');
    }

    if (home && !animate && typeof window.__fitGal === 'function') window.__fitGal();
    doneW.set(p, targetW);
  }

  function measureH(p) {                                                /* every tab gets the tallest height */
    if (!p.children.length) return;
    var h = p.offsetHeight;
    if (h > H) {
      H = h;
      tools.style.setProperty('--ph', H + 'px');
      document.documentElement.style.setProperty('--md-rib-h', H + 'px');
    }
  }

  function fitActive(opts) {
    [].forEach.call(tools.querySelectorAll('.rpane:not([hidden])'), function (p) {
      busy = true; try { fitPane(p, opts); if (!opts || !opts.animate) measureH(p); } finally { busy = false; }
    });
  }

  function onShow() { cancelAnimationFrame(raf); raf = requestAnimationFrame(function () { fitActive({ animate: false }); }); }

  function onSize() {
    clearTimeout(tmr);
    tmr = setTimeout(function () {
      var W = tools.clientWidth; if (!W || Math.abs(W - lastW) <= 1) return; lastW = W;
      fitActive({ animate: true });
    }, 120);
  }

  function onSideToggle() {
    if (!docs || !docbody || !docside) return;
    var closed = docs.classList.contains('sidehide') && !docs.classList.contains('sideopen');
    if (closed === lastSide) return;
    lastSide = closed;
    var sideCS = getComputedStyle(docside);
    if (sideCS.position === 'absolute' || sideCS.display === 'none') return;
    var bodyW = docbody.clientWidth;
    if (!bodyW) return;
    var targetW = Math.max(320, bodyW - (closed ? 52 : 290));
    clearTimeout(tmr);
    lastW = targetW;
    fitActive({ animate: true, targetW: targetW });
  }

  var mo = new MutationObserver(onShow);
  mo.observe(tools, { subtree: true, attributes: true, attributeFilter: ['hidden'] });
  if (docs) {
    new MutationObserver(onSideToggle).observe(docs, { attributes: true, attributeFilter: ['class'] });
  }
  if (window.ResizeObserver) new ResizeObserver(onSize).observe(tools);
  window.addEventListener('resize', function () { if (!busy) onSize(); });
  window.addEventListener('load', function () { lastW = 0; setTimeout(function () { fitActive({ animate: false }); }, 300); });
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(function () { fitCache = new WeakMap(); lastW = 0; fitActive({ animate: false }); });
  lastW = 0; onSize();
})();
