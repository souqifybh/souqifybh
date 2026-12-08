/* =====================================================================
   SOUQIFY-BH  ·  LUXE MOTION ENGINE
   ---------------------------------------------------------------------
   Presentation only. It never touches orders, payments, auth, API calls,
   passwords or keys. It *wraps* a handful of existing global functions
   (flyToCart, bumpCartIcon, openCart, renderCart, openProduct …) and
   always calls the original, so every existing feature behaves the same.
   Everything is defensive: if anything here throws, the store still works.
   ===================================================================== */
(function () {
  'use strict';

  var doc = document, root = doc.documentElement;
  var RM = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
  var FINE = window.matchMedia && matchMedia('(hover:hover) and (pointer:fine)').matches;
  var LX = window.LX = { flightUntil: 0, warp: 0 };

  function $(s, c) { return (c || doc).querySelector(s); }
  function $$(s, c) { return Array.prototype.slice.call((c || doc).querySelectorAll(s)); }
  function safe(fn) { return function () { try { return fn.apply(this, arguments); } catch (e) { if (window.console) console.warn('[luxe]', e); } }; }
  function clamp(v, a, b) { return Math.min(b, Math.max(a, v)); }
  function lerp(a, b, t) { return a + (b - a) * t; }
  function ease(t) { return t < .5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2; }
  function easeOut(t) { return 1 - Math.pow(1 - t, 3); }
  var NS = 'http://www.w3.org/2000/svg';

  /* Bahrain has no DST: UTC+3 all year. Used for every clock on the page. */
  function bahrain(real) {
    var d = new Date(Date.now() + (real ? 0 : LX.warp));
    var t = d.getTime() + 3 * 3600e3;
    var b = new Date(t);
    return { h: b.getUTCHours(), m: b.getUTCMinutes(), s: b.getUTCSeconds(), ms: b.getUTCMilliseconds(), date: b.getUTCDate(), dow: b.getUTCDay() };
  }

  /* ------------------------------------------------------------------
     1 · INTRO + READY STATE
     ------------------------------------------------------------------ */
  var initIntro = safe(function () {
    var intro = $('#introScreen');
    var dial = $('.lx-intro-dial');
    if (dial) {
      var t = bahrain(true);
      var h = (t.h % 12) * 30 + t.m * .5, m = t.m * 6 + t.s * .1, s = t.s * 6;
      dial.style.setProperty('--ha', (h + 360) + 'deg');
      dial.style.setProperty('--ma', (m + 720) + 'deg');
      dial.style.setProperty('--sa', (s + 1080) + 'deg');
    }
    function ready() { requestAnimationFrame(function () { requestAnimationFrame(function () { root.classList.add('lx-ready'); }); }); }
    if (root.classList.contains('lx-seen') || !intro) { ready(); return; }
    var done = false;
    var mo = new MutationObserver(function () {
      if (!done && intro.classList.contains('hide')) { done = true; mo.disconnect(); setTimeout(ready, RM ? 0 : 520); }
    });
    mo.observe(intro, { attributes: true, attributeFilter: ['class'] });
    if (intro.classList.contains('hide')) { done = true; ready(); }
    setTimeout(function () { if (!done) { done = true; ready(); } }, 7000); // never leave the hero hidden
  });

  /* ------------------------------------------------------------------
     2 · HEADER ICONS  (swap emoji for engraved line icons)
     ------------------------------------------------------------------ */
  var ICONS = {
    search: '<svg class="lx-ic" viewBox="0 0 24 24"><circle cx="11" cy="11" r="6.5"/><path d="M20 20l-4.2-4.2"/></svg>',
    globe: '<svg class="lx-ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="8.5"/><path d="M3.5 12h17M12 3.5c2.6 2.4 3.8 5.2 3.8 8.5s-1.2 6.1-3.8 8.5c-2.6-2.4-3.8-5.2-3.8-8.5S9.4 5.9 12 3.5z"/></svg>',
    bell: '<svg class="lx-ic" viewBox="0 0 24 24"><path d="M6 16.5V11a6 6 0 0112 0v5.5l1.5 1.5h-15L6 16.5z"/><path d="M10 20.5a2 2 0 004 0"/></svg>',
    gear: '<svg class="lx-gear" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M12 2.8l1.3 2.4 2.7-.5.9 2.6 2.6.9-.5 2.7 2.4 1.3-2.4 1.3.5 2.7-2.6.9-.9 2.6-2.7-.5L12 21.2l-1.3-2.4-2.7.5-.9-2.6-2.6-.9.5-2.7L2.6 12l2.4-1.3-.5-2.7 2.6-.9.9-2.6 2.7.5L12 2.8z"/></svg>'
  };
  var initHeaderIcons = safe(function () {
    function swapEmoji(btn, svg) {
      if (!btn || btn.getAttribute('data-lx-ic')) return;
      var nodes = Array.prototype.slice.call(btn.childNodes);
      for (var i = 0; i < nodes.length; i++) {
        var n = nodes[i];
        if (n.nodeType === 3 && /\S/.test(n.nodeValue)) {
          var tpl = doc.createElement('span'); tpl.innerHTML = svg;
          btn.replaceChild(tpl.firstChild, n);
          btn.setAttribute('data-lx-ic', '1'); return;
        }
      }
    }
    $$('.icon-btn[aria-label="Search"], .header-search-go').forEach(function (b) { swapEmoji(b, ICONS.search); });
    swapEmoji($('#langBtn'), ICONS.globe);
    $$('.notif-btn').forEach(function (b) { swapEmoji(b, ICONS.bell); });
    $$('.cart-btn').forEach(function (b) {
      if (b.querySelector('.lx-gear')) return;
      var tpl = doc.createElement('span'); tpl.innerHTML = ICONS.gear;
      b.insertBefore(tpl.firstChild, b.firstChild);
    });
  });

  /* ------------------------------------------------------------------
     3 · SCROLL ENGINE  (progress line, hero parallax, bezel, marquee)
     ------------------------------------------------------------------ */
  var heroEl, watchStage, progressBar, marqueeTrack, marqueeX = 0, lastY = 0, vel = 0, scrollY = 0;
  var bezelEl = null, bezelBase = 0;

  var initScroll = safe(function () {
    progressBar = doc.createElement('div'); progressBar.id = 'lxProgress'; progressBar.innerHTML = '<i></i>';
    doc.body.appendChild(progressBar);
    var sweep = doc.createElement('div'); sweep.id = 'lxSweep'; doc.body.appendChild(sweep);
    heroEl = $('#lxHero'); watchStage = $('.lx-watch-stage'); marqueeTrack = $('.lx-marquee-track');
    var ticking = false;
    function onScroll() {
      scrollY = window.pageYOffset || 0;
      if (!ticking) { ticking = true; requestAnimationFrame(frame); }
    }
    function frame() {
      ticking = false;
      var max = Math.max(1, doc.documentElement.scrollHeight - innerHeight);
      var bar = progressBar.firstChild; if (bar) bar.style.transform = 'scaleX(' + clamp(scrollY / max, 0, 1).toFixed(4) + ')';
      if (heroEl && !RM) {
        var hh = heroEl.offsetHeight || 700;
        if (scrollY < hh * 1.3) {
          var p = clamp(scrollY / hh, 0, 1.3);
          if (watchStage) watchStage.style.setProperty('--lx-par', (p * -60).toFixed(1) + 'px');
          bezelBase = scrollY * .12;
        }
      }
    }
    window.addEventListener('scroll', onScroll, { passive: true });
    onScroll();
  });

  LX.sweep = function () {
    var s = $('#lxSweep'); if (!s || RM) return;
    s.classList.remove('go'); void s.offsetWidth; s.classList.add('go');
  };

  /* marquee: drifts on its own, speeds up and reverses with scroll velocity */
  var initMarquee = safe(function () {
    var track = $('.lx-marquee-track'); if (!track || RM) return;
    var half = 0, running = false, visible = false;
    function measure() { half = track.scrollWidth / 2; }
    measure(); window.addEventListener('resize', measure);
    window.addEventListener('load', measure);
    var dir = -1, last = performance.now(), prevY = window.pageYOffset;
    function loop(now) {
      if (!visible) { running = false; return; }
      var dt = Math.min(48, now - last); last = now;
      var y = window.pageYOffset, dy = y - prevY; prevY = y;
      vel = lerp(vel, dy, .12);
      if (Math.abs(dy) > 1) dir = dy > 0 ? -1 : 1;
      var speed = (.045 + Math.min(Math.abs(vel), 60) * .016) * dir;
      marqueeX += speed * dt * 1;
      if (half) { if (marqueeX <= -half) marqueeX += half; if (marqueeX > 0) marqueeX -= half; }
      track.style.transform = 'translate3d(' + marqueeX.toFixed(2) + 'px,0,0)';
      requestAnimationFrame(loop);
    }
    var io = new IntersectionObserver(function (es) {
      visible = es[0].isIntersecting;
      if (visible && !running) { running = true; last = performance.now(); prevY = window.pageYOffset; requestAnimationFrame(loop); }
    }, { rootMargin: '120px' });
    io.observe(track.parentNode);
  });

  /* ------------------------------------------------------------------
     4 · THE HERO WATCH  (live Bahrain time, parallax, crown time-warp)
     ------------------------------------------------------------------ */
  function el(name, attrs, parent) {
    var e = doc.createElementNS(NS, name);
    for (var k in attrs) e.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(e);
    return e;
  }
  function polar(cx, cy, r, deg) { var a = (deg - 90) * Math.PI / 180; return [cx + r * Math.cos(a), cy + r * Math.sin(a)]; }

  function buildWatch(host) {
    var CX = 200, CY = 264;
    var svg = el('svg', { viewBox: '0 0 400 528', 'class': 'lx-watch-svg', role: 'img', 'aria-label': 'Souqify-bh luxury watch showing the current time in Bahrain' }, host);
    var defs = el('defs', {}, svg);
    function grad(id, type, attrs, stops) {
      var g = el(type, Object.assign({ id: id }, attrs), defs);
      stops.forEach(function (s) { el('stop', { offset: s[0], 'stop-color': s[1], 'stop-opacity': s[2] == null ? 1 : s[2] }, g); });
      return g;
    }
    grad('gGold', 'linearGradient', { x1: '0', y1: '0', x2: '1', y2: '1' }, [['0', '#FBF0CB'], ['.22', '#D9BD7A'], ['.5', '#8F7234'], ['.74', '#E4CB8C'], ['1', '#9B7D3A']]);
    grad('gGold2', 'linearGradient', { x1: '1', y1: '0', x2: '0', y2: '1' }, [['0', '#F6E8BB'], ['.4', '#B3924A'], ['.7', '#7A6029'], ['1', '#E1C783']]);
    grad('gDial', 'radialGradient', { cx: '.5', cy: '.42', r: '.62' }, [['0', '#38431a'], ['.55', '#1e250e'], ['1', '#0b0e06']]);
    grad('gBezel', 'linearGradient', { x1: '0', y1: '0', x2: '1', y2: '1' }, [['0', '#242b12'], ['1', '#0b0e06']]);
    grad('gStrap', 'linearGradient', { x1: '0', y1: '0', x2: '1', y2: '0' }, [['0', '#0c0e07'], ['.3', '#242a13'], ['.55', '#161b0b'], ['1', '#080a04']]);
    grad('gGlass', 'linearGradient', { x1: '0', y1: '0', x2: '1', y2: '1' }, [['0', '#fff', .34], ['.38', '#fff', .05], ['.62', '#fff', 0], ['1', '#fff', .1]]);
    grad('gHand', 'linearGradient', { x1: '0', y1: '0', x2: '1', y2: '0' }, [['0', '#F6E8BB'], ['.5', '#C9A961'], ['1', '#8F7234']]);
    var f = el('filter', { id: 'fShadow', x: '-30%', y: '-30%', width: '160%', height: '160%' }, defs);
    el('feDropShadow', { dx: '1.5', dy: '3', stdDeviation: '2.2', 'flood-color': '#000', 'flood-opacity': '.55' }, f);
    var cp = el('clipPath', { id: 'cDial' }, defs); el('circle', { cx: CX, cy: CY, r: 118 }, cp);

    /* strap (top + bottom) */
    var gStrap = el('g', { id: 'lxStrap' }, svg);
    el('path', { d: 'M142 -16 L258 -16 L276 150 L124 150 Z', fill: 'url(#gStrap)', stroke: 'rgba(201,169,97,.22)', 'stroke-width': '1' }, gStrap);
    el('path', { d: 'M154 -16 L169 144 M246 -16 L231 144', fill: 'none', stroke: 'rgba(201,169,97,.45)', 'stroke-width': '1', 'stroke-dasharray': '5 4' }, gStrap);
    el('path', { d: 'M124 378 L276 378 L258 544 L142 544 Z', fill: 'url(#gStrap)', stroke: 'rgba(201,169,97,.22)', 'stroke-width': '1' }, gStrap);
    el('path', { d: 'M169 384 L154 544 M231 384 L246 544', fill: 'none', stroke: 'rgba(201,169,97,.45)', 'stroke-width': '1', 'stroke-dasharray': '5 4' }, gStrap);
    for (var i = 0; i < 6; i++) el('circle', { cx: 200, cy: 418 + i * 22, r: 4.2, fill: '#05060a', stroke: 'rgba(201,169,97,.5)', 'stroke-width': '1.2' }, gStrap);

    /* lugs */
    var gLug = el('g', { filter: 'url(#fShadow)' }, svg);
    [[-1, -1], [1, -1], [-1, 1], [1, 1]].forEach(function (s) {
      var x = CX + s[0] * 78, y = CY + s[1] * 126;
      var d = 'M' + (x - s[0] * 16) + ' ' + (y - s[1] * 22) + ' L' + (x + s[0] * 14) + ' ' + (y - s[1] * 10) + ' L' + (x + s[0] * 10) + ' ' + (y + s[1] * 26) + ' L' + (x - s[0] * 22) + ' ' + (y + s[1] * 18) + ' Z';
      el('path', { d: d, fill: 'url(#gGold2)', stroke: '#6e5622', 'stroke-width': '.8' }, gLug);
    });

    /* crown + pushers */
    var gCrown = el('g', { id: 'lxCrown', style: 'cursor:pointer' }, svg);
    el('rect', { x: 340, y: 238, width: 30, height: 52, rx: 6, fill: 'url(#gGold2)', stroke: '#6e5622', 'stroke-width': '.8', filter: 'url(#fShadow)' }, gCrown);
    for (var c = 0; c < 8; c++) el('line', { x1: 345 + c * 3.2, y1: 241, x2: 345 + c * 3.2, y2: 287, stroke: 'rgba(60,45,15,.55)', 'stroke-width': '1.1' }, gCrown);
    el('rect', { x: 336, y: 196, width: 22, height: 20, rx: 4, fill: 'url(#gGold2)', stroke: '#6e5622', 'stroke-width': '.8', transform: 'rotate(-14 347 206)', filter: 'url(#fShadow)' }, svg);
    el('rect', { x: 336, y: 314, width: 22, height: 20, rx: 4, fill: 'url(#gGold2)', stroke: '#6e5622', 'stroke-width': '.8', transform: 'rotate(14 347 324)', filter: 'url(#fShadow)' }, svg);
    LX.crown = gCrown;

    /* case */
    var gCase = el('g', { id: 'lxCase', filter: 'url(#fShadow)' }, svg);
    el('circle', { cx: CX, cy: CY, r: 158, fill: 'url(#gGold)' }, gCase);
    el('circle', { cx: CX, cy: CY, r: 158, fill: 'none', stroke: 'rgba(255,255,255,.35)', 'stroke-width': '1' }, gCase);
    el('circle', { cx: CX, cy: CY, r: 150, fill: 'none', stroke: 'rgba(60,45,15,.55)', 'stroke-width': '1.4' }, gCase);

    /* bezel (rotates on scroll / hover) */
    var gBezel = el('g', { id: 'lxBezel' }, svg);
    el('circle', { cx: CX, cy: CY, r: 146, fill: 'url(#gBezel)' }, gBezel);
    el('circle', { cx: CX, cy: CY, r: 146, fill: 'none', stroke: 'rgba(201,169,97,.5)', 'stroke-width': '.8' }, gBezel);
    el('circle', { cx: CX, cy: CY, r: 123, fill: 'none', stroke: 'rgba(201,169,97,.5)', 'stroke-width': '.8' }, gBezel);
    for (var k = 0; k < 60; k++) {
      var a = polar(CX, CY, 142, k * 6), b = polar(CX, CY, k % 5 === 0 ? 132 : 137, k * 6);
      el('line', { x1: a[0], y1: a[1], x2: b[0], y2: b[1], stroke: k % 5 === 0 ? '#E8D49A' : 'rgba(232,212,154,.55)', 'stroke-width': k % 5 === 0 ? 1.6 : .8 }, gBezel);
    }
    for (var n = 1; n <= 12; n++) {
      var p = polar(CX, CY, 128.5, n * 30);
      var t = el('text', { x: p[0], y: p[1] + 2.6, 'text-anchor': 'middle', fill: '#E8D49A', 'font-size': 7.4, 'font-family': 'Cormorant Garamond, Georgia, serif', 'font-weight': 600, transform: 'rotate(' + (n * 30) + ' ' + p[0] + ' ' + (p[1]) + ')' }, gBezel);
      t.textContent = (n * 5) % 60 === 0 ? '60' : String(n * 5);
    }
    el('path', { d: 'M200 108 l-5 -9 h10 z', fill: '#E8D49A' }, gBezel);
    LX.bezel = gBezel;

    /* dial (parallax layer) */
    var gDial = el('g', { id: 'lxDial' }, svg);
    el('circle', { cx: CX, cy: CY, r: 120, fill: 'url(#gDial)' }, gDial);
    var sun = el('g', { 'clip-path': 'url(#cDial)' }, gDial);
    for (var r = 0; r < 120; r++) {
      var q = polar(CX, CY, 118, r * 3);
      el('line', { x1: CX, y1: CY, x2: q[0], y2: q[1], stroke: r % 2 ? 'rgba(255,240,200,.05)' : 'rgba(255,240,200,.015)', 'stroke-width': '1.1' }, sun);
    }
    [96, 72, 48].forEach(function (rr) { el('circle', { cx: CX, cy: CY, r: rr, fill: 'none', stroke: 'rgba(201,169,97,.1)', 'stroke-width': '.6' }, gDial); });
    for (var mm = 0; mm < 60; mm++) {
      var o = polar(CX, CY, 117, mm * 6), i2 = polar(CX, CY, mm % 5 === 0 ? 110 : 113.5, mm * 6);
      el('line', { x1: o[0], y1: o[1], x2: i2[0], y2: i2[1], stroke: 'rgba(240,223,174,.75)', 'stroke-width': mm % 5 === 0 ? 1.2 : .6 }, gDial);
    }
    for (var hI = 0; hI < 12; hI++) {
      var big = hI % 3 === 0, len = big ? 24 : 17, w = big ? 5.6 : 3.6;
      el('rect', { x: CX - w / 2, y: CY - 107, width: w, height: len, rx: 1, fill: 'url(#gGold)', stroke: 'rgba(60,45,15,.6)', 'stroke-width': '.4', transform: 'rotate(' + (hI * 30) + ' ' + CX + ' ' + CY + ')' }, gDial);
      el('rect', { x: CX - w / 2 + 1.2, y: CY - 105.6, width: w - 2.4, height: len - 2.8, rx: .6, fill: '#E9F3C4', opacity: .88, transform: 'rotate(' + (hI * 30) + ' ' + CX + ' ' + CY + ')' }, gDial);
    }
    var brand = el('text', { x: CX, y: CY - 52, 'text-anchor': 'middle', fill: '#F0DFAE', 'font-size': 15, 'font-family': 'Cormorant Garamond, Georgia, serif', 'font-weight': 600, 'letter-spacing': '4' }, gDial); brand.textContent = 'SOUQIFY';
    var sub = el('text', { x: CX, y: CY - 40, 'text-anchor': 'middle', fill: 'rgba(240,223,174,.6)', 'font-size': 5.2, 'font-family': 'Jost, sans-serif', 'letter-spacing': '2.6' }, gDial); sub.textContent = 'AUTOMATIC · BAHRAIN';
    /* subdials */
    function sub2(cx, cy, label) {
      el('circle', { cx: cx, cy: cy, r: 24, fill: 'rgba(0,0,0,.28)', stroke: 'rgba(201,169,97,.5)', 'stroke-width': '.8' }, gDial);
      for (var u = 0; u < 12; u++) { var s1 = polar(cx, cy, 22, u * 30), s2 = polar(cx, cy, u % 3 === 0 ? 17.5 : 19.5, u * 30); el('line', { x1: s1[0], y1: s1[1], x2: s2[0], y2: s2[1], stroke: 'rgba(240,223,174,.7)', 'stroke-width': u % 3 === 0 ? 1 : .6 }, gDial); }
      var lb = el('text', { x: cx, y: cy + 12.6, 'text-anchor': 'middle', fill: 'rgba(240,223,174,.5)', 'font-size': 3.6, 'font-family': 'Jost, sans-serif', 'letter-spacing': '1.2' }, gDial); lb.textContent = label;
    }
    sub2(CX - 54, CY + 6, 'SECONDS'); sub2(CX + 54, CY + 6, 'MINUTES');
    /* date window at 6 */
    el('rect', { x: CX - 15, y: CY + 66, width: 30, height: 19, rx: 1.5, fill: '#0a0c05', stroke: 'rgba(201,169,97,.7)', 'stroke-width': '1' }, gDial);
    var dateT = el('text', { x: CX, y: CY + 80, 'text-anchor': 'middle', fill: '#F6EFDD', 'font-size': 12, 'font-family': 'Jost, sans-serif', 'font-weight': 400 }, gDial); dateT.textContent = '1';
    var dayT = el('text', { x: CX, y: CY + 62, 'text-anchor': 'middle', fill: 'rgba(240,223,174,.7)', 'font-size': 4.4, 'font-family': 'Jost, sans-serif', 'letter-spacing': '2' }, gDial); dayT.textContent = 'MON';

    /* subdial hands */
    var gSub = el('g', {}, svg);
    var subS = el('line', { x1: CX - 54, y1: CY + 6 + 4, x2: CX - 54, y2: CY + 6 - 18, stroke: '#E4C16A', 'stroke-width': 1.3, 'stroke-linecap': 'round' }, gSub);
    var subM = el('line', { x1: CX + 54, y1: CY + 6 + 4, x2: CX + 54, y2: CY + 6 - 18, stroke: '#E4C16A', 'stroke-width': 1.3, 'stroke-linecap': 'round' }, gSub);
    el('circle', { cx: CX - 54, cy: CY + 6, r: 2, fill: '#E4C16A' }, gSub); el('circle', { cx: CX + 54, cy: CY + 6, r: 2, fill: '#E4C16A' }, gSub);

    /* main hands */
    var gHands = el('g', { id: 'lxHands', filter: 'url(#fShadow)' }, svg);
    var hH = el('g', {}, gHands), hM = el('g', {}, gHands), hS = el('g', {}, gHands);
    el('path', { d: 'M' + (CX - 6) + ' ' + (CY + 14) + ' L' + (CX - 3.2) + ' ' + (CY - 70) + ' L' + CX + ' ' + (CY - 80) + ' L' + (CX + 3.2) + ' ' + (CY - 70) + ' L' + (CX + 6) + ' ' + (CY + 14) + ' Z', fill: 'url(#gHand)', stroke: '#5b4719', 'stroke-width': '.6' }, hH);
    el('path', { d: 'M' + CX + ' ' + (CY - 18) + ' L' + CX + ' ' + (CY - 70), stroke: '#E9F3C4', 'stroke-width': 2.2, 'stroke-linecap': 'round', opacity: .9 }, hH);
    el('path', { d: 'M' + (CX - 4.4) + ' ' + (CY + 16) + ' L' + (CX - 2.2) + ' ' + (CY - 96) + ' L' + CX + ' ' + (CY - 108) + ' L' + (CX + 2.2) + ' ' + (CY - 96) + ' L' + (CX + 4.4) + ' ' + (CY + 16) + ' Z', fill: 'url(#gHand)', stroke: '#5b4719', 'stroke-width': '.6' }, hM);
    el('path', { d: 'M' + CX + ' ' + (CY - 18) + ' L' + CX + ' ' + (CY - 94), stroke: '#E9F3C4', 'stroke-width': 1.5, 'stroke-linecap': 'round', opacity: .9 }, hM);
    el('line', { x1: CX, y1: CY + 30, x2: CX, y2: CY - 112, stroke: '#E4C16A', 'stroke-width': 1.2, 'stroke-linecap': 'round' }, hS);
    el('circle', { cx: CX, cy: CY + 26, r: 3.4, fill: '#E4C16A' }, hS);
    el('circle', { cx: CX, cy: CY - 84, r: 2.6, fill: '#E4C16A' }, hS);
    el('circle', { cx: CX, cy: CY, r: 6.6, fill: 'url(#gGold)', stroke: '#5b4719', 'stroke-width': '.7' }, gHands);
    el('circle', { cx: CX, cy: CY, r: 2.1, fill: '#15130E' }, gHands);

    /* glass */
    el('circle', { cx: CX, cy: CY, r: 120, fill: 'url(#gGlass)', 'pointer-events': 'none' }, svg);
    el('path', { d: 'M96 190 Q120 130 200 118 Q150 150 128 214 Z', fill: 'rgba(255,255,255,.07)', 'pointer-events': 'none' }, svg);

    return { svg: svg, hH: hH, hM: hM, hS: hS, subS: subS, subM: subM, dateT: dateT, dayT: dayT, gStrap: gStrap, gDial: gDial, gBezel: gBezel, gHands: gHands, gSub: gSub, gCase: gCase, gLug: gLug, CX: CX, CY: CY };
  }

  var DAYS = ['SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT'];
  var initWatch = safe(function () {
    var host = $('#lxWatch'); if (!host) return;
    var W = buildWatch(host);
    var stage = $('.lx-watch-stage'), rx = 0, ry = 0, tx = 0, ty = 0, mx = 0, my = 0;
    var spin = 0, spinV = 0, hover = false, visible = true, last = 0;
    if (FINE) {
      var area = $('.lx-hero') || host;
      area.addEventListener('pointermove', function (e) {
        var r = host.getBoundingClientRect();
        tx = clamp((e.clientX - (r.left + r.width / 2)) / (r.width * .8), -1, 1);
        ty = clamp((e.clientY - (r.top + r.height / 2)) / (r.height * .8), -1, 1);
      });
      area.addEventListener('pointerleave', function () { tx = 0; ty = 0; });
      host.addEventListener('pointerenter', function () { hover = true; spinV += 3.2; });
      host.addEventListener('pointerleave', function () { hover = false; });
    }
    /* clicking the crown winds time forward in a fast, eased time-lapse */
    function wind() {
      if (RM) return;
      var from = performance.now(), behind = 5 * 3600e3 + 37 * 60e3;
      (function step(now) {
        var t = clamp((now - from) / 2600, 0, 1);
        LX.warp = -behind * (1 - easeOut(t));   // start far behind, hands race forward to the real time
        if (t < 1) requestAnimationFrame(step); else LX.warp = 0;
      })(from);
      spinV += 9;
      var c = LX.crown; if (c) { c.style.transition = 'transform .25s'; c.style.transform = 'translateX(7px)'; setTimeout(function () { c.style.transform = ''; }, 260); }
    }
    if (LX.crown) { LX.crown.addEventListener('click', wind); LX.crown.addEventListener('keydown', function (e) { if (e.key === 'Enter') wind(); }); }
    var lastSecDial = -1;
    function tick() { if (!visible) return; render(); requestAnimationFrame(tick); }
    function render() {
      var t = bahrain();
      var sec = t.s + t.ms / 1000, min = t.m + sec / 60, hr = (t.h % 12) + min / 60;
      W.hS.setAttribute('transform', 'rotate(' + (sec * 6).toFixed(2) + ' ' + W.CX + ' ' + W.CY + ')');
      W.hM.setAttribute('transform', 'rotate(' + (min * 6).toFixed(2) + ' ' + W.CX + ' ' + W.CY + ')');
      W.hH.setAttribute('transform', 'rotate(' + (hr * 30).toFixed(2) + ' ' + W.CX + ' ' + W.CY + ')');
      var ss = Math.floor(sec);
      if (ss !== lastSecDial) {
        lastSecDial = ss;
        W.subS.setAttribute('transform', 'rotate(' + (ss * 6) + ' ' + (W.CX - 54) + ' ' + (W.CY + 6) + ')');
        W.subM.setAttribute('transform', 'rotate(' + ((min % 30) * 12) + ' ' + (W.CX + 54) + ' ' + (W.CY + 6) + ')');
        W.dateT.textContent = String(t.date); W.dayT.textContent = DAYS[t.dow];
      }
      /* bezel: scroll-linked + inertial spin on hover / crown */
      spinV *= .955; spin += spinV;
      W.gBezel.setAttribute('transform', 'rotate(' + (bezelBase + spin).toFixed(2) + ' ' + W.CX + ' ' + W.CY + ')');
      /* mouse parallax: each layer drifts a different amount = depth */
      mx = lerp(mx, tx, .07); my = lerp(my, ty, .07);
      if (stage) { stage.style.setProperty('--lx-ry', (mx * 11).toFixed(2) + 'deg'); stage.style.setProperty('--lx-rx', (-my * 9).toFixed(2) + 'deg'); }
      W.gHands.setAttribute('transform', 'translate(' + (mx * 7).toFixed(2) + ' ' + (my * 6).toFixed(2) + ')');
      W.gSub.setAttribute('transform', 'translate(' + (mx * 5).toFixed(2) + ' ' + (my * 4.5).toFixed(2) + ')');
      W.gDial.setAttribute('transform', 'translate(' + (mx * 2.4).toFixed(2) + ' ' + (my * 2).toFixed(2) + ')');
      W.gStrap.setAttribute('transform', 'translate(' + (mx * -3).toFixed(2) + ' ' + (my * -2).toFixed(2) + ')');
    }
    /* glass glint sits on top of the dial and floats with the watch */
    var gl = doc.createElement('div'); gl.className = 'lx-glint'; host.appendChild(gl);
    if (RM) { render(); setInterval(render, 1000); }
    else {
      var io = new IntersectionObserver(function (es) { var v = es[0].isIntersecting; if (v && !visible) { visible = true; requestAnimationFrame(tick); } visible = v; }, { threshold: 0 });
      io.observe(host);
      requestAnimationFrame(tick);
    }
  });

  /* gold dust floating through the hero */
  var initDust = safe(function () {
    var cv = $('#lxDust'); if (!cv || RM) return;
    var ctx = cv.getContext('2d'), dpr = Math.min(2, window.devicePixelRatio || 1), W = 0, H = 0, parts = [], visible = true;
    var sprite = doc.createElement('canvas'); sprite.width = sprite.height = 32;
    var sc = sprite.getContext('2d'), g = sc.createRadialGradient(16, 16, 0, 16, 16, 16);
    g.addColorStop(0, 'rgba(255,240,196,1)'); g.addColorStop(.25, 'rgba(240,223,174,.55)'); g.addColorStop(1, 'rgba(201,169,97,0)');
    sc.fillStyle = g; sc.fillRect(0, 0, 32, 32);
    function size() { var r = cv.getBoundingClientRect(); W = r.width; H = r.height; cv.width = W * dpr; cv.height = H * dpr; ctx.setTransform(dpr, 0, 0, dpr, 0, 0); }
    function spawn(initial) { return { x: Math.random() * W, y: initial ? Math.random() * H : H + 10, r: 2 + Math.random() * 7, vy: .12 + Math.random() * .35, vx: (Math.random() - .5) * .18, a: .2 + Math.random() * .6, ph: Math.random() * 6.28, sp: .004 + Math.random() * .01 }; }
    size(); var count = W < 700 ? 22 : 44; for (var i = 0; i < count; i++) parts.push(spawn(true));
    window.addEventListener('resize', size);
    new IntersectionObserver(function (es) { visible = es[0].isIntersecting; if (visible) requestAnimationFrame(draw); }).observe(cv);
    function draw() {
      if (!visible) return;
      ctx.clearRect(0, 0, W, H);
      for (var i = 0; i < parts.length; i++) {
        var p = parts[i]; p.y -= p.vy; p.x += p.vx + Math.sin(p.ph) * .12; p.ph += p.sp * 6;
        if (p.y < -12) parts[i] = spawn(false);
        var tw = .5 + .5 * Math.sin(p.ph * 1.7);
        ctx.globalAlpha = p.a * (.35 + .65 * tw) * Math.min(1, (H - p.y) / 120);
        ctx.drawImage(sprite, p.x - p.r, p.y - p.r, p.r * 2, p.r * 2);
      }
      ctx.globalAlpha = 1; requestAnimationFrame(draw);
    }
    requestAnimationFrame(draw);
  });

  /* hero buttons (kept as thin wrappers over existing navigation) */
  window.lxShopWatches = function () {
    try {
      var has = (typeof PRODUCTS !== 'undefined') && PRODUCTS.some(function (p) { return p.category === 'Watches'; });
      if (has && typeof goToCategory === 'function') return goToCategory('Watches');
    } catch (e) { }
    if (typeof openAllProductsPage === 'function') openAllProductsPage();
  };

  /* ------------------------------------------------------------------
     5 · CARDS: pointer tilt + light, entrance choreography
     ------------------------------------------------------------------ */
  var initTilt = safe(function () {
    if (!FINE || RM) return;
    var cur = null, pending = null, rafId = 0;
    function apply() {
      rafId = 0; if (!pending) return;
      var c = pending.card, r = c.getBoundingClientRect();
      var px = clamp((pending.x - r.left) / r.width, 0, 1), py = clamp((pending.y - r.top) / r.height, 0, 1);
      c.style.setProperty('--lx-cry', ((px - .5) * 9).toFixed(2) + 'deg');
      c.style.setProperty('--lx-crx', ((.5 - py) * 9).toFixed(2) + 'deg');
      c.style.setProperty('--lx-mx', (px * 100).toFixed(1) + '%');
      c.style.setProperty('--lx-my', (py * 100).toFixed(1) + '%');
    }
    doc.addEventListener('pointermove', function (e) {
      if (e.pointerType !== 'mouse') return;
      var c = e.target.closest && e.target.closest('.card:not(.out-of-stock)');
      if (c && c.closest('.rail-scroll.lx-drag')) c = null;
      if (c !== cur) { if (cur) reset(cur); cur = c; if (cur) cur.classList.add('lx-tilting'); }
      if (c) { pending = { card: c, x: e.clientX, y: e.clientY }; if (!rafId) rafId = requestAnimationFrame(apply); }
    }, { passive: true });
    function reset(c) { c.classList.remove('lx-tilting'); c.style.removeProperty('--lx-cry'); c.style.removeProperty('--lx-crx'); }
    doc.addEventListener('pointerleave', function (e) { if (cur && e.target === cur) { reset(cur); cur = null; } }, true);
  });

  /* entrance: cards inserted later (grids, search, rails of the all-products page) rise in */
  var initEntrances = safe(function () {
    var SEL = '.card, .sfy-card';
    var batch = [], batchT = 0;
    var io = new IntersectionObserver(function (es) {
      var vis = es.filter(function (e) { return e.isIntersecting; });
      vis.forEach(function (e, i) { run(e.target, i); io.unobserve(e.target); });
    }, { rootMargin: '0px 0px -6% 0px', threshold: .08 });
    function shown(n) {
      if (!n.isConnected || n.getClientRects().length === 0) return false;
      var v = getComputedStyle(n).visibility; return v !== 'hidden';
    }
    function run(n, i) {
      n.style.setProperty('--lx-d', Math.min(i, 10) * 70 + 'ms');
      n.classList.remove('lx-pre'); n.classList.add('lx-in');
      var done = function () { n.classList.remove('lx-in'); n.style.removeProperty('--lx-d'); n.removeEventListener('animationend', done); };
      n.addEventListener('animationend', done);
      setTimeout(done, 2200);
    }
    function prep(n) {
      if (n.__lx || RM) return; n.__lx = 1;
      if (n.closest('.reveal-stagger')) return;           // those already have a stagger
      if (!shown(n)) return;                              // hidden overlay: replayed when it opens
      n.classList.add('lx-pre'); io.observe(n);
      setTimeout(function () { if (n.classList.contains('lx-pre')) { n.classList.remove('lx-pre'); } }, 4500);
    }
    var mo = new MutationObserver(function (muts) {
      muts.forEach(function (m) {
        m.addedNodes.forEach(function (n) {
          if (n.nodeType !== 1) return;
          if (n.matches && n.matches(SEL)) prep(n);
          else if (n.querySelectorAll) $$(SEL, n).forEach(prep);
        });
      });
    });
    mo.observe(doc.body, { childList: true, subtree: true });
    $$(SEL).forEach(prep);

    /* overlays (all-products, product page, pre-order): replay the cascade when they open */
    var OV = '.ap-overlay, .pdp-overlay';
    $$(OV).forEach(function (ov) {
      var was = ov.classList.contains('show');
      new MutationObserver(function () {
        var now = ov.classList.contains('show');
        if (now && !was) {
          setTimeout(function () {
            var cards = $$('.card, .sfy-card', ov).filter(function (c) { var r = c.getBoundingClientRect(); return r.top < innerHeight && r.bottom > 0; });
            cards.slice(0, 14).forEach(function (c, i) { c.classList.remove('lx-in'); void c.offsetWidth; run(c, i); });
          }, 120);
        }
        was = now;
      }).observe(ov, { attributes: true, attributeFilter: ['class'] });
    });
  });

  /* drag-to-scroll rails with inertia */
  var initRails = safe(function () {
    if (!FINE) return;
    var rail = null, sx = 0, sl = 0, moved = false, lastX = 0, v = 0, id = 0;
    doc.addEventListener('pointerdown', function (e) {
      if (e.pointerType !== 'mouse' || e.button !== 0) return;
      var r = e.target.closest && e.target.closest('.rail-scroll'); if (!r) return;
      rail = r; sx = lastX = e.clientX; sl = r.scrollLeft; moved = false; v = 0; cancelAnimationFrame(id);
    });
    doc.addEventListener('pointermove', function (e) {
      if (!rail) return;
      var dx = e.clientX - sx;
      if (!moved && Math.abs(dx) > 6) { moved = true; rail.classList.add('lx-drag'); }
      if (moved) { rail.scrollLeft = sl - dx; v = e.clientX - lastX; lastX = e.clientX; }
    });
    function end() {
      if (!rail) return; var r = rail; rail = null;
      if (!moved) return;
      (function glide() { if (Math.abs(v) < .4) { r.classList.remove('lx-drag'); return; } r.scrollLeft -= v; v *= .94; id = requestAnimationFrame(glide); })();
    }
    doc.addEventListener('pointerup', end); doc.addEventListener('pointercancel', end);
    doc.addEventListener('click', function (e) { if (moved) { e.stopPropagation(); e.preventDefault(); moved = false; } }, true);
  });

  /* magnetic buttons: they lean toward the cursor */
  var initMagnet = safe(function () {
    if (!FINE || RM) return;
    var SEL = '.lx-btn, .cart-btn, .explore-all-btn, .pdp-actions .btn-primary, .checkout-btn, .newsletter-form button';
    var cur = null;
    doc.addEventListener('pointermove', function (e) {
      if (e.pointerType !== 'mouse') return;
      var b = e.target.closest && e.target.closest(SEL);
      if (b !== cur) { if (cur) cur.style.translate = ''; cur = b; }
      if (b) {
        var r = b.getBoundingClientRect();
        var dx = (e.clientX - (r.left + r.width / 2)) / r.width, dy = (e.clientY - (r.top + r.height / 2)) / r.height;
        b.style.translate = (dx * 10).toFixed(1) + 'px ' + (dy * 8).toFixed(1) + 'px';
      }
    }, { passive: true });
    doc.addEventListener('pointerleave', function (e) { if (cur && e.target === cur) { cur.style.translate = ''; cur = null; } }, true);
  });

  /* custom cursor ring (never hides the real cursor) */
  function viewLabel() { try { var v = T('lxView'); return v === 'lxView' ? 'View' : v; } catch (e) { return 'View'; } }
  var initCursor = safe(function () {
    if (!FINE || RM) return;
    var ring = doc.createElement('div'); ring.id = 'lxCursor'; ring.innerHTML = '<span></span>';
    var dot = doc.createElement('div'); dot.id = 'lxDot';
    doc.body.appendChild(ring); doc.body.appendChild(dot);
    var x = 0, y = 0, rx = 0, ry = 0, on = false, label = ring.firstChild;
    doc.addEventListener('pointermove', function (e) {
      if (e.pointerType !== 'mouse') return;
      x = e.clientX; y = e.clientY;
      if (!on) { on = true; rx = x; ry = y; ring.classList.add('on'); dot.classList.add('on'); requestAnimationFrame(loop); }
      var t = e.target, card = t.closest && t.closest('.card:not(.out-of-stock), .sfy-card, .cat-card');
      var link = t.closest && t.closest('a, button, .chip, .top-cat-item, .pdp-thumb, .hs-dots span, input, label, .lx-pillar');
      ring.classList.toggle('view', !!card && !link);
      ring.classList.toggle('link', !!link);
      label.textContent = (card && !link) ? viewLabel() : '';
    }, { passive: true });
    doc.addEventListener('mouseleave', function () { ring.classList.remove('on'); dot.classList.remove('on'); on = false; });
    function loop() {
      if (!on) return;
      rx = lerp(rx, x, .18); ry = lerp(ry, y, .18);
      ring.style.transform = 'translate3d(' + rx.toFixed(1) + 'px,' + ry.toFixed(1) + 'px,0)';
      dot.style.transform = 'translate3d(' + x + 'px,' + y + 'px,0)';
      requestAnimationFrame(loop);
    }
  });

  /* ------------------------------------------------------------------
     6 · ADD TO CART  — a gold "watch token" arcs into the cart
     ------------------------------------------------------------------ */
  function visible(e) { if (!e) return false; var r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0 && r.bottom > 0 && r.top < innerHeight; }
  function cartTarget() {
    var pdp = $('.pdp-overlay.show'), ap = $('.ap-overlay.show');
    var fab = $('#floatingCartBtn .fcb-icon');
    var list;
    if (pdp) list = [fab];
    else if (ap) list = [$('.ap-cart-btn', ap), fab];
    else list = [$('.cart-btn'), $('.nav-right-mobile .icon-btn[onclick*="openCart"]'), fab];
    for (var i = 0; i < list.length; i++) if (visible(list[i])) return list[i];
    return null;
  }
  function burst(x, y, n, dist) {
    for (var i = 0; i < n; i++) {
      var s = doc.createElement('i'); s.className = 'lx-spark'; doc.body.appendChild(s);
      var a = Math.random() * 6.283, d = dist * (.5 + Math.random() * .7), sz = .6 + Math.random() * .9;
      s.animate([
        { transform: 'translate(' + x + 'px,' + y + 'px) scale(' + sz + ')', opacity: 1 },
        { transform: 'translate(' + (x + Math.cos(a) * d) + 'px,' + (y + Math.sin(a) * d) + 'px) scale(0)', opacity: 0 }
      ], { duration: 520 + Math.random() * 380, easing: 'cubic-bezier(.2,.8,.3,1)' }).onfinish = (function (el) { return function () { el.remove(); }; })(s);
    }
  }
  function ringAt(x, y) {
    var r = doc.createElement('i'); r.className = 'lx-ring'; r.style.width = r.style.height = '40px'; doc.body.appendChild(r);
    r.animate([
      { transform: 'translate(' + (x - 20) + 'px,' + (y - 20) + 'px) scale(.3)', opacity: .95 },
      { transform: 'translate(' + (x - 20) + 'px,' + (y - 20) + 'px) scale(2.6)', opacity: 0 }
    ], { duration: 760, easing: 'cubic-bezier(.16,1,.3,1)' }).onfinish = function () { r.remove(); };
  }

  var origBump = window.bumpCartIcon, origFly = window.flyToCart, origOpen = window.openCart;

  function bumpAll() {
    var targets = [$('.cart-btn'), $('#floatingCartBtn')];
    targets.forEach(function (t) {
      if (!t) return; t.classList.remove('lx-ping'); void t.offsetWidth; t.classList.add('lx-ping');
      setTimeout(function () { t.classList.remove('lx-ping'); }, 950);
    });
    var cb = $('.cart-btn'); if (cb) { cb.classList.remove('lx-wind'); void cb.offsetWidth; cb.classList.add('lx-wind'); setTimeout(function () { cb.classList.remove('lx-wind'); }, 950); }
    ['cartCount', 'cartCountMobile', 'fcbCount', 'apCartCount'].forEach(function (id) {
      var b = doc.getElementById(id); if (!b) return;
      b.classList.remove('bump'); void b.offsetWidth; b.classList.add('bump'); setTimeout(function () { b.classList.remove('bump'); }, 650);
    });
  }

  if (typeof origBump === 'function') {
    window.bumpCartIcon = function () { try { bumpAll(); } catch (e) { try { origBump(); } catch (e2) { } } };
  }

  if (typeof origFly === 'function') {
    window.flyToCart = function (sourceEl, imgUrl) {
      try {
        if (RM) return origFly.apply(this, arguments);
        var target = cartTarget();
        var origin = sourceEl && sourceEl.closest ? (sourceEl.closest('.card, .pdp-gallery-main, .sfy-card') || sourceEl) : null;
        if (!origin) return origFly.apply(this, arguments);
        if (!target || !origin) return origFly.apply(this, arguments);
        var a = origin.isConnected ? origin.getBoundingClientRect() : null;
        if (!a || !a.width || !a.height) a = LX.srcRect;          // card was re-rendered by saveCart(): use the position captured before the add
        var b = target.getBoundingClientRect();
        if (!a || !a.width || !a.height) return origFly.apply(this, arguments);
        var x0 = a.left + a.width / 2, y0 = a.top + a.height / 2, x1 = b.left + b.width / 2, y1 = b.top + b.height / 2;
        var cx = (x0 + x1) / 2 + (x0 < x1 ? -1 : 1) * Math.min(160, Math.abs(x1 - x0) * .35), cy = Math.min(y0, y1) - Math.min(220, 90 + Math.abs(x1 - x0) * .25);
        var tk = doc.createElement('div'); tk.className = 'lx-token';
        var im = doc.createElement('img'); im.src = imgUrl || ''; im.alt = ''; tk.appendChild(im); doc.body.appendChild(tk);
        var DUR = 880, t0 = performance.now(), lastSpark = 0;
        LX.flightUntil = t0 + DUR + 40;
        (function step(now) {
          var p = clamp((now - t0) / DUR, 0, 1), e = ease(p), u = 1 - e;
          var x = u * u * x0 + 2 * u * e * cx + e * e * x1, y = u * u * y0 + 2 * u * e * cy + e * e * y1;
          var sc = lerp(1.08, .34, easeOut(p)), rot = e * 540;
          tk.style.transform = 'translate3d(' + (x - 32) + 'px,' + (y - 32) + 'px,0) rotate(' + rot + 'deg) scale(' + sc + ')';
          tk.style.opacity = p > .92 ? String((1 - p) / .08) : '1';
          if (now - lastSpark > 34 && p < .95) { lastSpark = now; burst(x, y, 2, 34); }
          if (p < 1) requestAnimationFrame(step);
          else { tk.remove(); LX.flightUntil = 0; ringAt(x1, y1); burst(x1, y1, 14, 54); bumpAll(); }
        })(t0);
      } catch (e) { if (window.console) console.warn('[luxe] fly', e); try { return origFly.apply(this, arguments); } catch (e2) { } }
    };
  }

  /* open the drawer only once the token has landed */
  if (typeof origOpen === 'function') {
    var pendingOpen = 0;
    window.openCart = function () {
      var wait = LX.flightUntil - performance.now();
      var self = this, args = arguments;
      if (wait > 50 && !RM) {
        if (pendingOpen) return;
        pendingOpen = setTimeout(function () { pendingOpen = 0; origOpen.apply(self, args); }, wait + 30);
        return;
      }
      return origOpen.apply(this, arguments);
    };
  }

  /* drawer choreography + animated totals */
  var initDrawer = safe(function () {
    var drawer = $('#drawer'); if (!drawer) return;
    var was = drawer.classList.contains('show'), tm = 0;
    new MutationObserver(function () {
      var now = drawer.classList.contains('show');
      if (now && !was) { drawer.classList.add('lx-open'); clearTimeout(tm); tm = setTimeout(function () { drawer.classList.remove('lx-open'); }, 1700); }
      if (!now) drawer.classList.remove('lx-open');
      was = now;
    }).observe(drawer, { attributes: true, attributeFilter: ['class'] });
  });

  /* totals tick up/down like an odometer. Always ends on the exact text the store wrote,
     and yields immediately if anything else writes to the node. */
  function countTo(node) {
    var target = node.textContent;
    var m = /^(\D*?)(-?\d+(?:\.\d+)?)(.*)$/.exec(target);
    var to = m ? parseFloat(m[2]) : NaN, prev = node.__lxv;
    node.__lxv = to;
    var id = node.__lxId = (node.__lxId || 0) + 1;
    if (RM || !m || prev == null || isNaN(prev) || prev === to) return;
    var dec = (m[2].split('.')[1] || '').length, t0 = performance.now(), written = null;
    (function step(now) {
      if (node.__lxId !== id) return;                                   // a newer render took over
      if (written !== null && node.textContent !== written) return;     // someone else wrote: yield
      var p = clamp((now - t0) / 650, 0, 1);
      var txt = p >= 1 ? target : (m[1] + lerp(prev, to, easeOut(p)).toFixed(dec) + m[3]);
      node.textContent = txt; written = txt;
      if (p < 1) requestAnimationFrame(step);
    })(t0);
  }

  var origRender = window.renderCart;
  if (typeof origRender === 'function') {
    window.renderCart = function () {
      var r = origRender.apply(this, arguments);
      try {
        ['cartTotal', 'cartSubtotal'].forEach(function (id) { var n = doc.getElementById(id); if (n) countTo(n); });
        if (LX.fresh) {
          var items = $$('#cartItems .cart-item'), idx = -1;
          try { idx = CART.findIndex(function (i) { return i.id === LX.fresh.id && (i.color || null) === (LX.fresh.color || null); }); } catch (e) { }
          if (idx > -1 && items[idx]) items[idx].classList.add('lx-fresh');
          var tr = $('.drawer-foot .total-row'); if (tr) { tr.classList.remove('lx-pulse'); void tr.offsetWidth; tr.classList.add('lx-pulse'); }
        }
      } catch (e) { }
      return r;
    };
  }
  var origAdd = window.addToCart;
  if (typeof origAdd === 'function') {
    window.addToCart = function (id, qty, evt, color) {
      LX.fresh = { id: id, color: color || null };
      try { var t = evt && evt.target, o = t && t.closest && t.closest('.card, .pdp-gallery-main, .sfy-card'); LX.srcRect = o ? o.getBoundingClientRect() : null; } catch (e) { LX.srcRect = null; }
      var ok = origAdd.apply(this, arguments);
      if (!ok) LX.fresh = null; else setTimeout(function () { LX.fresh = null; }, 3500);
      return ok;
    };
  }

  /* ------------------------------------------------------------------
     7 · PRODUCT PAGE + PAGE SWEEPS
     ------------------------------------------------------------------ */
  var initPdp = safe(function () {
    var img = $('#pdpMainImg'), box = $('#pdpGalleryMain');
    if (img) new MutationObserver(function () { img.classList.remove('lx-swap'); void img.offsetWidth; img.classList.add('lx-swap'); }).observe(img, { attributes: true, attributeFilter: ['src'] });
    if (box && FINE && !RM) {
      box.addEventListener('pointermove', function (e) {
        var r = box.getBoundingClientRect();
        var dx = ((e.clientX - r.left) / r.width - .5) * -3.2, dy = ((e.clientY - r.top) / r.height - .5) * -3.2;
        box.style.setProperty('--lx-zx', dx.toFixed(2) + '%'); box.style.setProperty('--lx-zy', dy.toFixed(2) + '%');
      });
      box.addEventListener('pointerleave', function () { box.style.setProperty('--lx-zx', '0%'); box.style.setProperty('--lx-zy', '0%'); });
    }
  });
  ['openProduct', 'openAllProductsPage', 'openPreorderPage', 'openCheckout'].forEach(function (name) {
    var fn = window[name]; if (typeof fn !== 'function') return;
    window[name] = function () { try { LX.sweep(); } catch (e) { } return fn.apply(this, arguments); };
  });

  /* ------------------------------------------------------------------
     8 · FOOTER CLOCK
     ------------------------------------------------------------------ */
  var initClock = safe(function () {
    var out = $('#lxClockTime'); if (!out) return;
    var seen = true;
    new IntersectionObserver(function (es) { seen = es[0].isIntersecting; }).observe(out);
    function pad(n) { return (n < 10 ? '0' : '') + n; }
    function upd() { if (!seen) return; var t = bahrain(true); out.textContent = pad(t.h) + ':' + pad(t.m) + ':' + pad(t.s); }
    upd(); setInterval(upd, 1000);
  });

  /* ------------------------------------------------------------------
     BOOT
     ------------------------------------------------------------------ */
  var initWa = safe(function () {
    var a = $('#lxWaPillar'), f = $('#waFooterLink'); if (a && f && f.href) a.href = f.href;
  });
  function boot() {
    initWa(); initIntro(); initHeaderIcons(); initScroll(); initMarquee(); initWatch(); initDust();
    initTilt(); initEntrances(); initRails(); initMagnet(); initCursor(); initDrawer(); initPdp(); initClock();
    /* the main script re-renders the header after language changes: keep icons swapped */
    var nav = $('#siteHeader'); if (nav) new MutationObserver(safe(initHeaderIcons)).observe(nav, { childList: true, subtree: true });
  }
  if (doc.readyState === 'loading') doc.addEventListener('DOMContentLoaded', boot); else boot();
})();
