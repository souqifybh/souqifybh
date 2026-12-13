/* Souqify-bh — shared visitors counter (loaded by every page).
   +1 on every page visit / refresh, stored centrally in the Google Apps Script
   backend, so every device and every session sees the same total.
   Fills EVERY <b class="vc"> inside a .foot-visitors box on the page. */
(function(){
  var API = 'https://script.google.com/macros/s/AKfycbw3Qt1WWluoc0nP0mfTHx3AGvMOrsqwsBvTZm-9RL4iJ947YJEVViOgx-YFUJNc9zo1/exec';
  var CACHE = 'souqifyVisitorsLast';

  var css = '.foot-visitors{display:inline-flex;align-items:center;gap:8px;border:1px solid rgba(128,128,128,.45);border-radius:8px;padding:5px 11px;font-size:12px;line-height:1.2;background:rgba(128,128,128,.10);white-space:nowrap;}'
          + '.foot-visitors svg{width:15px;height:15px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;flex:none;}'
          + '.foot-visitors b{font-weight:800;font-variant-numeric:tabular-nums;letter-spacing:.04em;}'
          + '.foot-visitors-wrap{display:flex;justify-content:center;margin:14px 0 0;}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);

  function show(n){
    var t; try{ t = Number(n).toLocaleString('en-US'); }catch(e){ t = String(n); }
    var els = document.querySelectorAll('.foot-visitors .vc');
    for (var i=0;i<els.length;i++) els[i].textContent = t;
  }
  function cached(){ try{ return localStorage.getItem(CACHE); }catch(e){ return null; } }

  function why(msg){
    try{ console.warn('[visitors] ' + msg); }catch(e){}
    var els = document.querySelectorAll('.foot-visitors');
    for (var i=0;i<els.length;i++) els[i].setAttribute('title','Visitors (counter unavailable: ' + msg + ')');
  }

  function hit(tries){
    var url = API + (API.indexOf('?')<0 ? '?' : '&') + 'action=visitHit&t=' + Date.now();
    fetch(url, {cache:'no-store', redirect:'follow'})
      .then(function(r){ return r.text(); })
      .then(function(txt){
        var d; try{ d = JSON.parse(txt); }catch(e){ throw new Error('backend did not return JSON (redeploy the Apps Script?)'); }
        if (d && d.ok && typeof d.count === 'number') {
          show(d.count);
          try{ localStorage.setItem(CACHE, String(d.count)); }catch(e){}
        } else { throw new Error((d && d.error) || 'unexpected reply'); }
      })
      .catch(function(err){
        if (tries > 0) { setTimeout(function(){ hit(tries-1); }, 1500); return; }
        why(err && err.message ? err.message : 'network error');
        // Never invent a number locally: show the last total this device saw (or a dash).
        var c = cached(); if (c) show(c);
      });
  }

  function start(){
    if (window.__souqifyVisitHit) return;      // count only once per page load
    window.__souqifyVisitHit = true;
    var c = cached(); if (c) show(c);          // instant display while the live total loads
    hit(2);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
