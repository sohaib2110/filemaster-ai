(function () {
  var T = { ar: { on: 'متصل', off: 'بدون إنترنت (جاهز)', cache: 'جارٍ تجهيز العمل بدون إنترنت…', ready: 'جاهز للعمل بدون إنترنت' },
            en: { on: 'Online', off: 'Offline (ready)', cache: 'Preparing offline mode…', ready: 'Ready to work offline' } };
  function L() { return (document.documentElement.lang || 'ar').slice(0, 2) === 'en' ? T.en : T.ar; }
  var ready = false, badge;
  function paint() {
    if (!badge) badge = document.getElementById('netBadge'); if (!badge) return;
    var on = navigator.onLine; var l = L();
    badge.className = 'net-badge ' + (!ready ? 'wait' : on ? 'on' : 'off');
    badge.textContent = !ready ? (on ? l.cache : l.off) : (on ? l.ready : l.off);
  }
  window.addEventListener('online', paint); window.addEventListener('offline', paint);
  document.addEventListener('DOMContentLoaded', function () {
    paint();
    var lb = document.getElementById('langBtn'); if (lb) lb.addEventListener('click', function () { setTimeout(paint, 50); });
  });
  var dp;
  window.addEventListener('beforeinstallprompt', function (e) {
    e.preventDefault(); dp = e; var b = document.getElementById('installBtn'); if (b) b.hidden = false;
  });
  document.addEventListener('click', function (e) {
    if (e.target && e.target.id === 'installBtn' && dp) { dp.prompt(); dp = null; e.target.hidden = true; }
  });
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.addEventListener('message', function (e) { if (e.data && e.data.type === 'offline-ready') { ready = true; paint(); } });
    navigator.serviceWorker.register('sw.js').then(function () {
      return navigator.serviceWorker.ready;
    }).then(function () { ready = true; paint(); });
  }
})();
