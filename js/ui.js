// UI enhancement layer: format chips + step indicator. Works on top of the existing select (single source of truth).
(function () {
  var sel, chips, st = [];
  function sync() {
    if (!sel) return;
    chips.innerHTML = '';
    Array.prototype.forEach.call(sel.options, function (o) {
      var b = document.createElement('button');
      b.type = 'button'; b.className = 'chip' + (o.value === sel.value ? ' on' : '');
      b.setAttribute('role', 'radio'); b.setAttribute('aria-checked', o.value === sel.value);
      b.dataset.v = o.value; b.textContent = o.textContent;
      chips.appendChild(b);
    });
    var hasFile = !!document.querySelector('#queue .qitem');
    st[0].className = hasFile ? 'done' : 'on';
    st[1].className = hasFile ? (sel.value ? 'done' : 'on') : '';
    var res = document.querySelector('#results .result');
    st[2].className = res ? 'done' : (hasFile && sel.value ? 'on' : '');
  }
  document.addEventListener('DOMContentLoaded', function () {
    sel = document.getElementById('target'); chips = document.getElementById('chips');
    st = [document.getElementById('st1'), document.getElementById('st2'), document.getElementById('st3')];
    if (!sel || !chips) return;
    chips.addEventListener('click', function (e) {
      var b = e.target.closest('.chip'); if (!b || sel.disabled) return;
      sel.value = b.dataset.v; sel.dispatchEvent(new Event('change', { bubbles: true })); sync();
    });
    sel.addEventListener('change', sync);
    var mo = new MutationObserver(sync);
    mo.observe(sel, { childList: true, attributes: true });
    mo.observe(document.getElementById('queue'), { childList: true, attributes: true });
    mo.observe(document.getElementById('results'), { childList: true });
    sync();
  });
})();
