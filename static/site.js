// Font size control for the reader, remembered on this device.
(function () {
  var text = document.querySelector('.text');
  if (!text) return;
  var key = 'lhkt-font', size = parseFloat(localStorage.getItem(key)) || 20;
  function apply() { text.style.setProperty('--reader-size', size + 'px'); }
  apply();
  document.querySelectorAll('[data-font]').forEach(function (b) {
    b.addEventListener('click', function () {
      size = Math.min(30, Math.max(16, size + 2 * parseFloat(b.dataset.font)));
      localStorage.setItem(key, size); apply();
    });
  });
  // On small screens, close the contents list after picking a chapter.
  var det = document.querySelector('.toc details');
  if (det && window.matchMedia('(max-width: 900px)').matches) det.removeAttribute('open');
  document.querySelectorAll('.toc a').forEach(function (a) {
    a.addEventListener('click', function () { if (window.matchMedia('(max-width: 900px)').matches) det.removeAttribute('open'); });
  });
})();

// Gentle background music. Browsers only allow sound after a click, tap or key
// press, so it starts on the visitor's first one (unless they turned it off).
(function () {
  var btn = document.querySelector('.music');
  if (!btn) return;
  var audio = new Audio(btn.dataset.src);
  audio.loop = true; audio.volume = 0.45; audio.preload = 'none';
  var KEY = 'lhkt-music', POS = 'lhkt-music-pos';
  var label = btn.querySelector('span');
  function show(on) {
    btn.setAttribute('aria-pressed', on ? 'true' : 'false');
    btn.classList.toggle('on', on);
    label.textContent = on ? btn.dataset.on : btn.dataset.off;
  }
  function play() {
    var pos = parseFloat(sessionStorage.getItem(POS));
    if (pos && !audio.currentTime) { try { audio.currentTime = pos; } catch (e) {} }
    return audio.play().then(function () { show(true); }, function () { show(false); throw 0; });
  }
  function stop() { audio.pause(); show(false); }
  btn.addEventListener('click', function () {
    if (audio.paused) { localStorage.setItem(KEY, 'on'); play().catch(function () {}); }
    else { localStorage.setItem(KEY, 'off'); stop(); }
  });
  window.addEventListener('pagehide', function () { if (!audio.paused) sessionStorage.setItem(POS, audio.currentTime); });
  if (localStorage.getItem(KEY) === 'off') return;
  var events = ['pointerdown', 'keydown', 'touchstart'];
  function first(ev) {
    events.forEach(function (n) { document.removeEventListener(n, first, true); });
    if (btn.contains(ev.target)) return; // the button handles its own click
    play().catch(function () {});
  }
  play().catch(function () { events.forEach(function (n) { document.addEventListener(n, first, true); }); });
})();
