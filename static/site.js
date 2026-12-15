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
