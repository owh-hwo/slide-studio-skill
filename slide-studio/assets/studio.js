/* slide-studio helper: writes "<label> n / N" into every slide's .foot .pg span.
   runtime.js only updates one global counter; per-slide footers also print and export.
   Label comes from <body data-page-label="หน้า"> (empty = just "n / N"). */
(function () {
  var label = document.body.getAttribute('data-page-label');
  if (label === null) label = 'หน้า';
  document.querySelectorAll('.slide').forEach(function (s, i, all) {
    s.querySelectorAll('.foot .pg').forEach(function (e) {
      e.textContent = (label ? label + ' ' : '') + (i + 1) + ' / ' + all.length;
    });
  });
})();

/* Overflow warning in the browser (slides clip silently with overflow:hidden).
   A light version of scripts/check_overflow.py for machines without headless Chrome
   (e.g. claude.ai): after fonts load, a red banner lists the slides whose content is cut off
   or crosses the footer rule, and each such slide gets a red outline. Click the banner to hide.
   Never shown in ?preview=N (renders, PPTX, presenter) or in print.
   Turn off with <body data-overflow-check="off">. */
(function () {
  if (/[?&]preview=\d+/.test(location.search || '')) return;
  if (document.body.getAttribute('data-overflow-check') === 'off') return;
  var deck = document.querySelector('.deck');
  if (!deck) return;

  function check() {
    var bad = [];
    var slides = deck.querySelectorAll(':scope > .slide');
    slides.forEach(function (box, i) {
      box.classList.remove('ss-overflow');
      var r = box.getBoundingClientRect();
      if (!r.width) return;
      var k = r.width / box.offsetWidth;            /* canvas is scaled to the window */
      var plain = !box.classList.contains('cover') && !box.classList.contains('section');
      var ruleY = plain ? r.bottom - 92 * k : null;
      var why = '';
      box.querySelectorAll('*').forEach(function (el) {
        if (why || el.closest('.notes, aside.notes, .foot, footer')) return;
        var cs = getComputedStyle(el);
        if (cs.display === 'none' || cs.visibility === 'hidden') return;
        var e = el.getBoundingClientRect();
        if (!e.width || !e.height) return;
        if ((e.bottom - r.bottom) / k > 1 || (e.right - r.right) / k > 1) why = 'ล้นสไลด์';
        else if (ruleY !== null && (e.bottom - ruleY) / k > 0) why = 'ทับเส้น footer';
        else if (el.tagName !== 'svg' && /hidden|clip/.test(cs.overflowY) && el.scrollHeight > el.clientHeight + 2) why = 'ข้อความถูกตัด';
      });
      if (!why && box.scrollHeight > box.clientHeight + 1) why = 'ล้นสไลด์';
      if (why) { box.classList.add('ss-overflow'); bad.push((i + 1) + ' (' + why + ')'); }
    });
    var bar = document.getElementById('ss-overflow-bar');
    if (!bad.length) { if (bar) bar.remove(); return; }
    if (!bar) {
      bar = document.createElement('div');
      bar.id = 'ss-overflow-bar';
      bar.title = 'คลิกเพื่อซ่อน';
      bar.onclick = function () { bar.remove(); };
      document.body.appendChild(bar);
    }
    bar.textContent = '⚠ เนื้อหาล้น/ถูกตัด สไลด์ ' + bad.join(', ');
    if (window.console) console.warn('[slide-studio] overflow on slides: ' + bad.join(', '));
  }

  var css = document.createElement('style');
  css.textContent =
    '#ss-overflow-bar{position:fixed;left:12px;top:12px;z-index:99999;max-width:60vw;padding:8px 14px;' +
    'background:#c62828;color:#fff;font:600 14px/1.4 system-ui,sans-serif;border-radius:6px;cursor:pointer;' +
    'box-shadow:0 2px 8px rgba(0,0,0,.3)}' +
    '.slide.ss-overflow{outline:6px solid #c62828;outline-offset:-6px}' +
    '@media print{#ss-overflow-bar{display:none}.slide.ss-overflow{outline:none}}';
  document.head.appendChild(css);

  var run = function () { setTimeout(check, 300); };
  window.addEventListener('load', function () {
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(run); else run();
  });
})();
