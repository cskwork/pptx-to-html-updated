(function () {
  'use strict';

  var prefersReduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  var supportsIO = 'IntersectionObserver' in window;

  /* ---------- scroll reveal ---------- */
  var revealEls = Array.prototype.slice.call(document.querySelectorAll('.reveal'));

  if (prefersReduced || !supportsIO) {
    revealEls.forEach(function (el) { el.classList.add('is-visible'); });
  } else {
    var revealIO = new IntersectionObserver(function (entries) {
      entries.forEach(function (entry) {
        if (entry.isIntersecting) {
          entry.target.classList.add('is-visible');
          revealIO.unobserve(entry.target);
        }
      });
    }, { threshold: 0.12, rootMargin: '0px 0px -8% 0px' });

    revealEls.forEach(function (el) { revealIO.observe(el); });
  }

  /* ---------- stat count-up ---------- */
  var counters = Array.prototype.slice.call(document.querySelectorAll('[data-count]'));

  function runCount(el) {
    var final = parseInt(el.getAttribute('data-count'), 10) || 0;
    if (prefersReduced || !supportsIO) { el.textContent = String(final); return; }
    el.textContent = '0';
    var duration = 1100;
    var start = null;
    function step(ts) {
      if (start === null) start = ts;
      var p = Math.min((ts - start) / duration, 1);
      var eased = 1 - Math.pow(1 - p, 3);
      el.textContent = String(Math.round(final * eased));
      if (p < 1) { window.requestAnimationFrame(step); }
      else { el.textContent = String(final); }
    }
    window.requestAnimationFrame(step);
  }

  if (prefersReduced || !supportsIO) {
    counters.forEach(runCount);
  } else {
    var countIO = new IntersectionObserver(function (entries) {
      entries.forEach(function (entry) {
        if (entry.isIntersecting) {
          runCount(entry.target);
          countIO.unobserve(entry.target);
        }
      });
    }, { threshold: 0.4 });
    counters.forEach(function (el) { countIO.observe(el); });
  }

  /* ---------- copy buttons ---------- */
  function extractCode(card) {
    var code = card.querySelector('pre code');
    if (!code) return '';
    return code.textContent
      .replace(/^\n+/, '')
      .replace(/\n+$/, '')
      .split('\n')
      .map(function (line) { return line.replace(/\s+$/, ''); })
      .join('\n');
  }

  function copyToClipboard(text) {
    if (navigator.clipboard && window.isSecureContext) {
      return navigator.clipboard.writeText(text);
    }
    return new Promise(function (resolve, reject) {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      try {
        var ok = document.execCommand('copy');
        document.body.removeChild(ta);
        if (ok) { resolve(); } else { reject(new Error('copy failed')); }
      } catch (err) {
        document.body.removeChild(ta);
        reject(err);
      }
    });
  }

  Array.prototype.slice.call(document.querySelectorAll('[data-copy]')).forEach(function (btn) {
    var label = btn.querySelector('.copy-label');
    var timer = null;

    btn.addEventListener('click', function () {
      var card = btn.closest('.code-card');
      if (!card) return;
      copyToClipboard(extractCode(card)).then(function () {
        btn.classList.add('copied');
        if (label) label.textContent = 'Copied';
        if (timer) window.clearTimeout(timer);
        timer = window.setTimeout(function () {
          btn.classList.remove('copied');
          if (label) label.textContent = 'Copy';
        }, 1800);
      }).catch(function () {
        if (label) label.textContent = 'Select + copy';
        if (timer) window.clearTimeout(timer);
        timer = window.setTimeout(function () {
          if (label) label.textContent = 'Copy';
        }, 1800);
      });
    });
  });
})();
