/*
  Flotation Systems gallery lightbox
  Lightweight, dependency-free viewer used by every photo gallery on the site.

  Markup: any element with class "gallery-link" and a data-full="path/to/large.jpg"
  attribute opens the viewer. Links on one page form a single gallery that can be
  browsed with the arrows, keyboard or swipe. The caption is taken from the
  <p> that follows the link inside its .item container (if any).
*/
(function () {
  'use strict';

  var links = [];
  var current = -1;
  var overlay, stage, img, caption, counter, prevBtn, nextBtn, closeBtn, spinner;
  var lastFocus = null;
  var touchX = null, touchY = null;
  var loadToken = 0;

  function build() {
    overlay = document.createElement('div');
    overlay.className = 'glb-overlay';
    overlay.setAttribute('role', 'dialog');
    overlay.setAttribute('aria-modal', 'true');
    overlay.setAttribute('aria-label', 'Image viewer');
    overlay.setAttribute('hidden', '');
    overlay.innerHTML =
      '<button type="button" class="glb-close" aria-label="Close image viewer" title="Close (Esc)">' +
        '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M6 6l12 12M18 6L6 18"/></svg>' +
      '</button>' +
      '<button type="button" class="glb-nav glb-prev" aria-label="Previous image" title="Previous">' +
        '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M15 5l-7 7 7 7"/></svg>' +
      '</button>' +
      '<figure class="glb-stage">' +
        '<div class="glb-spinner" aria-hidden="true"></div>' +
        '<img class="glb-img" alt="">' +
        '<figcaption class="glb-caption"><span class="glb-counter"></span><span class="glb-text"></span></figcaption>' +
      '</figure>' +
      '<button type="button" class="glb-nav glb-next" aria-label="Next image" title="Next">' +
        '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M9 5l7 7-7 7"/></svg>' +
      '</button>';
    document.body.appendChild(overlay);

    stage = overlay.querySelector('.glb-stage');
    img = overlay.querySelector('.glb-img');
    caption = overlay.querySelector('.glb-text');
    counter = overlay.querySelector('.glb-counter');
    prevBtn = overlay.querySelector('.glb-prev');
    nextBtn = overlay.querySelector('.glb-next');
    closeBtn = overlay.querySelector('.glb-close');
    spinner = overlay.querySelector('.glb-spinner');

    closeBtn.addEventListener('click', close);
    prevBtn.addEventListener('click', function (e) { e.stopPropagation(); step(-1); });
    nextBtn.addEventListener('click', function (e) { e.stopPropagation(); step(1); });
    // Clicking the dimmed background (not the photo or its caption) closes the viewer.
    overlay.addEventListener('click', function (e) {
      if (e.target === overlay || e.target === stage) close();
    });
    overlay.addEventListener('touchstart', function (e) {
      if (e.touches.length !== 1) { touchX = null; return; }
      touchX = e.touches[0].clientX; touchY = e.touches[0].clientY;
    }, { passive: true });
    overlay.addEventListener('touchend', function (e) {
      if (touchX === null) return;
      var dx = e.changedTouches[0].clientX - touchX;
      var dy = e.changedTouches[0].clientY - touchY;
      touchX = null;
      if (Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(dy)) step(dx < 0 ? 1 : -1);
    });
  }

  function captionFor(link) {
    var item = link.closest ? link.closest('.item') : null;
    var p = item ? item.querySelector('p') : null;
    return p ? p.textContent.replace(/\s+/g, ' ').trim() : '';
  }

  function show(index) {
    if (!links.length) return;
    current = (index + links.length) % links.length;
    var link = links[current];
    var src = link.getAttribute('data-full');
    var text = captionFor(link);
    var token = ++loadToken;

    overlay.classList.add('glb-loading');
    img.classList.remove('glb-ready');
    img.onload = function () {
      if (token !== loadToken) return;
      overlay.classList.remove('glb-loading');
      img.classList.add('glb-ready');
    };
    img.onerror = img.onload;
    img.alt = text || (link.querySelector('img') ? link.querySelector('img').alt : '') || 'Gallery image';
    img.src = src;
    if (img.complete && img.naturalWidth) img.onload();

    caption.textContent = text;
    counter.textContent = links.length > 1 ? (current + 1) + ' / ' + links.length : '';
    overlay.classList.toggle('glb-single', links.length < 2);

    // Warm the cache for the neighbours so paging is instant.
    if (links.length > 1) {
      [current + 1, current - 1].forEach(function (i) {
        var l = links[(i + links.length) % links.length];
        var pre = new Image();
        pre.src = l.getAttribute('data-full');
      });
    }
  }

  function step(dir) { show(current + dir); }

  function open(index) {
    if (!overlay) build();
    lastFocus = document.activeElement;
    overlay.removeAttribute('hidden');
    document.documentElement.classList.add('glb-open');
    // Force a reflow so the fade-in transition runs.
    void overlay.offsetWidth;
    overlay.classList.add('glb-visible');
    show(index);
    closeBtn.focus();
  }

  function close() {
    if (!overlay || overlay.hasAttribute('hidden')) return;
    overlay.classList.remove('glb-visible');
    document.documentElement.classList.remove('glb-open');
    overlay.setAttribute('hidden', '');
    loadToken++;
    img.removeAttribute('src');
    current = -1;
    if (lastFocus && lastFocus.focus) lastFocus.focus();
  }

  function onKey(e) {
    if (!overlay || overlay.hasAttribute('hidden')) return;
    switch (e.key) {
      case 'Escape': case 'Esc': e.preventDefault(); close(); break;
      case 'ArrowLeft': case 'Left': e.preventDefault(); step(-1); break;
      case 'ArrowRight': case 'Right': e.preventDefault(); step(1); break;
      case 'Tab':
        // Keep keyboard focus inside the viewer.
        var f = [closeBtn, prevBtn, nextBtn].filter(function (b) { return b.offsetParent !== null; });
        var i = f.indexOf(document.activeElement);
        e.preventDefault();
        f[(i + (e.shiftKey ? -1 : 1) + f.length) % f.length].focus();
        break;
    }
  }

  function init() {
    links = Array.prototype.slice.call(document.querySelectorAll('.gallery-link[data-full]'));
    links.forEach(function (link, i) {
      if (!link.hasAttribute('role')) link.setAttribute('role', 'button');
      if (!link.hasAttribute('tabindex')) link.setAttribute('tabindex', '0');
      if (!link.hasAttribute('aria-label')) link.setAttribute('aria-label', 'View larger image');
      link.addEventListener('click', function (e) { e.preventDefault(); open(i); });
      link.addEventListener('keydown', function (e) {
        if (e.key === 'Enter' || e.key === ' ' || e.key === 'Spacebar') { e.preventDefault(); open(i); }
      });
    });
    document.addEventListener('keydown', onKey);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
