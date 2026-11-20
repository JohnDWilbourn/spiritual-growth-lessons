/*
 * doc-actions.js — shared handler for the document buttons
 * (PDF, Link, Copy, Image, HTML, Embed) on the Temple Door sites:
 * Spiritual Growth Lessons, Study Hall, Illuminations and The Watchman.
 * The same file sits in each site's assets/ folder.
 *
 * Each page loads this file once, e.g.:
 *   <script src="../assets/doc-actions.js"></script>   (pages one folder down)
 *   <script src="assets/doc-actions.js"></script>      (pages at the site root)
 * The buttons call docAction('pdf' | 'link' | 'clipboard' | 'copy' | 'image' | 'html' | 'embed').
 * This file never changes page text; it only reads the page.
 */
(function () {
  'use strict';

  var H2C_URL = 'https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js';

  // Menus, button bars, pop-ups and other page furniture that are not part of the
  // document itself. Left out of Copy, Image and printouts.
  var CHROME = 'nav:not(.toc), .top-bar, #site-bar, .home-bar, .doc-actions, .action-bar, ' +
    '.actions, #docToast, .toast, .verse-tooltip, .ref-tip, #sidebar, #sidebar-overlay, ' +
    '#progress-bar, .back-link, .nav-footer, .doctrine-tags, noscript, script';
  // The button bars only. Left out of the downloaded HTML file.
  var BARS = '.doc-actions, .action-bar, .actions, #docToast, .toast, script, #docActionsPrint';

  /* ---------- small helpers ---------- */

  var toastTimer = null;
  function toast(msg, ms) {
    var el = document.getElementById('docToast');
    if (!el) {
      el = document.createElement('div');
      el.id = 'docToast';
      el.setAttribute('role', 'status');
      el.style.cssText = 'display:none;position:fixed;bottom:1.5rem;right:1.5rem;' +
        'background:#2a2118;color:#f4ecd8;padding:0.6rem 1.2rem;border-radius:4px;' +
        "font-family:Cinzel,'Cormorant Garamond',serif;font-size:0.8rem;letter-spacing:0.05em;" +
        'z-index:9999;box-shadow:0 2px 8px rgba(0,0,0,0.3);max-width:80vw;';
      document.body.appendChild(el);
    }
    el.setAttribute('aria-live', 'polite');
    el.textContent = msg;
    el.style.display = 'block';
    el.style.opacity = '1';       // some pages fade their pop-up in with opacity
    el.classList.add('show');     // ...or with a .show class
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () {
      el.style.display = 'none';
      el.classList.remove('show');
    }, ms || 2400);
  }

  function pageUrl() {
    // The address without any #section jump, so the link opens the lesson at the top.
    return location.href.split('#')[0];
  }

  function fileSlug() {
    var name = location.pathname.split('/').pop() || 'page';
    name = name.replace(/\.html?$/i, '');
    if (!name || name === 'index') {
      name = (document.title || 'page').replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '').toLowerCase();
    }
    return name;
  }

  function pageTitle() {
    var h1 = document.querySelector('h1');
    return (h1 && h1.textContent.trim()) || document.title;
  }

  function removeAll(root, selector) {
    var junk = root.querySelectorAll(selector);
    for (var i = 0; i < junk.length; i++) {
      if (junk[i].parentNode) junk[i].parentNode.removeChild(junk[i]);
    }
  }

  function isChrome(el) {
    return el.nodeType === 1 && el.matches && el.matches(CHROME);
  }

  // The document itself: the page with menus, button bars, pop-ups and scripts taken out.
  function contentClone() {
    var copy = document.body.cloneNode(true);
    removeAll(copy, CHROME);
    return copy;
  }

  // Copy text to the clipboard. Tries the modern API, then the older copy command,
  // and as a last resort shows the text in a box so it can be copied by hand.
  function copyText(text, okMsg, html) {
    function legacy() {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.cssText = 'position:fixed;top:0;left:0;width:1px;height:1px;opacity:0;';
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      try { ta.setSelectionRange(0, text.length); } catch (e) {}
      var ok = false;
      try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      document.body.removeChild(ta);
      if (ok) { toast(okMsg); return; }
      window.prompt('Copy this (Ctrl+C or long-press, then Copy):', text);
    }
    try {
      if (html && navigator.clipboard && window.ClipboardItem && navigator.clipboard.write) {
        var item = new ClipboardItem({
          'text/plain': new Blob([text], { type: 'text/plain' }),
          'text/html': new Blob([html], { type: 'text/html' })
        });
        navigator.clipboard.write([item]).then(function () { toast(okMsg); }, function () {
          navigator.clipboard.writeText(text).then(function () { toast(okMsg); }, legacy);
        });
        return;
      }
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(function () { toast(okMsg); }, legacy);
        return;
      }
    } catch (e) { /* fall through */ }
    legacy();
  }

  function downloadBlob(blob, filename) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
  }

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      if (window.html2canvas) return resolve(window.html2canvas);
      var s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.crossOrigin = 'anonymous';
      s.onload = function () { window.html2canvas ? resolve(window.html2canvas) : reject(new Error('library missing')); };
      s.onerror = function () { reject(new Error('could not load ' + src)); };
      document.head.appendChild(s);
    });
  }

  /* ---------- print stylesheet (used by the PDF button) ---------- */

  function addPrintStyles() {
    if (document.getElementById('docActionsPrint')) return;
    var css =
      '@media print {' +
      ' ' + CHROME.replace(/, script$/, '') + ' { display: none !important; }' +
      ' html, body { background: #fff !important; }' +
      ' .page { max-width: 100% !important; margin: 0 !important; padding: 0 !important; }' +
      ' .scripture-block, .phase-header, blockquote { break-inside: avoid; page-break-inside: avoid; }' +
      ' h1, h2, h3, .phase-header { break-after: avoid; page-break-after: avoid; }' +
      ' a { color: inherit !important; text-decoration: none !important; }' +
      ' * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }' +
      '}' +
      '@page { margin: 0.6in; }' +
      // Phones: some menu bars are a fixed 48px tall, so their links spill down over the
      // buttons and swallow the taps. Let the bar grow to fit instead (no change when it fits).
      '@media (max-width: 760px) {' +
      ' .top-bar { height: auto !important; min-height: 48px; flex-wrap: wrap; row-gap: 0.3rem;' +
      '   padding-top: 0.45rem !important; padding-bottom: 0.45rem !important; }' +
      ' .top-bar-links { flex-wrap: wrap; row-gap: 0.3rem; }' +
      '}';
    var st = document.createElement('style');
    st.id = 'docActionsPrint';
    st.textContent = css;
    document.head.appendChild(st);
  }

  /* ---------- the six actions ---------- */

  function doPdf() {
    addPrintStyles();
    toast('In the print window, choose "Save as PDF".', 3500);
    setTimeout(function () { window.print(); }, 50);
  }

  function doLink() {
    copyText(pageUrl(), 'Link copied');
  }

  function doCopy() {
    var clone = contentClone();
    // innerText needs the element in the page to keep line breaks; render it off-screen.
    var holder = document.createElement('div');
    holder.style.cssText = 'position:absolute;left:-99999px;top:0;width:800px;';
    holder.appendChild(clone);
    document.body.appendChild(holder);
    var text = clone.innerText.replace(/\n{3,}/g, '\n\n').trim();
    document.body.removeChild(holder);
    text += '\n\nSource: ' + pageUrl();
    var html = clone.innerHTML + '<p>Source: <a href="' + pageUrl() + '">' + pageUrl() + '</a></p>';
    copyText(text, 'Text copied', html);
  }

  function doImage() {
    toast('Preparing image…', 15000);
    var target = document.querySelector('.page') || document.body;
    // Lessons keep everything in .page; elsewhere the title sits outside it, so use the whole page.
    if (target !== document.body && document.querySelector('h1') && !target.querySelector('h1')) target = document.body;
    loadScript(H2C_URL).then(function (h2c) {
      // Keep the canvas under what phones allow (about 16 million pixels, 32,000 px tall).
      var w = target.scrollWidth, h = target.scrollHeight;
      var scale = Math.min(2, Math.sqrt(16000000 / (w * h)), 32000 / h);
      scale = Math.max(scale, 0.5);
      var bg = getComputedStyle(document.body).backgroundColor;
      if (!bg || bg === 'rgba(0, 0, 0, 0)' || bg === 'transparent') bg = '#ffffff';
      return h2c(target, {
        backgroundColor: bg,
        scale: scale,
        useCORS: true,
        windowWidth: document.documentElement.clientWidth,
        ignoreElements: isChrome
      });
    }).then(function (canvas) {
      return new Promise(function (resolve, reject) {
        if (canvas.toBlob) {
          canvas.toBlob(function (b) { b ? resolve(b) : reject(new Error('empty image')); }, 'image/png');
        } else {
          fetch(canvas.toDataURL('image/png')).then(function (r) { return r.blob(); }).then(resolve, reject);
        }
      });
    }).then(function (blob) {
      downloadBlob(blob, fileSlug() + '.png');
      toast('Image downloaded');
    }).catch(function (err) {
      if (window.console) console.error('doc-actions image:', err);
      toast('Image could not be made on this device. Use PDF instead.', 4000);
    });
  }

  function doHtml() {
    // A standalone copy of the page: same styles and text, without the buttons and scripts.
    var doc = document.documentElement.cloneNode(true);
    removeAll(doc, BARS);
    var head = doc.querySelector('head');
    if (head && !head.querySelector('base')) {
      // Makes the saved file's links (other pages, search) still point to the website.
      var base = document.createElement('base');
      base.setAttribute('href', pageUrl());
      var charset = head.querySelector('meta[charset]');
      if (charset && charset.nextSibling) head.insertBefore(base, charset.nextSibling);
      else head.insertBefore(base, head.firstChild);
    }
    var html = '<!DOCTYPE html>\n' + doc.outerHTML;
    downloadBlob(new Blob([html], { type: 'text/html;charset=utf-8' }), fileSlug() + '.html');
    toast('HTML file downloaded');
  }

  function doEmbed() {
    var t = pageTitle().replace(/&/g, '&amp;').replace(/"/g, '&quot;');
    var snippet = '<iframe src="' + pageUrl() + '" title="' + t + '" width="100%" height="800" ' +
      'style="border:1px solid #d8cfb8;border-radius:4px;" loading="lazy"></iframe>';
    copyText(snippet, 'Embed code copied');
  }

  var actions = {
    pdf: doPdf, link: doLink, clipboard: doCopy, copy: doCopy,
    image: doImage, html: doHtml, embed: doEmbed
  };

  window.docAction = function (type) {
    var fn = actions[type];
    if (!fn) { toast('Unknown action: ' + type); return; }
    try { fn(); } catch (err) {
      if (window.console) console.error('doc-actions ' + type + ':', err);
      toast('That did not work here. Try PDF instead.', 4000);
    }
  };

  /* ---------- accurate tooltips on the existing buttons ---------- */

  var titles = {
    pdf: 'Save as PDF (opens the print window)',
    link: 'Copy link to this page',
    clipboard: 'Copy the text of this page',
    copy: 'Copy the text of this page',
    image: 'Download this page as an image (PNG)',
    html: 'Download this page as an HTML file',
    embed: 'Copy code to embed this page in another site'
  };
  function setTitles() {
    var btns = document.querySelectorAll('[onclick*="docAction("]');
    for (var i = 0; i < btns.length; i++) {
      var m = /docAction\('([a-z]+)'\)/.exec(btns[i].getAttribute('onclick') || '');
      if (m && titles[m[1]]) {
        // Pages that show their own hover label from data-tip keep it; the rest get a title.
        if (!btns[i].hasAttribute('data-tip')) btns[i].title = titles[m[1]];
        btns[i].setAttribute('aria-label', titles[m[1]]);
      }
      if (btns[i].tagName === 'BUTTON' && !btns[i].getAttribute('type')) btns[i].setAttribute('type', 'button');
    }
  }
  addPrintStyles();
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', setTitles);
  else setTitles();
})();
