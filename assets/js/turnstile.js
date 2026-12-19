/* Aryo Journal - Cloudflare Turnstile frontend bridge.
 * Configure the public Site Key here. The Secret Key belongs only in Apps Script Script Properties.
 */
(function () {
  'use strict';

  const SITE_KEY = '0x4AAAAAAG3sDuxbvlRL3HUA';
  const SCRIPT_URL = 'https://challenges.cloudflare.com/turnstile/v0/api.js?render=explicit&onload=ajTurnstileOnload';
  let resolveReady;
  let rejectReady;
  let apiPromise = new Promise((resolve, reject) => { resolveReady = resolve; rejectReady = reject; });
  let scriptStarted = false;

  function isConfigured() {
    return SITE_KEY && !SITE_KEY.includes('PASTE_');
  }

  function isVisible(element) {
    return !!(element && element.isConnected && element.getClientRects().length && getComputedStyle(element).visibility !== 'hidden');
  }

  function renderWidget(element) {
    if (!window.turnstile || !isVisible(element) || element.dataset.widgetId) return;
    const action = String(element.dataset.action || 'submit').slice(0, 32);
    try {
      const widgetId = window.turnstile.render(element, {
        sitekey: SITE_KEY,
        action,
        theme: 'light',
        language: 'id',
        callback: function () { element.dataset.verified = 'true'; },
        'expired-callback': function () { element.dataset.verified = 'false'; },
        'error-callback': function () { element.dataset.verified = 'false'; }
      });
      element.dataset.widgetId = String(widgetId);
    } catch (error) {
      element.dataset.widgetError = 'true';
    }
  }

  function scanVisibleWidgets() {
    if (!window.turnstile || !isConfigured()) return;
    document.querySelectorAll('.aj-turnstile[data-action]').forEach(renderWidget);
  }

  function loadApi() {
    if (!isConfigured()) return Promise.reject(new Error('Cloudflare Turnstile belum dikonfigurasi. Masukkan Site Key pada assets/js/turnstile.js.'));
    if (window.turnstile) return Promise.resolve(window.turnstile);
    if (!scriptStarted) {
      scriptStarted = true;
      const script = document.createElement('script');
      script.src = SCRIPT_URL;
      script.async = true;
      script.defer = true;
      script.onerror = function () { rejectReady(new Error('Widget Cloudflare gagal dimuat. Periksa koneksi atau Content Security Policy.')); };
      document.head.appendChild(script);
    }
    return apiPromise;
  }

  window.ajTurnstileOnload = function () {
    resolveReady(window.turnstile);
    scanVisibleWidgets();
  };

  window.ajGetTurnstileToken = async function (action) {
    const api = await loadApi();
    scanVisibleWidgets();
    const element = Array.from(document.querySelectorAll('.aj-turnstile[data-action]')).find(node => node.dataset.action === action);
    if (!element) throw new Error('Widget verifikasi untuk formulir ini tidak ditemukan. Muat ulang halaman.');
    renderWidget(element);
    const widgetId = element.dataset.widgetId;
    if (widgetId === undefined) throw new Error('Widget Cloudflare belum siap. Tunggu sebentar lalu coba lagi.');
    const token = api.getResponse(widgetId);
    if (!token) throw new Error('Selesaikan verifikasi Cloudflare sebelum mengirim formulir.');
    return token;
  };

  window.ajResetTurnstile = function (action) {
    if (!window.turnstile) return;
    document.querySelectorAll('.aj-turnstile[data-action]').forEach(element => {
      if (element.dataset.action !== action || element.dataset.widgetId === undefined) return;
      try { window.turnstile.reset(element.dataset.widgetId); } catch (ignored) {}
      element.dataset.verified = 'false';
    });
  };

  if ('IntersectionObserver' in window) {
    const observer = new IntersectionObserver(entries => {
      entries.forEach(entry => { if (entry.isIntersecting) renderWidget(entry.target); });
    }, { rootMargin: '120px' });
    document.addEventListener('DOMContentLoaded', function () {
      document.querySelectorAll('.aj-turnstile').forEach(element => observer.observe(element));
      const mutationObserver = new MutationObserver(scanVisibleWidgets);
      mutationObserver.observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['hidden', 'class', 'style'] });
      loadApi().then(scanVisibleWidgets).catch(function (error) {
        document.querySelectorAll('.aj-turnstile').forEach(element => {
          if (!element.dataset.widgetId) element.setAttribute('aria-label', error.message);
        });
      });
    });
  } else {
    document.addEventListener('DOMContentLoaded', function () { loadApi().then(scanVisibleWidgets).catch(function () {}); });
  }
})();
