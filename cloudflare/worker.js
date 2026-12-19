/**
 * Aryo Journal — Cloudflare Worker
 * Routes to configure:
 *   your-domain.example/api*
 *   your-domain.example/share/*
 * The Worker proxies browser API calls to Apps Script (CORS-safe) and
 * provides server-rendered Open Graph metadata for shared article URLs.
 */
const escapeHtml = (value = '') => String(value).replace(/[&<>"']/g, char => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
}[char]));

const corsHeaders = {
  'access-control-allow-origin': '*',
  'access-control-allow-methods': 'GET, POST, OPTIONS',
  'access-control-allow-headers': 'Content-Type',
  'access-control-max-age': '86400',
  'vary': 'Origin'
};

function jsonError(message, status = 502) {
  return new Response(JSON.stringify({ ok: false, error: message }), {
    status,
    headers: { ...corsHeaders, 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' }
  });
}

async function proxyApi(request, env, url) {
  if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers: corsHeaders });
  if (!['GET', 'POST'].includes(request.method)) return jsonError('Metode tidak diizinkan.', 405);

  const apiUrl = String(env.ARYO_API_URL || '').trim();
  if (!apiUrl.startsWith('https://script.google.com/macros/s/') || !apiUrl.endsWith('/exec')) {
    return jsonError('Konfigurasi API Aryo Journal belum diatur.', 503);
  }

  try {
    const upstreamUrl = new URL(apiUrl);
    upstreamUrl.search = url.search;
    const init = { method: request.method, redirect: 'follow' };
    if (request.method === 'POST') {
      const body = await request.text();
      if (body.length > 4 * 1024 * 1024) return jsonError('Ukuran permintaan terlalu besar.', 413);
      init.headers = { 'content-type': 'text/plain;charset=utf-8' };
      init.body = body;
    }
    const upstream = await fetch(upstreamUrl.toString(), init);
    const body = await upstream.text();
    const headers = new Headers(corsHeaders);
    headers.set('content-type', upstream.headers.get('content-type') || 'application/json; charset=utf-8');
    headers.set('cache-control', 'no-store');
    headers.set('x-content-type-options', 'nosniff');
    headers.set('referrer-policy', 'strict-origin-when-cross-origin');
    return new Response(body, { status: upstream.status, headers });
  } catch (error) {
    return jsonError('Tidak dapat menghubungi backend Aryo Journal.');
  }
}

async function shareArticle(request, env, url) {
  const slug = decodeURIComponent(url.pathname.slice('/share/'.length)).trim();
  if (!slug || slug.length > 140 || !/^[a-z0-9-]+$/i.test(slug)) {
    return new Response('Artikel tidak ditemukan.', { status: 404 });
  }
  const apiUrl = String(env.ARYO_API_URL || '').trim();
  if (!apiUrl.startsWith('https://script.google.com/macros/s/') || !apiUrl.endsWith('/exec')) {
    return new Response('Konfigurasi API Aryo Journal belum diatur.', { status: 503 });
  }

  let article = null;
  try {
    const api = new URL(apiUrl);
    api.searchParams.set('action', 'detail');
    api.searchParams.set('slug', slug);
    const apiResponse = await fetch(api.toString(), { cf: { cacheTtl: 30, cacheEverything: true } });
    const data = await apiResponse.json();
    if (data && data.ok && data.article) article = data.article;
  } catch (error) {
    return new Response('Tidak dapat mengambil metadata artikel.', { status: 502 });
  }
  if (!article) return new Response('Artikel tidak ditemukan atau belum dipublikasikan.', { status: 404 });

  const title = article.title || 'Aryo Journal';
  const description = article.seoDescription || article.excerpt || 'Tulisan terbaru dari Aryo Journal.';
  const image = article.thumbnailUrl && /^https:\/\//i.test(article.thumbnailUrl)
    ? article.thumbnailUrl
    : new URL('/assets/images/og-default.jpg', url.origin).toString();
  const detailUrl = new URL('/detail.html', url.origin);
  detailUrl.searchParams.set('slug', article.slug || slug);
  const canonical = new URL('/share/' + encodeURIComponent(article.slug || slug), url.origin).toString();
  const published = article.publishedAt ? new Date(article.publishedAt).toISOString() : '';

  const html = `<!doctype html>
<html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${escapeHtml(title)} — Aryo Journal</title><meta name="description" content="${escapeHtml(description)}">
<link rel="canonical" href="${escapeHtml(canonical)}"><meta name="robots" content="index,follow,max-image-preview:large">
<meta property="og:type" content="article"><meta property="og:site_name" content="Aryo Journal"><meta property="og:locale" content="id_ID">
<meta property="og:title" content="${escapeHtml(title)}"><meta property="og:description" content="${escapeHtml(description)}">
<meta property="og:image" content="${escapeHtml(image)}"><meta property="og:image:alt" content="${escapeHtml(title)}"><meta property="og:url" content="${escapeHtml(canonical)}">
${published ? `<meta property="article:published_time" content="${escapeHtml(published)}">` : ''}
<meta name="twitter:card" content="summary_large_image"><meta name="twitter:title" content="${escapeHtml(title)}">
<meta name="twitter:description" content="${escapeHtml(description)}"><meta name="twitter:image" content="${escapeHtml(image)}">
<meta http-equiv="refresh" content="0;url=${escapeHtml(detailUrl.toString())}"></head>
<body><p>Mengarahkan ke artikel: <a href="${escapeHtml(detailUrl.toString())}">${escapeHtml(title)}</a></p>
<script>location.replace(${JSON.stringify(detailUrl.toString())});</script></body></html>`;
  return new Response(html, { status: 200, headers: {
    'content-type': 'text/html; charset=utf-8',
    'cache-control': 'public, max-age=60, stale-while-revalidate=300',
    'x-content-type-options': 'nosniff',
    'referrer-policy': 'strict-origin-when-cross-origin'
  }});
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.pathname === '/api' || url.pathname.startsWith('/api/')) return proxyApi(request, env, url);
    if (url.pathname.startsWith('/share/')) return shareArticle(request, env, url);
    return fetch(request);
  }
};
