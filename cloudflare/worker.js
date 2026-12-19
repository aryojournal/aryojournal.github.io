/**
 * Aryo Journal — Cloudflare Worker
 * Routes to configure:
 *   your-domain.example/api*
 *   your-domain.example/share/*
 * The Worker proxies browser API calls to Apps Script and Google Drive media.
 * /share/* and /feed/* return crawler-readable Open Graph HTML and redirect readers to flat Vercel routes.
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


const DRIVE_IMAGE_FALLBACK = '<svg xmlns="http://www.w3.org/2000/svg" width="640" height="360" viewBox="0 0 640 360"><rect width="640" height="360" fill="#edf1e8"/><path d="M280 132h80v58h-80z" fill="none" stroke="#7d8b72" stroke-width="5"/><circle cx="300" cy="150" r="7" fill="#7d8b72"/><path d="m285 180 25-22 18 16 14-13 13 19" fill="none" stroke="#7d8b72" stroke-width="5"/><text x="320" y="225" text-anchor="middle" font-family="Arial,sans-serif" font-size="20" fill="#556b2f">Gambar tidak tersedia</text></svg>';


function detectDriveImageType(bytes) {
  if (!(bytes instanceof Uint8Array)) return '';

  // JPEG
  if (
    bytes.length >= 3 &&
    bytes[0] === 0xff &&
    bytes[1] === 0xd8 &&
    bytes[2] === 0xff
  ) {
    return 'image/jpeg';
  }

  // PNG
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    return 'image/png';
  }

  // WebP
  if (
    bytes.length >= 12 &&
    String.fromCharCode(...bytes.slice(0, 4)) === 'RIFF' &&
    String.fromCharCode(...bytes.slice(8, 12)) === 'WEBP'
  ) {
    return 'image/webp';
  }

  // GIF
  if (bytes.length >= 6) {
    const signature = String.fromCharCode(...bytes.slice(0, 6));
    if (signature === 'GIF87a' || signature === 'GIF89a') {
      return 'image/gif';
    }
  }

  // AVIF
  if (bytes.length >= 12) {
    const brand = String.fromCharCode(...bytes.slice(4, 12));
    if (brand.startsWith('ftypavif') || brand.startsWith('ftypavis')) {
      return 'image/avif';
    }
  }

  return '';
}


async function proxyDriveMedia(request, url) {
  const allowedMethods = ['GET', 'HEAD'];

  if (!allowedMethods.includes(request.method)) {
    return new Response('Method not allowed', {
      status: 405,
      headers: {
        'allow': 'GET, HEAD',
        'cache-control': 'no-store'
      }
    });
  }

  // Validasi ID file Google Drive.
  let fileId = '';

  try {
    fileId = decodeURIComponent(
      url.pathname.slice('/media/drive/'.length)
    );
  } catch {
    fileId = '';
  }

  if (!/^[A-Za-z0-9_-]{10,200}$/.test(fileId)) {
    return new Response('Invalid Drive file ID', {
      status: 400,
      headers: {
        'cache-control': 'no-store'
      }
    });
  }

  const debug = url.searchParams.get('debug') === '1';

  // Urutan alternatif sumber gambar Google Drive.
  const candidates = [
    `https://drive.google.com/uc?export=view&id=${encodeURIComponent(fileId)}`,
    `https://drive.google.com/thumbnail?id=${encodeURIComponent(fileId)}&sz=w1600`,
    `https://drive.google.com/uc?export=download&id=${encodeURIComponent(fileId)}`,
    `https://drive.usercontent.google.com/download?id=${encodeURIComponent(fileId)}&export=download&confirm=t`
  ];

  const attempts = [];
  const MAX_IMAGE_SIZE = 12 * 1024 * 1024;

  for (let index = 0; index < candidates.length; index++) {
    const candidate = candidates[index];

    try {
      const upstream = await fetch(candidate, {
        method: 'GET',
        redirect: 'follow',
        headers: {
          'accept': 'image/avif,image/webp,image/apng,image/*,*/*;q=0.8'
        }
      });

      const contentType =
        upstream.headers.get('content-type') || '';

      if (!upstream.ok) {
        attempts.push({
          candidate: index + 1,
          status: upstream.status,
          contentType
        });

        try {
          await upstream.body?.cancel();
        } catch {}

        continue;
      }

      // Batasi ukuran sebelum mengirimkan gambar ke browser.
      const declaredLength = Number(
        upstream.headers.get('content-length') || 0
      );

      if (declaredLength > MAX_IMAGE_SIZE) {
        attempts.push({
          candidate: index + 1,
          reason: 'image-too-large',
          bytes: declaredLength
        });

        try {
          await upstream.body?.cancel();
        } catch {}

        continue;
      }

      const buffer = await upstream.arrayBuffer();

      if (buffer.byteLength === 0) {
        attempts.push({
          candidate: index + 1,
          reason: 'empty-response'
        });

        continue;
      }

      if (buffer.byteLength > MAX_IMAGE_SIZE) {
        attempts.push({
          candidate: index + 1,
          reason: 'image-too-large',
          bytes: buffer.byteLength
        });

        continue;
      }

      const bytes = new Uint8Array(buffer);
      const imageType = detectDriveImageType(bytes);

      // Jangan pernah meneruskan halaman HTML Google sebagai gambar.
      if (!imageType) {
        attempts.push({
          candidate: index + 1,
          reason: 'invalid-image-signature',
          contentType
        });

        continue;
      }

      // Endpoint diagnosis.
      if (debug) {
        return Response.json({
          ok: true,
          fileId,
          upstreamStatus: upstream.status,
          contentType: imageType,
          bytes: buffer.byteLength,
          candidate: index + 1,
          finalHost: (() => {
            try {
              return new URL(upstream.url).hostname;
            } catch {
              return '';
            }
          })(),
          message: 'Google Drive image fetched successfully.'
        }, {
          headers: {
            'cache-control': 'no-store',
            'access-control-allow-origin': '*'
          }
        });
      }

      // Header respons bersih.
      // Content-Length sengaja tidak ditentukan secara manual.
      const headers = new Headers();

      headers.set('content-type', imageType);
      headers.set(
        'cache-control',
        'public, max-age=300, s-maxage=86400, stale-while-revalidate=604800'
      );
      headers.set('cross-origin-resource-policy', 'cross-origin');
      headers.set('x-content-type-options', 'nosniff');
      headers.set('x-aryo-media-status', 'ok');

      // Hindari meneruskan header encoding atau transfer dari upstream.
      headers.set('accept-ranges', 'none');

      return new Response(
        request.method === 'HEAD' ? null : buffer,
        {
          status: 200,
          headers
        }
      );

    } catch (error) {
      attempts.push({
        candidate: index + 1,
        error: String(error).slice(0, 180)
      });
    }
  }

  console.error('Aryo Journal Drive media error', {
    fileId,
    attempts
  });

  if (debug) {
    return Response.json({
      ok: false,
      fileId,
      attempts,
      message: 'Google Drive did not return a valid public image.'
    }, {
      status: 502,
      headers: {
        'cache-control': 'no-store',
        'access-control-allow-origin': '*'
      }
    });
  }

  // Fallback gambar agar layout artikel tidak rusak.
  return new Response(DRIVE_IMAGE_FALLBACK, {
    status: 200,
    headers: {
      'content-type': 'image/svg+xml; charset=utf-8',
      'cache-control': 'public, max-age=60',
      'cross-origin-resource-policy': 'cross-origin',
      'x-content-type-options': 'nosniff',
      'x-aryo-media-status': 'upstream-not-image'
    }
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


function resolveDriveMediaUrl(value, origin) {
  const raw = String(value || '').trim();
  try {
    const parsed = new URL(raw);
    if (!/(^|\.)drive\.google\.com$/i.test(parsed.hostname)) return raw;
    const match = parsed.searchParams.get('id') || ((parsed.pathname.match(/\/(?:file\/d|d)\/([^/]+)/i) || [])[1] || '');
    if (!match || !/^[A-Za-z0-9_-]{10,200}$/.test(match)) return raw;
    return new URL('/media/drive/' + encodeURIComponent(match), origin).toString();
  } catch (ignored) { return raw; }
}

function shareHtmlPage({ title, description, image, canonical, destination, type = 'article' }) {
  const safeTitle = escapeHtml(title || 'Aryo Journal');
  const safeDescription = escapeHtml(description || 'Ruang pemikiran, refleksi, dan ide.');
  const safeImage = escapeHtml(image || 'https://aryojournal.vercel.app/assets/images/og-default.jpg');
  const safeCanonical = escapeHtml(canonical || destination);
  const safeDestination = escapeHtml(destination);
  const html = `<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${safeTitle}</title><meta name="description" content="${safeDescription}"><link rel="canonical" href="${safeCanonical}"><meta property="og:type" content="${type}"><meta property="og:site_name" content="Aryo Journal"><meta property="og:title" content="${safeTitle}"><meta property="og:description" content="${safeDescription}"><meta property="og:image" content="${safeImage}"><meta property="og:url" content="${safeCanonical}"><meta name="twitter:card" content="summary_large_image"><meta name="twitter:title" content="${safeTitle}"><meta name="twitter:description" content="${safeDescription}"><meta name="twitter:image" content="${safeImage}"><meta http-equiv="refresh" content="0;url=${safeDestination}"><script>location.replace(${JSON.stringify(destination)});</script></head><body><p>Membuka <a href="${safeDestination}">${safeTitle}</a>…</p></body></html>`;
  return new Response(html, { status:200, headers:{ 'content-type':'text/html; charset=utf-8', 'cache-control':'public, max-age=300, s-maxage=900', 'x-content-type-options':'nosniff', 'referrer-policy':'strict-origin-when-cross-origin' } });
}

async function fetchApiJson(env, params) {
  const endpoint = String(env.ARYO_API_URL || '').trim();
  if (!endpoint || !/^https:\/\/script\.google\.com\/macros\/s\//i.test(endpoint) || !/\/exec(?:\?|$)/.test(endpoint)) throw new Error('API backend belum dikonfigurasi.');
  const target = new URL(endpoint);
  Object.entries(params).forEach(([key, value]) => target.searchParams.set(key, String(value)));
  const response = await fetch(target.toString(), { method:'GET', redirect:'follow', headers:{ accept:'application/json' } });
  if (!response.ok) throw new Error('API backend tidak merespons.');
  const data = await response.json();
  if (!data || data.ok !== true) throw new Error(data && data.error || 'Konten tidak ditemukan.');
  return data;
}

async function shareArticle(request, env, url) {
  if (!['GET', 'HEAD'].includes(request.method)) return new Response('Method not allowed', { status:405, headers:{ allow:'GET, HEAD', 'cache-control':'no-store' } });
  const slug = decodeURIComponent(url.pathname.slice('/share/'.length)).trim();
  if (!slug || slug.length > 140 || !/^[a-z0-9-]+$/i.test(slug)) return new Response('Artikel tidak ditemukan.', { status:404, headers:{ 'cache-control':'no-store' } });
  try {
    const result = await fetchApiJson(env, { action:'detail', slug });
    const article = result.article || {};
    const site = String(env.SITE_URL || 'https://aryojournal.vercel.app').replace(/\/$/, '');
    const destination = site + '/detail?slug=' + encodeURIComponent(article.slug || slug);
    const image = resolveDriveMediaUrl(article.thumbnailUrl, url.origin);
    return shareHtmlPage({ title:article.seoTitle || article.title, description:article.seoDescription || article.excerpt, image, canonical:destination, destination });
  } catch (error) {
    return new Response('Artikel tidak ditemukan atau sementara tidak dapat dimuat.', { status:404, headers:{ 'cache-control':'no-store' } });
  }
}

async function shareGallery(request, env, url) {
  if (!['GET', 'HEAD'].includes(request.method)) return new Response('Method not allowed', { status:405, headers:{ allow:'GET, HEAD', 'cache-control':'no-store' } });
  const id = decodeURIComponent(url.pathname.slice('/feed/'.length)).trim();
  if (!id || id.length > 180 || !/^[A-Za-z0-9_-]+$/.test(id)) return new Response('Feed tidak ditemukan.', { status:404, headers:{ 'cache-control':'no-store' } });
  try {
    const result = await fetchApiJson(env, { action:'gallery', id, limit:1 });
    const item = (result.data || []).find(entry => String(entry.id) === id);
    if (!item) throw new Error('Feed tidak ditemukan.');
    const site = String(env.SITE_URL || 'https://aryojournal.vercel.app').replace(/\/$/, '');
    const destination = site + '/feed?id=' + encodeURIComponent(id) + '#gallery';
    const firstImage = Array.isArray(item.images) && item.images.length ? item.images[0] : item.imageUrl;
    const image = resolveDriveMediaUrl(firstImage, url.origin);
    return shareHtmlPage({ title:'Aryo Journal — Foto & Cerita', description:item.caption || 'Potongan cerita visual dari Aryo Journal.', image, canonical:destination, destination });
  } catch (error) {
    return new Response('Feed tidak ditemukan atau sementara tidak dapat dimuat.', { status:404, headers:{ 'cache-control':'no-store' } });
  }
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.pathname.startsWith('/media/drive/')) return proxyDriveMedia(request, url);
    if (url.pathname === '/api' || url.pathname.startsWith('/api/')) return proxyApi(request, env, url);
    if (url.pathname.startsWith('/share/')) return shareArticle(request, env, url);
    if (url.pathname.startsWith('/feed/')) return shareGallery(request, env, url);
    return fetch(request);
  }
};
