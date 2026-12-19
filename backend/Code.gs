/**
 * ARYO JOURNAL — Google Apps Script backend
 * Bound to one Google Spreadsheet. Deploy as Web App:
 * Execute as: Me | Who has access: Anyone
 */

const SETUP_ADMIN_PASSWORD = '';
const ADMIN_EMAIL = 'aryojournal@gmail.com';
const SITE_URL = 'https://aryojournal.vercel.app';
const WORKER_PUBLIC_URL = 'https://aryo-journal.aryojournal.workers.dev';
const UPLOAD_FOLDER_NAME = 'Aryo Journal — Article Media';
const ADMIN_SESSION_SECONDS = 21600; // 6 hours
const VIEW_DEDUPE_SECONDS = 1800;    // 30 minutes
const MAX_IMAGE_BYTES = 2 * 1024 * 1024;

const SHEETS = {
  Articles: ['id','slug','title','titleEn','excerpt','excerptEn','category','tags','thumbnailUrl','content','contentEn','status','featured','createdAt','updatedAt','publishedAt','views','seoTitle','seoDescription','newsletterSent','newsletterSentAt'],
  Comments: ['id','articleId','name','email','content','status','createdAt','targetType','galleryId'],
  ArticleLikes: ['id','articleId','visitorId','createdAt'],
  Subscribers: ['id','email','name','language','token','active','subscribedAt','unsubscribedAt'],
  NewsletterDeliveries: ['id','articleId','subscriberId','email','sentAt'],
  Questions: ['id','name','email','question','status','answer','createdAt','answeredAt'],
  QuestionLikes: ['id','questionId','visitorId','createdAt'],
  GalleryLikes: ['id','galleryId','visitorId','createdAt'],
  ContactMessages: ['id','name','email','subject','message','status','createdAt'],
  InstagramGallery: ['id','imageUrl','imageUrls','permalink','caption','altText','sortOrder','status','createdAt','updatedAt']
};

/** Ensure the legacy storage sheet exists; this table now stores photo-feed posts. */
function setupInstagramGallerySheet() {
  const props = PropertiesService.getScriptProperties();
  const storedId = props.getProperty('SPREADSHEET_ID');
  const ss = storedId ? SpreadsheetApp.openById(storedId) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet belum terhubung. Jalankan setup() terlebih dahulu.');
  if (!storedId) props.setProperty('SPREADSHEET_ID', ss.getId());
  const headers = SHEETS.InstagramGallery;
  let sheet = ss.getSheetByName('InstagramGallery');
  if (!sheet) sheet = ss.insertSheet('InstagramGallery');
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else {
    const current = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(String);
    const missing = headers.filter(header => current.indexOf(header) === -1);
    if (missing.length) sheet.getRange(1, 1, 1, current.length + missing.length).setValues([current.concat(missing)]);
    sheet.setFrozenRows(1);
  }
  return { ok: true, spreadsheet: ss.getUrl(), sheet: 'InstagramGallery' };
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Buka Apps Script dari Google Spreadsheet yang akan dipakai.');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SPREADSHEET_ID', ss.getId());

  Object.keys(SHEETS).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    const headers = SHEETS[name];
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    } else {
      const current = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(String);
      const missing = headers.filter(h => current.indexOf(h) === -1);
      if (missing.length) {
        const next = current.concat(missing);
        sheet.getRange(1, 1, 1, next.length).setValues([next]);
      }
      sheet.setFrozenRows(1);
    }
  });

  if (!props.getProperty('ADMIN_PASSWORD_HASH')) resetAdminPassword();
  if (!props.getProperty('UPLOAD_FOLDER_ID')) {
    const folder = DriveApp.createFolder(UPLOAD_FOLDER_NAME);
    props.setProperty('UPLOAD_FOLDER_ID', folder.getId());
  }
  // Trigger the mail scope during the initial owner authorization flow.
  MailApp.getRemainingDailyQuota();
  Logger.log('Aryo Journal siap. Spreadsheet: ' + ss.getUrl());
}

/**
 * Create the GalleryLikes sheet and append gallery-comment columns safely.
 * Run this once after deploying the updated Code.gs; existing rows are preserved.
 */
function setupGalleryFeatures() {
  const ss = ss_();
  let feedSheet = ss.getSheetByName('InstagramGallery');
  if (!feedSheet) feedSheet = ss.insertSheet('InstagramGallery');
  const feedHeaders = SHEETS.InstagramGallery;
  if (feedSheet.getLastRow() === 0) { feedSheet.getRange(1,1,1,feedHeaders.length).setValues([feedHeaders]); feedSheet.setFrozenRows(1); }
  else { const feedCurrent = feedSheet.getRange(1,1,1,Math.max(feedSheet.getLastColumn(),1)).getValues()[0].map(String); const feedMissing = feedHeaders.filter(header => feedCurrent.indexOf(header) === -1); if (feedMissing.length) feedSheet.getRange(1,1,1,feedCurrent.length+feedMissing.length).setValues([feedCurrent.concat(feedMissing)]); feedSheet.setFrozenRows(1); }
  const galleryHeaders = SHEETS.GalleryLikes;
  let likesSheet = ss.getSheetByName('GalleryLikes');
  if (!likesSheet) likesSheet = ss.insertSheet('GalleryLikes');
  if (likesSheet.getLastRow() === 0) {
    likesSheet.getRange(1, 1, 1, galleryHeaders.length).setValues([galleryHeaders]);
    likesSheet.setFrozenRows(1);
    likesSheet.getRange(1, 1, 1, galleryHeaders.length).setFontWeight('bold');
  } else {
    const current = likesSheet.getRange(1, 1, 1, Math.max(likesSheet.getLastColumn(), 1)).getValues()[0].map(String);
    const missing = galleryHeaders.filter(header => current.indexOf(header) === -1);
    if (missing.length) likesSheet.getRange(1, 1, 1, current.length + missing.length).setValues([current.concat(missing)]);
    likesSheet.setFrozenRows(1);
  }
  const commentsSheet = ss.getSheetByName('Comments');
  if (!commentsSheet) throw new Error('Sheet Comments belum tersedia. Pastikan setup awal sudah dijalankan.');
  const commentHeaders = SHEETS.Comments;
  const currentComments = commentsSheet.getRange(1, 1, 1, Math.max(commentsSheet.getLastColumn(), 1)).getValues()[0].map(String);
  const missingComments = commentHeaders.filter(header => currentComments.indexOf(header) === -1);
  if (missingComments.length) commentsSheet.getRange(1, 1, 1, currentComments.length + missingComments.length).setValues([currentComments.concat(missingComments)]);
  commentsSheet.setFrozenRows(1);
  return { ok:true, spreadsheet:ss.getUrl(), sheets:['GalleryLikes','Comments'], addedGalleryColumns:missingComments };
}

/** Run setup() once after replacing SETUP_ADMIN_PASSWORD above. */
function resetAdminPassword() {
  const password = String(SETUP_ADMIN_PASSWORD || '').trim();
  if (password.length < 16 || password.indexOf('GANTI_DENGAN_') === 0) {
    throw new Error('Ubah SETUP_ADMIN_PASSWORD menjadi password unik minimal 16 karakter, lalu jalankan resetAdminPassword().');
  }
  const salt = randomToken_();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('ADMIN_PASSWORD_SALT', salt);
  props.setProperty('ADMIN_PASSWORD_HASH', sha256Hex_(salt + ':' + password));
  Logger.log('Hash password admin tersimpan. Hapus/ganti nilai password awal di source setelah setup.');
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || 'ping');
  if (action === 'unsubscribe') return unsubscribePage_(String(params.token || ''));

  let result;
  try {
    result = routeGet_(action, params);
  } catch (err) {
    result = { ok: false, error: publicError_(err) };
  }

  const callback = String(params.callback || '');
  if (callback) {
    if (!/^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
      return ContentService.createTextOutput('/* invalid callback */').setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(callback + '(' + JSON.stringify(result) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return jsonOutput_(result);
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(payload.action || '');
    const result = routePost_(action, payload);
    return jsonOutput_(result);
  } catch (err) {
    return jsonOutput_({ ok: false, error: publicError_(err) });
  }
}

function routeGet_(action, p) {
  switch (action) {
    case 'ping':
      return {
        ok: true,
        service: 'Aryo Journal API',
        version: 'AJ-GITHUB-PAGES-FEED-20261219'
      };

    case 'articles':
      return listArticles_(p);

    case 'detail':
      return getArticleDetail_(p);

    case 'questions':
      return listPublicQuestions_(p);

    case 'comments':
      return listPublicComments_(p);

    case 'gallery':
    case 'instagramGallery': // backward compatibility for older cached clients
      return listPublicGallery_(p);

    case 'galleryComments':
      return listPublicComments_({ galleryId: p.galleryId, limit: p.limit });

    default:
      return {
        ok: false,
        error: 'Aksi GET tidak dikenal.',
        receivedAction: action
      };
  }
}

function routePost_(action, p) {
  action = String(action || '').trim();

  switch (action) {
    // Pertahankan semua case yang sudah ada di sini.

    case 'adminGallery':
    case 'adminInstagramGallery': // backward compatibility
      requireAdmin_(p.token);
      return adminGalleryList_();

    case 'saveGallery':
    case 'saveInstagramGallery': // backward compatibility; no Instagram permalink required
      requireAdmin_(p.token);
      return saveGallery_(p);

    case 'deleteGallery':
    case 'deleteInstagramGallery': // backward compatibility
      requireAdmin_(p.token);
      return deleteGallery_(p.id);

    case 'toggleGalleryLike':
      return toggleGalleryLike_(p);

    case 'addGalleryComment':
      return addGalleryComment_(p);
    case 'login': return adminLogin_(p);
    case 'incrementView': return incrementView_(p);
    case 'toggleLike': return toggleLike_(p, 'article');
    case 'toggleQuestionLike': return toggleLike_(p, 'question');
    case 'addComment': return addComment_(p);
    case 'subscribe': return subscribe_(p);
    case 'addQuestion': return addQuestion_(p);
    case 'submitContact': return submitContact_(p);
    case 'adminDashboard': requireAdmin_(p.token); return adminDashboard_();
    case 'adminArticles': requireAdmin_(p.token); return adminList_('Articles');
    case 'saveArticle': requireAdmin_(p.token); return saveArticle_(p);
    case 'deleteArticle': requireAdmin_(p.token); return deleteArticle_(p);
    case 'adminQuestions': requireAdmin_(p.token); return adminList_('Questions');
    case 'replyQuestion': requireAdmin_(p.token); return replyQuestion_(p);
    case 'setQuestionStatus': requireAdmin_(p.token); return setQuestionStatus_(p);
    case 'adminComments': requireAdmin_(p.token); return adminList_('Comments');
    case 'moderateComment': requireAdmin_(p.token); return moderateComment_(p);
    case 'deleteComment': requireAdmin_(p.token); return deleteRecord_('Comments', p.id);
    case 'adminSubscribers': requireAdmin_(p.token); return adminList_('Subscribers');
    case 'adminMessages': requireAdmin_(p.token); return adminList_('ContactMessages');
    case 'deleteMessage': requireAdmin_(p.token); return deleteRecord_('ContactMessages', p.id);
    case 'deleteSubscriber': requireAdmin_(p.token); return deleteRecord_('Subscribers', p.id);
    default:
  return {
    ok: false,
    error: 'Aksi POST tidak dikenal: [' + action + ']',
    receivedAction: action,
    backendVersion: 'AJ-GITHUB-PAGES-FEED-20261219',
    availableGalleryActions: [
      'adminGallery',
      'saveGallery',
      'deleteGallery',
      'toggleGalleryLike',
      'addGalleryComment'
    ]
  };
  }
}

/* ---------- Public content ---------- */

function listArticles_(p) {
  const all = objects_('Articles').filter(x => String(x.status).toUpperCase() === 'PUBLISHED');
  const query = normalize_(p.q || '').toLowerCase();
  const category = normalize_(p.category || '').toLowerCase();
  const order = String(p.order || 'newest');
  let items = all.filter(a => {
    const searchable = [a.title, a.titleEn, a.excerpt, a.excerptEn, a.category, a.tags].join(' ').toLowerCase();
    return (!query || searchable.indexOf(query) > -1) && (!category || String(a.category || '').toLowerCase() === category);
  });
  items.sort((a,b) => order === 'popular'
    ? Number(b.views || 0) - Number(a.views || 0)
    : new Date(b.publishedAt || b.createdAt).getTime() - new Date(a.publishedAt || a.createdAt).getTime());

  const page = Math.max(1, parseInt(p.page || '1', 10) || 1);
  const limit = Math.min(24, Math.max(1, parseInt(p.limit || '6', 10) || 6));
  const total = items.length;
  const pages = Math.max(1, Math.ceil(total / limit));
  const start = (page - 1) * limit;
  const likes = countMap_('ArticleLikes', 'articleId');
  const mapped = items.slice(start, start + limit).map(a => publicArticle_(a, likes[a.id] || 0, false));
  const categories = Array.from(new Set(all.map(a => String(a.category || '').trim()).filter(Boolean))).sort();
  const popular = all.slice().sort((a,b) => Number(b.views || 0) - Number(a.views || 0)).slice(0,5)
    .map(a => publicArticle_(a, likes[a.id] || 0, false));
  return { ok: true, data: mapped, page, pages, total, categories, popular };
}

function getArticleDetail_(p) {
  const key = String(p.id || p.slug || '').trim();
  if (!key) return { ok: false, error: 'Artikel tidak ditemukan.' };
  const article = objects_('Articles').find(a => (String(a.id) === key || String(a.slug) === key) && String(a.status).toUpperCase() === 'PUBLISHED');
  if (!article) return { ok: false, error: 'Artikel tidak ditemukan atau belum dipublikasikan.' };
  const likes = countWhere_('ArticleLikes', 'articleId', article.id);
  const comments = listPublicComments_({ articleId: article.id, limit: 100 }).data;
  return { ok: true, article: publicArticle_(article, likes, true), comments };
}

function publicArticle_(a, likes, includeContent) {
  const out = {
    id: a.id, slug: a.slug, title: a.title, titleEn: a.titleEn || '',
    excerpt: a.excerpt || '', excerptEn: a.excerptEn || '', category: a.category || 'Catatan',
    tags: a.tags || '', thumbnailUrl: a.thumbnailUrl || '', publishedAt: iso_(a.publishedAt || a.createdAt),
    views: Number(a.views || 0), likes: Number(likes || 0), readingTime: Math.max(1, Math.ceil(String(a.content || '').replace(/<[^>]+>/g, ' ').trim().split(/\s+/).filter(Boolean).length / 220)), featured: String(a.featured) === 'TRUE' || a.featured === true,
    seoTitle: a.seoTitle || '', seoDescription: a.seoDescription || '', author: 'Aryo Yulio Prasetya'
  };
  if (includeContent) {
    out.content = a.content || '';
    out.contentEn = a.contentEn || '';
  }
  return out;
}

function listPublicComments_(p) {
  const articleId = String(p.articleId || '');
  const galleryId = String(p.galleryId || '');
  const targetType = galleryId ? 'GALLERY' : 'ARTICLE';
  const comments = objects_('Comments').filter(c => {
    if (String(c.status).toUpperCase() !== 'APPROVED') return false;
    const type = String(c.targetType || 'ARTICLE').toUpperCase();
    if (type !== targetType) return false;
    if (galleryId) return String(c.galleryId || '') === galleryId;
    return !articleId || String(c.articleId || '') === articleId;
  });
  comments.sort((a,b) => new Date(a.createdAt).getTime() - new Date(b.createdAt).getTime());
  const limit = Math.min(100, Math.max(1, parseInt(p.limit || '50', 10) || 50));
  return { ok: true, data: comments.slice(0, limit).map(c => ({
    id:c.id, name:c.name || 'Pembaca', content:c.content, createdAt:iso_(c.createdAt)
  })) };
}

function incrementView_(p) {
  const articleId = String(p.articleId || '');
  const visitorId = String(p.visitorId || '').slice(0, 100);
  if (!articleId || !visitorId) return { ok:false, error:'Identitas kunjungan tidak valid.' };
  return withLock_(() => {
    const cache = CacheService.getScriptCache();
    const key = 'view:' + sha256Hex_(articleId + ':' + visitorId).slice(0, 48);
    if (cache.get(key)) return { ok:true, counted:false };
    const sheet = sheet_('Articles');
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(String);
    const idCol = headers.indexOf('id');
    const viewsCol = headers.indexOf('views');
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][idCol]) === articleId) {
        const next = Number(rows[i][viewsCol] || 0) + 1;
        sheet.getRange(i + 1, viewsCol + 1).setValue(next);
        cache.put(key, '1', VIEW_DEDUPE_SECONDS);
        return { ok:true, counted:true, views:next };
      }
    }
    return { ok:false, error:'Artikel tidak ditemukan.' };
  });
}

function toggleLike_(p, type) {
  const id = String(type === 'article' ? p.articleId : (p.questionId || ''));
  const visitorId = String(p.visitorId || '').slice(0, 100);
  const targetSheet = type === 'article' ? 'ArticleLikes' : 'QuestionLikes';
  const keyField = type === 'article' ? 'articleId' : 'questionId';
  if (!id || !visitorId) return { ok:false, error:'Data like tidak valid.' };
  return withLock_(() => {
    const sheet = sheet_(targetSheet);
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(String);
    const keyCol = headers.indexOf(keyField);
    const visitorCol = headers.indexOf('visitorId');
    let existingRow = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][keyCol]) === id && String(rows[i][visitorCol]) === visitorId) { existingRow = i + 1; break; }
    }
    if (existingRow > 0) sheet.deleteRow(existingRow);
    else append_(targetSheet, { id:uuid_(), [keyField]:id, visitorId, createdAt:new Date() });
    return { ok:true, liked:existingRow < 0, count:countWhere_(targetSheet, keyField, id) };
  });
}

function addComment_(p) {
  rateLimit_('comment', p.visitorId, 3, 3600);
  const articleId = String(p.articleId || '');
  const name = normalize_(p.name || 'Pembaca').slice(0, 60) || 'Pembaca';
  const email = normalize_(p.email || '').slice(0, 150);
  const content = normalize_(p.content || '').slice(0, 1500);
  if (!articleId || content.length < 3) throw new Error('Komentar minimal 3 karakter.');
  if (email && !validEmail_(email)) throw new Error('Format email tidak valid.');
  const article = objects_('Articles').find(a => String(a.id) === articleId && String(a.status).toUpperCase() === 'PUBLISHED');
  if (!article) throw new Error('Artikel tidak tersedia.');
  append_('Comments', { id:uuid_(), articleId, name, email, content, status:'PENDING', createdAt:new Date(), targetType:'ARTICLE', galleryId:'' });
  return { ok:true, message:'Komentar terkirim dan menunggu moderasi.' };
}

function listPublicQuestions_(p) {
  const all = objects_('Questions').filter(q => String(q.status).toUpperCase() === 'APPROVED');
  all.sort((a,b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
  const tab = String(p.tab || 'all');
  const filtered = all.filter(q => tab === 'answered' ? !!String(q.answer || '').trim() : tab === 'unanswered' ? !String(q.answer || '').trim() : true);
  const page = Math.max(1, parseInt(p.page || '1', 10) || 1);
  const limit = Math.min(30, Math.max(1, parseInt(p.limit || '10', 10) || 10));
  const likeMap = countMap_('QuestionLikes', 'questionId');
  return {
    ok:true,
    data:filtered.slice((page - 1) * limit, page * limit).map(q => ({
      id:q.id, name:q.name || 'Anonim', question:q.question, answer:q.answer || '',
      createdAt:iso_(q.createdAt), answeredAt:iso_(q.answeredAt), likes:likeMap[q.id] || 0,
      answered:!!String(q.answer || '').trim()
    })),
    total:filtered.length, page, pages:Math.max(1, Math.ceil(filtered.length / limit))
  };
}

function addQuestion_(p) {
  rateLimit_('question', p.visitorId, 2, 3600);
  const question = normalize_(p.question || '').slice(0, 1200);
  const name = normalize_(p.name || 'Anonim').slice(0, 60) || 'Anonim';
  const email = normalize_(p.email || '').slice(0, 150);
  if (question.length < 12) throw new Error('Tulis pertanyaan minimal 12 karakter.');
  if (email && !validEmail_(email)) throw new Error('Format email tidak valid.');
  append_('Questions', { id:uuid_(), name, email, question, status:'PENDING', answer:'', createdAt:new Date(), answeredAt:'' });
  return { ok:true, message:'Pertanyaan terkirim. Aryo akan meninjau sebelum ditampilkan.' };
}

function subscribe_(p) {
  rateLimit_('subscribe', p.visitorId || p.email, 5, 3600);
  const email = normalize_(p.email || '').toLowerCase().slice(0, 150);
  const name = normalize_(p.name || '').slice(0, 80);
  const language = String(p.language || 'id') === 'en' ? 'en' : 'id';
  if (!validEmail_(email)) throw new Error('Masukkan alamat email yang valid.');
  const sheet = sheet_('Subscribers');
  const existing = objects_('Subscribers').find(s => String(s.email).toLowerCase() === email);
  if (existing && String(existing.active).toUpperCase() === 'TRUE') return { ok:true, message:'Email ini sudah berlangganan.' };
  const token = existing ? (existing.token || randomToken_()) : randomToken_();
  if (existing) {
    patchById_('Subscribers', existing.id, { name, language, token, active:true, subscribedAt:new Date(), unsubscribedAt:'' });
  } else {
    append_('Subscribers', { id:uuid_(), email, name, language, token, active:true, subscribedAt:new Date(), unsubscribedAt:'' });
  }
  return { ok:true, message:'Terima kasih! Email ini sudah masuk daftar newsletter.' };
}

function submitContact_(p) {
  rateLimit_('contact', p.visitorId, 3, 3600);
  const name = normalize_(p.name || '').slice(0, 80);
  const email = normalize_(p.email || '').slice(0, 150);
  const subject = normalize_(p.subject || '').slice(0, 120);
  const message = normalize_(p.message || '').slice(0, 3000);
  if (name.length < 2 || !validEmail_(email) || message.length < 10) throw new Error('Lengkapi nama, email valid, dan pesan minimal 10 karakter.');
  const id = uuid_();
  append_('ContactMessages', { id, name, email, subject, message, status:'NEW', createdAt:new Date() });
  try {
    MailApp.sendEmail({ to:ADMIN_EMAIL, subject:'Pesan baru — Aryo Journal', body:'Dari: '+name+' <'+email+'>\n\n'+subject+'\n\n'+message });
  } catch (ignored) {}
  return { ok:true, message:'Pesan terkirim. Terima kasih sudah menghubungi Aryo.' };
}

/* ---------- Admin authentication and dashboard ---------- */

function adminLogin_(p) {
  const password = String(p.password || '');
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty('ADMIN_PASSWORD_SALT') || '';
  const expected = props.getProperty('ADMIN_PASSWORD_HASH') || '';
  if (!salt || !expected) throw new Error('Backend belum disiapkan. Jalankan setup() dari Apps Script.');
  const client = String(p.clientId || 'browser').slice(0, 80);
  const cache = CacheService.getScriptCache();
  const failKey = 'login-fail:' + sha256Hex_(client).slice(0, 32);
  const fails = Number(cache.get(failKey) || 0);
  const globalFails = Number(cache.get('login-fail-global') || 0);
  if (fails >= 8 || globalFails >= 30) throw new Error('Terlalu banyak percobaan. Tunggu beberapa menit sebelum mencoba lagi.');
  if (sha256Hex_(salt + ':' + password) !== expected) {
    cache.put(failKey, String(fails + 1), 900);
    cache.put('login-fail-global', String(globalFails + 1), 900);
    throw new Error('Password admin tidak cocok.');
  }
  cache.remove(failKey);
  cache.remove('login-fail-global');
  const token = randomToken_() + randomToken_();
  cache.put('admin-session:' + token, '1', ADMIN_SESSION_SECONDS);
  return { ok:true, token, expiresIn:ADMIN_SESSION_SECONDS };
}

function requireAdmin_(token) {
  const value = String(token || '');
  if (!value || !CacheService.getScriptCache().get('admin-session:' + value)) throw new Error('Sesi admin berakhir. Silakan login kembali.');
}

function adminDashboard_() {
  const articles = objects_('Articles');
  const questions = objects_('Questions');
  const comments = objects_('Comments');
  const subscribers = objects_('Subscribers');
  const messages = objects_('ContactMessages');
  return {
    ok:true,
    stats:{
      articles:articles.length,
      published:articles.filter(a => String(a.status).toUpperCase() === 'PUBLISHED').length,
      drafts:articles.filter(a => String(a.status).toUpperCase() !== 'PUBLISHED').length,
      views:articles.reduce((sum,a) => sum + Number(a.views || 0), 0),
      pendingQuestions:questions.filter(q => String(q.status).toUpperCase() === 'PENDING').length,
      pendingComments:comments.filter(c => String(c.status).toUpperCase() === 'PENDING').length,
      subscribers:subscribers.filter(s => String(s.active).toUpperCase() === 'TRUE').length,
      messages:messages.filter(m => String(m.status).toUpperCase() === 'NEW').length
    },
    recent:articles.slice().sort((a,b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()).slice(0,6).map(a => ({ id:a.id, title:a.title, status:a.status, updatedAt:iso_(a.updatedAt), views:Number(a.views || 0) }))
  };
}

function adminList_(name) {
  const data = objects_(name).sort((a,b) => new Date(b.createdAt || b.updatedAt || 0).getTime() - new Date(a.createdAt || a.updatedAt || 0).getTime());
  return { ok:true, data };
}

function saveArticle_(p) {
  return withLock_(() => {
    const now = new Date();
    const id = String(p.id || '').trim() || uuid_();
    const existing = objects_('Articles').find(a => String(a.id) === id);
    const title = normalize_(p.title || '').slice(0, 180);
    const titleEn = normalize_(p.titleEn || '').slice(0, 180);
    if (!title) throw new Error('Judul artikel wajib diisi.');
    const slug = slugify_(p.slug || title).slice(0, 120);
    const duplicate = objects_('Articles').find(a => String(a.slug) === slug && String(a.id) !== id);
    if (duplicate) throw new Error('Slug sudah dipakai artikel lain.');
    let thumbnailUrl = String(p.thumbnailUrl || (existing && existing.thumbnailUrl) || '').slice(0, 1000);
    if (p.imageData) thumbnailUrl = saveImage_(p.imageData, p.imageName || 'article-thumbnail');
    const status = String(p.status || 'DRAFT').toUpperCase() === 'PUBLISHED' ? 'PUBLISHED' : 'DRAFT';
    const article = {
      id, slug, title, titleEn,
      excerpt:normalize_(p.excerpt || '').slice(0, 400),
      excerptEn:normalize_(p.excerptEn || '').slice(0, 400),
      category:normalize_(p.category || 'Catatan').slice(0, 60),
      tags:normalize_(p.tags || '').slice(0, 250),
      thumbnailUrl,
      content:sanitizeHtml_(p.content || ''),
      contentEn:sanitizeHtml_(p.contentEn || ''),
      status,
      featured:String(p.featured) === 'true' || String(p.featured) === 'TRUE',
      createdAt:existing ? existing.createdAt : now,
      updatedAt:now,
      publishedAt:status === 'PUBLISHED' ? (existing && existing.publishedAt ? existing.publishedAt : now) : (existing ? existing.publishedAt : ''),
      views:existing ? Number(existing.views || 0) : 0,
      seoTitle:normalize_(p.seoTitle || title).slice(0, 180),
      seoDescription:normalize_(p.seoDescription || p.excerpt || '').slice(0, 260),
      newsletterSent:existing ? String(existing.newsletterSent).toUpperCase() === 'TRUE' : false,
      newsletterSentAt:existing ? existing.newsletterSentAt : ''
    };
    if (existing) updateObject_('Articles', id, article);
    else append_('Articles', article);

    let newsletter = null;
    if (status === 'PUBLISHED' && String(p.sendNewsletter) === 'true' && !article.newsletterSent) {
      newsletter = sendNewsletter_(article);
      article.newsletterSent = newsletter.complete === true;
      if (article.newsletterSent) article.newsletterSentAt = now;
      updateObject_('Articles', id, article);
    }

    let sharePage = null;
    try {
      if (status === 'PUBLISHED') {
        sharePage = publishArticleSharePage_(article);
        if (existing && existing.slug && String(existing.slug) !== slug) {
          publishLegacyShareRedirect_(String(existing.slug), slug, article);
        }
      } else if (existing && existing.slug) {
        deleteGithubFile_('share/' + safePathSegment_(existing.slug) + '/index.html');
      }
    } catch (shareError) {
      console.error('Share page publish failed', shareError);
      sharePage = { ok:false, error:publicError_(shareError), url: WORKER_PUBLIC_URL + '/share/' + slug };
    }

    return {
      ok:true,
      article:publicArticle_(article, countWhere_('ArticleLikes','articleId',id), true),
      newsletter,
      sharePage
    };
  });
}

function deleteArticle_(p) {
  const id = String(p.id || '');
  if (!id) throw new Error('ID artikel tidak valid.');
  const existing = objects_('Articles').find(a => String(a.id) === id);
  withLock_(() => {
    deleteByField_('Articles', 'id', id);
    deleteByField_('Comments', 'articleId', id);
    deleteByField_('ArticleLikes', 'articleId', id);
  });
  let sharePageRemoved = false;
  if (existing && existing.slug) {
    try { sharePageRemoved = deleteGithubFile_('share/' + safePathSegment_(existing.slug) + '/index.html'); }
    catch (error) { console.error('Could not remove old share page', error); }
  }
  return { ok:true, sharePageRemoved };
}

function replyQuestion_(p) {
  const id = String(p.id || '');
  const answer = normalize_(p.answer || '').slice(0, 3000);
  if (!id || answer.length < 2) throw new Error('Jawaban perlu diisi.');
  const question = objects_('Questions').find(q => String(q.id) === id);
  if (!question) throw new Error('Pertanyaan tidak ditemukan.');
  patchById_('Questions', id, { answer, status:'APPROVED', answeredAt:new Date() });
  let notified = false;
  if (question.email && validEmail_(question.email)) {
    try {
      MailApp.sendEmail({
        to: question.email,
        subject: 'Pertanyaanmu sudah dijawab — Aryo Journal',
        body: 'Hai ' + (question.name || 'teman'),
        htmlBody: '<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;color:#263026;line-height:1.7"><h2 style="color:#556b2f">Aryo Journal</h2><p>Hai ' + escapeHtml_(question.name || 'teman') + ', pertanyaanmu sudah mendapat balasan.</p><blockquote style="padding:12px 16px;background:#edf2e9;border-left:3px solid #6b7d3b">' + escapeHtml_(answer).replace(/\n/g,'<br>') + '</blockquote><p>Terima kasih sudah berbagi cerita.</p><p><a href="' + escapeHtml_(SITE_URL.replace(/\/$/, '') + '/askaryo/') + '">Lihat halaman Tanya Aryo</a></p></div>'
      });
      notified = true;
    } catch (ignored) {}
  }
  return { ok:true, notified };
}

function setQuestionStatus_(p) {
  const id = String(p.id || '');
  const status = String(p.status || '').toUpperCase();
  if (!['PENDING','APPROVED','REJECTED'].includes(status)) throw new Error('Status tidak valid.');
  patchById_('Questions', id, { status });
  return { ok:true };
}

function moderateComment_(p) {
  const id = String(p.id || '');
  const status = String(p.status || '').toUpperCase();
  if (!['PENDING','APPROVED','REJECTED'].includes(status)) throw new Error('Status tidak valid.');
  patchById_('Comments', id, { status });
  return { ok:true };
}

function deleteRecord_(sheetName, id) {
  deleteByField_(sheetName, 'id', String(id || ''));
  return { ok:true };
}

/* ---------- Newsletter ---------- */

function sendNewsletter_(article) {
  const active = objects_('Subscribers').filter(s => String(s.active).toUpperCase() === 'TRUE');
  const delivered = new Set(objects_('NewsletterDeliveries')
    .filter(row => String(row.articleId) === String(article.id))
    .map(row => String(row.subscriberId)));
  const pending = active.filter(sub => !delivered.has(String(sub.id)));
  const quota = MailApp.getRemainingDailyQuota();
  const batch = pending.slice(0, Math.min(pending.length, quota, 100));
  const site = SITE_URL;
  let sent = 0;
  let failed = 0;

  batch.forEach(sub => {
    const title = sub.language === 'en' && article.titleEn ? article.titleEn : article.title;
    const excerpt = sub.language === 'en' && article.excerptEn ? article.excerptEn : article.excerpt;
    const url = site.replace(/\/$/, '') + '/detail?slug=' + encodeURIComponent(article.slug);
    const unsubscribe = ScriptApp.getService().getUrl() + '?action=unsubscribe&token=' + encodeURIComponent(sub.token);
    const html = '<div style="font-family:Arial,sans-serif;max-width:620px;margin:auto;color:#263026;line-height:1.7">' +
      '<p style="color:#63734d;font-weight:bold">ARYO JOURNAL</p><h1 style="font-size:25px">' + escapeHtml_(title) + '</h1>' +
      '<p>' + escapeHtml_(excerpt) + '</p><p><a href="' + escapeHtml_(url) + '" style="display:inline-block;background:#556b2f;color:white;padding:12px 18px;text-decoration:none;border-radius:5px">Baca artikel</a></p>' +
      '<hr><small>Anda menerima email ini karena berlangganan Aryo Journal. <a href="' + escapeHtml_(unsubscribe) + '">Berhenti berlangganan</a>.</small></div>';
    try {
      MailApp.sendEmail({ to:sub.email, subject:'Tulisan terbaru: ' + title, htmlBody:html, body:title + '\n\n' + excerpt + '\n\n' + url });
      append_('NewsletterDeliveries', { id:uuid_(), articleId:article.id, subscriberId:sub.id, email:sub.email, sentAt:new Date() });
      sent++;
    } catch (error) {
      failed++;
    }
  });
  const remaining = pending.length - sent;
  return {
    sent,
    eligible:active.length,
    alreadySent:active.length - pending.length,
    pending:remaining,
    failed,
    complete:remaining === 0,
    quotaRemaining:Math.max(0, quota - sent),
    capped:pending.length > batch.length
  };
}

function unsubscribePage_(token) {
  const sub = objects_('Subscribers').find(s => String(s.token) === token);
  if (sub) patchById_('Subscribers', sub.id, { active:false, unsubscribedAt:new Date() });
  const message = sub ? 'Alamat email berhasil dikeluarkan dari daftar newsletter.' : 'Tautan berhenti berlangganan tidak valid atau sudah digunakan.';
  return HtmlService.createHtmlOutput('<!doctype html><html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Aryo Journal</title><body style="font-family:Arial,sans-serif;background:#f5f7f3;color:#2f3a2e;padding:48px 20px"><main style="max-width:560px;margin:10vh auto;background:white;border:1px solid #e1e6dc;border-radius:12px;padding:32px"><h1>Aryo Journal</h1><p>' + escapeHtml_(message) + '</p></main></body></html>');
}

/* ---------- Aryo Journal visual feed / gallery ---------- */

/** Public feed: only PUBLISHED photos are exposed. */
function listPublicGallery_(p) {
  const limit = Math.min(50, Math.max(1, parseInt(p.limit || '18', 10) || 18));
  const visitorId = String(p.visitorId || '').slice(0, 100);
  const requestedId = String(p.id || '').trim();
  const items = objects_('InstagramGallery')
    .filter(item => String(item.status || '').toUpperCase() === 'PUBLISHED' && (!requestedId || String(item.id) === requestedId))
    .sort((a, b) => {
      const orderDiff = Number(a.sortOrder || 0) - Number(b.sortOrder || 0);
      if (orderDiff !== 0) return orderDiff;
      return new Date(b.createdAt || 0).getTime() - new Date(a.createdAt || 0).getTime();
    })
    .slice(0, limit);
  const likeMap = countMap_('GalleryLikes', 'galleryId');
  const liked = {};
  if (visitorId) {
    objects_('GalleryLikes').forEach(row => {
      if (String(row.visitorId) === visitorId) liked[String(row.galleryId)] = true;
    });
  }
  const commentCounts = {};
  objects_('Comments').forEach(c => {
    if (String(c.targetType || 'ARTICLE').toUpperCase() === 'GALLERY' && String(c.status).toUpperCase() === 'APPROVED') {
      const key = String(c.galleryId || '');
      if (key) commentCounts[key] = (commentCounts[key] || 0) + 1;
    }
  });
  return {
    ok:true,
    data:items.map(item => ({
      id:String(item.id || ''),
      imageUrl:String(item.imageUrl || ''),
      images:parseGalleryImages_(item),
      imageCount:parseGalleryImages_(item).length,
      caption:String(item.caption || ''),
      altText:String(item.altText || 'Foto Aryo Journal'),
      sortOrder:Number(item.sortOrder || 0),
      status:String(item.status || 'PUBLISHED'),
      likes:Number(likeMap[item.id] || 0),
      liked:!!liked[String(item.id)],
      comments:Number(commentCounts[String(item.id)] || 0),
      shareUrl:WORKER_PUBLIC_URL + '/feed/' + encodeURIComponent(String(item.id)),
      createdAt:iso_(item.createdAt)
    }))
  };
}

/** Compatibility wrapper for older frontend requests. */
function listPublicInstagramGallery_(p) { return listPublicGallery_(p); }


function adminGalleryList_() {
  const likes = countMap_('GalleryLikes', 'galleryId');
  const data = objects_('InstagramGallery')
    .sort((a, b) => Number(a.sortOrder || 0) - Number(b.sortOrder || 0) ||
      new Date(b.createdAt || b.updatedAt || 0).getTime() - new Date(a.createdAt || a.updatedAt || 0).getTime())
    .map(item => Object.assign({}, item, { images:parseGalleryImages_(item), imageCount:parseGalleryImages_(item).length, likes:Number(likes[String(item.id)] || 0) }));
  return { ok:true, data };
}

function parseGalleryImages_(item) {
  let images = [];
  try {
    const raw = String(item && item.imageUrls || '').trim();
    if (raw) images = JSON.parse(raw);
  } catch (error) { images = []; }
  if (!Array.isArray(images)) images = [];
  images = images.map(value => String(value || '').trim()).filter(value => /^https:\/\/(?:drive\.google\.com|lh3\.googleusercontent\.com)\//i.test(value));
  if (!images.length && item && item.imageUrl) images = [String(item.imageUrl)];
  return images.slice(0, 50);
}

function saveGallery_(p) {
  return withLock_(() => {
    const now = new Date();
    const id = String(p.id || '').trim() || uuid_();
    const existing = objects_('InstagramGallery').find(item => String(item.id) === id);
    let imageUrls = existing ? parseGalleryImages_(existing) : [];
    if (Array.isArray(p.images) && p.images.length) {
      if (p.images.length > 50) throw new Error('Satu feed maksimal 50 foto.');
      const incoming = p.images.map((value, index) => {
        if (!value || typeof value !== 'string' || !/^data:image\/(?:jpeg|png|webp);base64,/i.test(value)) throw new Error('Format foto ke-' + (index + 1) + ' tidak valid.');
        return saveImage_(value, 'aryo-journal-feed-' + id + '-' + (index + 1));
      });
      imageUrls = p.replaceImages === false ? imageUrls.concat(incoming).slice(0, 50) : incoming;
    }
    if (!imageUrls.length && p.imageData) imageUrls = [saveImage_(p.imageData, p.imageName || 'aryo-journal-feed')];
    if (!imageUrls.length && p.imageUrl) imageUrls = [String(p.imageUrl)];
    if (!imageUrls.length) throw new Error('Pilih minimal satu foto untuk feed.');
    if (imageUrls.length > 50) throw new Error('Satu feed maksimal 50 foto.');
    imageUrls.forEach((url, index) => {
      if (!/^https:\/\/(?:drive\.google\.com|lh3\.googleusercontent\.com)\//i.test(url)) throw new Error('URL foto ke-' + (index + 1) + ' tidak valid.');
    });
    const statusValue = String(p.status || 'PUBLISHED').toUpperCase();
    const status = statusValue === 'HIDDEN' ? 'HIDDEN' : 'PUBLISHED';
    const orderRaw = Number(p.sortOrder);
    const sortOrder = Number.isFinite(orderRaw) ? Math.max(0, Math.min(9999, Math.trunc(orderRaw))) : 0;
    const item = {
      id,
      imageUrl:imageUrls[0],
      imageUrls:JSON.stringify(imageUrls),
      permalink:'',
      caption:normalize_(p.caption || '').slice(0, 1200),
      altText:normalize_(p.altText || 'Foto Aryo Journal').slice(0, 180),
      sortOrder,
      status,
      createdAt:existing ? existing.createdAt : now,
      updatedAt:now
    };
    if (existing) updateObject_('InstagramGallery', id, item);
    else append_('InstagramGallery', item);
    const sharePage = { ok:true, url:WORKER_PUBLIC_URL + '/feed/' + encodeURIComponent(id) };
    return { ok:true, item:Object.assign({}, item, { images:imageUrls, imageCount:imageUrls.length }), sharePage };
  });
}
function saveInstagramGallery_(p) { return saveGallery_(p); }

function deleteGallery_(id) {
  const value = String(id || '');
  if (!value) throw new Error('ID foto tidak valid.');
  deleteByField_('InstagramGallery', 'id', value);
  deleteByField_('GalleryLikes', 'galleryId', value);
  deleteByField_('Comments', 'galleryId', value);
  return { ok:true };
}

function toggleGalleryLike_(p) {
  const galleryId = String(p.galleryId || '');
  const visitorId = String(p.visitorId || '').slice(0, 100);
  if (!galleryId || !visitorId) throw new Error('Identitas suka tidak valid.');
  const item = objects_('InstagramGallery').find(x => String(x.id) === galleryId && String(x.status).toUpperCase() === 'PUBLISHED');
  if (!item) throw new Error('Foto tidak ditemukan.');
  return withLock_(() => {
    const sheet = sheet_('GalleryLikes');
    const rows = sheet.getDataRange().getValues();
    const headers = rows[0].map(String);
    const idCol = headers.indexOf('galleryId');
    const visitorCol = headers.indexOf('visitorId');
    let existingRow = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][idCol]) === galleryId && String(rows[i][visitorCol]) === visitorId) {
        existingRow = i + 1;
        break;
      }
    }
    if (existingRow > 0) sheet.deleteRow(existingRow);
    else append_('GalleryLikes', { id:uuid_(), galleryId, visitorId, createdAt:new Date() });
    return { ok:true, liked:existingRow < 0, count:countWhere_('GalleryLikes', 'galleryId', galleryId) };
  });
}

function addGalleryComment_(p) {
  rateLimit_('gallery-comment', p.visitorId, 5, 3600);
  const galleryId = String(p.galleryId || '');
  const name = normalize_(p.name || 'Pembaca').slice(0, 60) || 'Pembaca';
  const email = normalize_(p.email || '').slice(0, 150);
  const content = normalize_(p.content || '').slice(0, 1200);
  if (!galleryId || content.length < 3) throw new Error('Komentar minimal 3 karakter.');
  if (email && !validEmail_(email)) throw new Error('Format email tidak valid.');
  const item = objects_('InstagramGallery').find(x => String(x.id) === galleryId && String(x.status).toUpperCase() === 'PUBLISHED');
  if (!item) throw new Error('Foto tidak tersedia.');
  append_('Comments', {
    id:uuid_(), articleId:'', name, email, content, status:'PENDING',
    createdAt:new Date(), targetType:'GALLERY', galleryId
  });
  return { ok:true, message:'Komentar terkirim dan menunggu moderasi.' };
}

/* ---------- GitHub Pages: static Open Graph pages ---------- */

/**
 * Run once to configure the repository target. Add GITHUB_TOKEN separately
 * in Apps Script > Project Settings > Script Properties.
 */
function configureGitHubSharePublisher() {
  const props = PropertiesService.getScriptProperties();
  props.setProperties({
    SITE_URL: 'https://aryojournal.vercel.app',
    GITHUB_OWNER: 'aryojournal',
    GITHUB_REPO: 'aryojournal.github.io',
    GITHUB_BRANCH: 'main'
  }, false);
  return {
    ok:true,
    siteUrl:SITE_URL,
    repository:'aryojournal/aryojournal.github.io',
    branch:'main',
    tokenConfigured:!!props.getProperty('GITHUB_TOKEN')
  };
}

/** Verify token access and the configured GitHub Pages repository/branch. */
function testGitHubSharePublisher() {
  const config = githubConfig_();
  const url = 'https://api.github.com/repos/' + encodeURIComponent(config.owner) + '/' + encodeURIComponent(config.repo);
  const response = UrlFetchApp.fetch(url, {
    method:'get', headers:githubHeaders_(config), muteHttpExceptions:true
  });
  const status = response.getResponseCode();
  if (status !== 200) {
    throw new Error('Akses repository GitHub gagal (' + status + '): ' + response.getContentText().slice(0, 400));
  }
  const repo = JSON.parse(response.getContentText() || '{}');
  if (repo.private) throw new Error('Repository GitHub harus public agar GitHub Pages dapat dibaca publik.');
  if (repo.default_branch && String(repo.default_branch) !== config.branch) {
    return {
      ok:true,
      warning:'Branch konfigurasi berbeda dari default branch repository.',
      repository:repo.full_name,
      configuredBranch:config.branch,
      defaultBranch:repo.default_branch,
      message:'Pastikan GitHub Pages menerbitkan branch yang sama dengan GITHUB_BRANCH.'
    };
  }
  return {
    ok:true,
    repository:repo.full_name,
    branch:config.branch,
    public:!repo.private,
    message:'Token dan repository GitHub berhasil diverifikasi.'
  };
}

function githubConfig_() {
  const props = PropertiesService.getScriptProperties();
  const config = {
    token:String(props.getProperty('GITHUB_TOKEN') || '').trim(),
    owner:String(props.getProperty('GITHUB_OWNER') || 'aryojournal').trim(),
    repo:String(props.getProperty('GITHUB_REPO') || 'aryojournal.github.io').trim(),
    branch:String(props.getProperty('GITHUB_BRANCH') || 'main').trim()
  };
  if (!config.token) throw new Error('GITHUB_TOKEN belum diatur pada Apps Script > Project Settings > Script Properties.');
  if (!/^[A-Za-z0-9_.-]+$/.test(config.owner) || !/^[A-Za-z0-9_.-]+$/.test(config.repo) || !/^[A-Za-z0-9_.-]+$/.test(config.branch)) {
    throw new Error('Konfigurasi repository GitHub tidak valid.');
  }
  return config;
}

function githubApiUrl_(path, config) {
  const safePath = String(path || '').split('/').map(encodeURIComponent).join('/');
  return 'https://api.github.com/repos/' + encodeURIComponent(config.owner) + '/' + encodeURIComponent(config.repo) + '/contents/' + safePath;
}

function githubHeaders_(config) {
  return {
    Authorization:'Bearer ' + config.token,
    Accept:'application/vnd.github+json',
    'X-GitHub-Api-Version':'2022-11-28',
    'User-Agent':'AryoJournal-GitHubPagesPublisher'
  };
}

function githubGetFileSha_(path, config) {
  const response = UrlFetchApp.fetch(githubApiUrl_(path, config) + '?ref=' + encodeURIComponent(config.branch), {
    method:'get', headers:githubHeaders_(config), muteHttpExceptions:true
  });
  const status = response.getResponseCode();
  if (status === 404) return '';
  if (status !== 200) throw new Error('GitHub GET gagal (' + status + '): ' + response.getContentText().slice(0, 300));
  const data = JSON.parse(response.getContentText() || '{}');
  return String(data.sha || '');
}

function putGithubHtmlFile_(path, html, message) {
  const config = githubConfig_();
  const url = githubApiUrl_(path, config);
  const sha = githubGetFileSha_(path, config);
  const content = Utilities.base64Encode(Utilities.newBlob(String(html), 'text/html').getBytes());
  const payload = {
    message:message || 'Publish Aryo Journal share metadata',
    content,
    branch:config.branch
  };
  if (sha) payload.sha = sha;
  const response = UrlFetchApp.fetch(url, {
    method:'put', contentType:'application/json', headers:githubHeaders_(config),
    payload:JSON.stringify(payload), muteHttpExceptions:true
  });
  const status = response.getResponseCode();
  if (status !== 200 && status !== 201) {
    throw new Error('GitHub PUT gagal (' + status + '): ' + response.getContentText().slice(0, 500));
  }
  const result = JSON.parse(response.getContentText() || '{}');
  return { ok:true, created:status === 201, sha:(result.content && result.content.sha) || '' };
}

function deleteGithubFile_(path) {
  const config = githubConfig_();
  const sha = githubGetFileSha_(path, config);
  if (!sha) return false;
  const response = UrlFetchApp.fetch(githubApiUrl_(path, config), {
    method:'delete', contentType:'application/json', headers:githubHeaders_(config),
    payload:JSON.stringify({ message:'Remove unpublished Aryo Journal share page', sha, branch:config.branch }),
    muteHttpExceptions:true
  });
  const status = response.getResponseCode();
  if (status !== 200) throw new Error('GitHub DELETE gagal (' + status + '): ' + response.getContentText().slice(0, 400));
  return true;
}

function safePathSegment_(value) {
  const segment = String(value || '').trim();
  if (!/^[A-Za-z0-9_-]{1,140}$/.test(segment)) throw new Error('Slug atau ID untuk path share tidak valid.');
  return segment;
}

/**
 * Copy a small public preview image from Drive into the Pages repository.
 * The original upload remains in Drive; this stable public copy is used only
 * by Open Graph/Twitter crawlers so they do not depend on Drive redirects.
 */
function publishShareImageToGithub_(sourceUrl) {
  const raw = String(sourceUrl || '').trim();
  if (!raw) return SITE_URL + '/assets/images/og-default.jpg';
  const idMatch = raw.match(/[?&]id=([A-Za-z0-9_-]{10,200})/i) ||
    raw.match(/\/media\/drive\/([A-Za-z0-9_-]{10,200})(?:[/?#]|$)/i) ||
    raw.match(/\/(?:file\/d|d)\/([A-Za-z0-9_-]{10,200})/i);
  if (!idMatch) return publicOgImageUrl_(raw);

  try {
    const driveFile = DriveApp.getFileById(idMatch[1]);
    const blob = driveFile.getBlob();
    const bytes = blob.getBytes();
    if (!bytes.length || bytes.length > 3 * 1024 * 1024) {
      console.warn('OG image copy skipped: file is empty or over 3 MB.', idMatch[1]);
      return publicOgImageUrl_(raw);
    }

    const mime = String(blob.getContentType() || driveFile.getMimeType() || '').toLowerCase();
    const extByMime = {
      'image/jpeg':'jpg',
      'image/png':'png',
      'image/webp':'webp',
      'image/gif':'gif',
      'image/avif':'avif'
    };
    const extension = extByMime[mime];
    if (!extension) {
      console.warn('OG image copy skipped: unsupported MIME type.', mime);
      return publicOgImageUrl_(raw);
    }

    const path = 'assets/og/media/' + safePathSegment_(idMatch[1]) + '.' + extension;
    const config = githubConfig_();
    const existingSha = githubGetFileSha_(path, config);
    if (!existingSha) {
      const payload = {
        message:'Add Aryo Journal social preview image',
        content:Utilities.base64Encode(bytes),
        branch:config.branch
      };
      const response = UrlFetchApp.fetch(githubApiUrl_(path, config), {
        method:'put', contentType:'application/json', headers:githubHeaders_(config),
        payload:JSON.stringify(payload), muteHttpExceptions:true
      });
      const status = response.getResponseCode();
      if (status !== 200 && status !== 201) {
        throw new Error('GitHub OG image upload failed (' + status + '): ' + response.getContentText().slice(0, 350));
      }
    }
    return SITE_URL + '/' + path;
  } catch (error) {
    console.error('Could not publish OG image to GitHub Pages; using Drive URL.', error);
    return publicOgImageUrl_(raw);
  }
}

function publicOgImageUrl_(value) {
  const raw = String(value || '').trim();
  if (!raw) return SITE_URL + '/assets/images/og-default.jpg';
  if (!/^https:\/\//i.test(raw)) return SITE_URL + '/assets/images/og-default.jpg';
  const hostMatch = raw.match(/^https:\/\/([^/]+)/i);
  const host = hostMatch ? hostMatch[1].toLowerCase() : '';
  if (/\.workers\.dev$/i.test(host) && /\/media\/drive\//i.test(raw)) {
    // Do not leak an internal Worker hostname into public Open Graph metadata.
    return SITE_URL + '/assets/images/og-default.jpg';
  }
  if (host === 'drive.google.com' || host === 'www.drive.google.com') {
    const idMatch = raw.match(/[?&]id=([A-Za-z0-9_-]{10,200})/i) ||
    raw.match(/\/media\/drive\/([A-Za-z0-9_-]{10,200})(?:[/?#]|$)/i) ||
    raw.match(/\/(?:file\/d|d)\/([A-Za-z0-9_-]{10,200})/i);
    if (idMatch) return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(idMatch[1]) + '&sz=w1600';
  }
  return raw;
}

function buildShareHtml_(config) {
  const title = String(config.title || 'Aryo Journal');
  const description = String(config.description || 'Catatan tentang manusia, karya, dan kehidupan.');
  const image = publicOgImageUrl_(config.imageUrl);
  const imageType = /\.png(?:[?#]|$)/i.test(image) ? 'image/png'
    : /\.webp(?:[?#]|$)/i.test(image) ? 'image/webp'
    : /\.gif(?:[?#]|$)/i.test(image) ? 'image/gif'
    : /\.avif(?:[?#]|$)/i.test(image) ? 'image/avif'
    : 'image/jpeg';
  const canonical = String(config.canonical || SITE_URL + '/');
  const destination = String(config.destination || SITE_URL + '/');
  const siteName = 'Aryo Journal';
  const type = config.type === 'website' ? 'website' : 'article';
  const published = config.publishedAt ? iso_(config.publishedAt) : '';
  return '<!doctype html>\n' +
    '<html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>' + escapeHtml_(title) + ' — ' + siteName + '</title>' +
    '<meta name="description" content="' + escapeHtml_(description) + '">' +
    '<meta name="robots" content="index,follow,max-image-preview:large">' +
    '<link rel="canonical" href="' + escapeAttr_(canonical) + '">' +
    '<link rel="icon" type="image/png" href="' + SITE_URL + '/assets/images/icon.png">' +
    '<meta property="og:type" content="' + type + '"><meta property="og:site_name" content="' + siteName + '"><meta property="og:locale" content="id_ID">' +
    '<meta property="og:title" content="' + escapeHtml_(title) + '"><meta property="og:description" content="' + escapeHtml_(description) + '">' +
    '<meta property="og:image" content="' + escapeAttr_(image) + '"><meta property="og:image:secure_url" content="' + escapeAttr_(image) + '"><meta property="og:image:type" content="' + imageType + '"><meta property="og:image:alt" content="' + escapeHtml_(title) + '"><meta property="og:url" content="' + escapeAttr_(canonical) + '">' +
    (published ? '<meta property="article:published_time" content="' + escapeAttr_(published) + '">' : '') +
    '<meta name="twitter:card" content="summary_large_image"><meta name="twitter:title" content="' + escapeHtml_(title) + '"><meta name="twitter:description" content="' + escapeHtml_(description) + '"><meta name="twitter:image" content="' + escapeAttr_(image) + '"><meta name="twitter:image:alt" content="' + escapeHtml_(title) + '">' +
    '</head><body style="margin:0;padding:48px 20px;background:#f5f7f3;color:#263026;font-family:Arial,sans-serif;line-height:1.7">' +
    '<main style="max-width:700px;margin:8vh auto;padding:30px;background:#fff;border:1px solid #e1e6dc;border-radius:14px">' +
    '<img src="' + SITE_URL + '/assets/images/brand-logo.png" alt="Aryo Journal" style="width:170px;max-height:55px;object-fit:contain;object-position:left;margin-bottom:18px">' +
    '<h1 style="font-size:26px;line-height:1.3;margin:0 0 10px">' + escapeHtml_(title) + '</h1>' +
    '<p style="color:#63705e;margin:0 0 22px">' + escapeHtml_(description) + '</p>' +
    '<a href="' + escapeAttr_(destination) + '" style="display:inline-block;padding:11px 18px;background:#556b2f;color:#fff;text-decoration:none;border-radius:6px;font-weight:bold">Baca di Aryo Journal</a>' +
    '</main><script>(function(){var target=' + JSON.stringify(destination) + ';if(window.location.href!==target){window.location.replace(target);}})();</script>' +
    '</body></html>';
}

function publishArticleSharePage_(article) {
  const slug = safePathSegment_(article.slug);
  const canonical = WORKER_PUBLIC_URL + '/share/' + encodeURIComponent(slug);
  return { ok:true, url:canonical, destination:SITE_URL + '/detail?slug=' + encodeURIComponent(slug), mode:'worker-open-graph' };
}

function publishLegacyShareRedirect_(oldSlug, newSlug, article) {
  return { ok:true, url:WORKER_PUBLIC_URL + '/share/' + encodeURIComponent(safePathSegment_(newSlug)), mode:'worker-open-graph' };
}

function publishGallerySharePage_(item) {
  const url = WORKER_PUBLIC_URL + '/feed/' + encodeURIComponent(safePathSegment_(item.id));
  return { ok:true, url, destination:SITE_URL + '/feed?id=' + encodeURIComponent(String(item.id)), mode:'worker-open-graph' };
}

/** Publish share metadata for all existing published articles and feed photos once. */
function syncAllPublishedSharePages() {
  const articles = objects_('Articles').filter(a => String(a.status).toUpperCase() === 'PUBLISHED');
  const gallery = objects_('InstagramGallery').filter(item => String(item.status).toUpperCase() === 'PUBLISHED');
  const results = [];
  articles.forEach(article => {
    try { results.push({ type:'article', id:article.id, slug:article.slug, ok:true, url:publishArticleSharePage_(article).url }); }
    catch (error) { results.push({ type:'article', id:article.id, slug:article.slug, ok:false, error:publicError_(error) }); }
  });
  gallery.forEach(item => { results.push({ type:'gallery', id:item.id, ok:true, url:WORKER_PUBLIC_URL + '/feed/' + encodeURIComponent(String(item.id)) }); });
  const published = results.filter(item => item.ok).length;
  return {
    ok:results.every(item => item.ok),
    total:results.length,
    published,
    failed:results.length - published,
    articles:articles.length,
    gallery:gallery.length,
    results
  };
}

/* ---------- Drive uploads ---------- */

function saveImage_(dataUrl, fileName) {
  const match = String(dataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/);
  if (!match) throw new Error('Thumbnail harus berupa JPG, PNG, atau WebP.');
  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length > MAX_IMAGE_BYTES) throw new Error('Ukuran thumbnail maksimal 2 MB.');
  const ext = match[1].split('/')[1].replace('jpeg','jpg');
  const blob = Utilities.newBlob(bytes, match[1], slugify_(fileName || 'thumbnail') + '.' + ext);
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('UPLOAD_FOLDER_ID');
  let folder;
  try { folder = folderId ? DriveApp.getFolderById(folderId) : null; } catch (ignored) { folder = null; }
  if (!folder) {
    folder = DriveApp.createFolder(UPLOAD_FOLDER_NAME);
    props.setProperty('UPLOAD_FOLDER_ID', folder.getId());
  }
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id='
  + encodeURIComponent(file.getId())
  + '&sz=w1600';
}

/* ---------- Sheet helpers ---------- */

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Spreadsheet belum terhubung. Jalankan setup() terlebih dahulu.');
  return SpreadsheetApp.openById(id);
}
function sheet_(name) {
  const sheet = ss_().getSheetByName(name);
  if (!sheet) throw new Error('Sheet ' + name + ' belum tersedia. Jalankan setup().');
  return sheet;
}
function objects_(name) {
  const values = sheet_(name).getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(String);
  return values.slice(1).filter(row => row.some(v => v !== '' && v !== null)).map(row => {
    const out = {};
    headers.forEach((h,i) => out[h] = row[i] instanceof Date ? row[i] : row[i]);
    return out;
  });
}
function append_(name, obj) {
  const sheet = sheet_(name);
  const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
  sheet.appendRow(headers.map(h => obj[h] !== undefined ? obj[h] : ''));
}
function updateObject_(name, id, obj) {
  const sheet = sheet_(name);
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(String);
  const idCol = headers.indexOf('id');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(id)) {
      sheet.getRange(i+1,1,1,headers.length).setValues([headers.map(h => obj[h] !== undefined ? obj[h] : data[i][headers.indexOf(h)])]);
      return true;
    }
  }
  throw new Error('Data tidak ditemukan.');
}
function patchById_(name, id, patch) {
  const sheet = sheet_(name);
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(String);
  const idCol = headers.indexOf('id');
  for (let i=1;i<data.length;i++) {
    if (String(data[i][idCol]) === String(id)) {
      const row = data[i].slice();
      Object.keys(patch).forEach(k => { const col = headers.indexOf(k); if (col >= 0) row[col] = patch[k]; });
      sheet.getRange(i+1,1,1,headers.length).setValues([row]);
      return true;
    }
  }
  throw new Error('Data tidak ditemukan.');
}
function deleteByField_(name, field, value) {
  const sheet = sheet_(name);
  const data = sheet.getDataRange().getValues();
  if (!data.length) return;
  const col = data[0].map(String).indexOf(field);
  for (let i=data.length-1;i>=1;i--) if (String(data[i][col]) === String(value)) sheet.deleteRow(i+1);
}
function countWhere_(name, field, value) {
  return objects_(name).filter(r => String(r[field]) === String(value)).length;
}
function countMap_(name, field) {
  const map = {};
  objects_(name).forEach(r => { const key = String(r[field] || ''); if (key) map[key] = (map[key] || 0) + 1; });
  return map;
}

/* ---------- Security and sanitation ---------- */

function rateLimit_(action, key, max, seconds) {
  const client = String(key || 'anonymous').slice(0, 100);
  const cache = CacheService.getScriptCache();
  const cacheKey = 'rate:' + action + ':' + sha256Hex_(client).slice(0, 36);
  const count = Number(cache.get(cacheKey) || 0);
  if (count >= max) throw new Error('Terlalu banyak permintaan. Coba lagi beberapa saat.');
  cache.put(cacheKey, String(count + 1), seconds);
}
function sanitizeHtml_(input) {
  let html = String(input || '');
  html = html.replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(script|style|iframe|object|embed|form|input|button|textarea|svg|math)[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<(script|style|iframe|object|embed|form|input|button|textarea|svg|math)\b[^>]*\/?>/gi, '');
  const allowed = ['p','br','strong','b','em','i','u','s','h2','h3','h4','ul','ol','li','blockquote','a','img','hr','pre','code'];
  html = html.replace(/<\/?([a-z0-9]+)\b([^>]*)>/gi, (whole, rawTag, attrs) => {
    const tag = rawTag.toLowerCase();
    if (allowed.indexOf(tag) < 0) return '';
    if (whole.indexOf('</') === 0) return ['br','img','hr'].includes(tag) ? '' : '</' + tag + '>';
    if (tag === 'a') {
      const href = (attrs.match(/href\s*=\s*["']([^"']+)["']/i) || [,''])[1];
      if (!/^(https:\/\/|mailto:|tel:)/i.test(href)) return '<a>';
      return '<a href="' + escapeAttr_(href) + '" target="_blank" rel="noopener noreferrer">';
    }
    if (tag === 'img') {
      const src = (attrs.match(/src\s*=\s*["']([^"']+)["']/i) || [,''])[1];
      const alt = (attrs.match(/alt\s*=\s*["']([^"']*)["']/i) || [,''])[1];
      if (!/^https:\/\//i.test(src)) return '';
      return '<img src="' + escapeAttr_(src) + '" alt="' + escapeAttr_(alt) + '" loading="lazy">';
    }
    return '<' + tag + '>';
  });
  return html.slice(0, 100000);
}
function normalize_(value) { return String(value == null ? '' : value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim(); }
function validEmail_(email) { return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(email || '')); }
function slugify_(value) {
  return String(value || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'') || 'artikel-' + Date.now();
}
function escapeHtml_(value) { return String(value == null ? '' : value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
function escapeAttr_(value) { return escapeHtml_(value).replace(/`/g,'&#96;'); }
function sha256Hex_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function randomToken_() { return Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'').slice(0,8); }
function uuid_() { return Utilities.getUuid(); }
function iso_(value) { if (!value) return ''; const d = value instanceof Date ? value : new Date(value); return isNaN(d.getTime()) ? String(value) : d.toISOString(); }
function jsonOutput_(value) { return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON); }
function publicError_(err) { return String(err && err.message ? err.message : err || 'Terjadi kesalahan.').slice(0, 300); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}


/**
 * ARYO JOURNAL
 * Migrasi URL thumbnail Google Drive lama.
 *
 * Mengubah:
 * drive.google.com/uc?export=view&id=FILE_ID
 *
 * Menjadi:
 * drive.google.com/thumbnail?id=FILE_ID&sz=w1600
 *
 * Tidak menghapus artikel maupun gambar.
 */
function migrateDriveThumbnailUrls() {
  const sheet = sheet_('Articles');
  const values = sheet.getDataRange().getValues();

  if (values.length < 2) {
    Logger.log('Belum ada artikel untuk dimigrasikan.');
    return { ok: true, updated: 0 };
  }

  const headers = values[0].map(String);
  const thumbnailCol = headers.indexOf('thumbnailUrl');

  if (thumbnailCol === -1) {
    throw new Error('Kolom thumbnailUrl tidak ditemukan.');
  }

  let updated = 0;
  let skipped = 0;

  for (let i = 1; i < values.length; i++) {
    const oldUrl = String(values[i][thumbnailCol] || '').trim();

    if (!oldUrl || !/drive\.google\.com/i.test(oldUrl)) {
      skipped++;
      continue;
    }

    let match =
      oldUrl.match(/[?&]id=([^&]+)/) ||
      oldUrl.match(/\/file\/d\/([^/]+)/) ||
      oldUrl.match(/\/d\/([^/]+)/);

    if (!match || !match[1]) {
      skipped++;
      continue;
    }

    const fileId = decodeURIComponent(match[1]);

    const newUrl =
      'https://drive.google.com/thumbnail?id=' +
      encodeURIComponent(fileId) +
      '&sz=w1600';

    if (oldUrl === newUrl) {
      skipped++;
      continue;
    }

    sheet
      .getRange(i + 1, thumbnailCol + 1)
      .setValue(newUrl);

    updated++;
  }

  const result = {
    ok: true,
    updated: updated,
    skipped: skipped
  };

  Logger.log(JSON.stringify(result));

  return result;
}
