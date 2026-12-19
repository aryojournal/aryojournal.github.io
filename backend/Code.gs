/**
 * ARYO JOURNAL — Google Apps Script backend
 * Bound to one Google Spreadsheet. Deploy as Web App:
 * Execute as: Me | Who has access: Anyone
 */

const SETUP_ADMIN_PASSWORD = 'GANTI_DENGAN_PASSWORD_KUAT_MINIMAL_16_KARAKTER';
const ADMIN_EMAIL = 'aryoyulioo@gmail.com';
const SITE_URL = 'https://GANTI-DENGAN-DOMAIN-ARYO-JOURNAL';
const UPLOAD_FOLDER_NAME = 'Aryo Journal — Article Media';
const ADMIN_SESSION_SECONDS = 21600; // 6 hours
const VIEW_DEDUPE_SECONDS = 1800;    // 30 minutes
const MAX_IMAGE_BYTES = 2 * 1024 * 1024;

const SHEETS = {
  Articles: ['id','slug','title','titleEn','excerpt','excerptEn','category','tags','thumbnailUrl','content','contentEn','status','featured','createdAt','updatedAt','publishedAt','views','seoTitle','seoDescription','newsletterSent','newsletterSentAt'],
  Comments: ['id','articleId','name','email','content','status','createdAt'],
  ArticleLikes: ['id','articleId','visitorId','createdAt'],
  Subscribers: ['id','email','name','language','token','active','subscribedAt','unsubscribedAt'],
  NewsletterDeliveries: ['id','articleId','subscriberId','email','sentAt'],
  Questions: ['id','name','email','question','status','answer','createdAt','answeredAt'],
  QuestionLikes: ['id','questionId','visitorId','createdAt'],
  ContactMessages: ['id','name','email','subject','message','status','createdAt']
};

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
    case 'ping': return { ok: true, service: 'Aryo Journal API', version: '1.0.0' };
    case 'articles': return listArticles_(p);
    case 'detail': return getArticleDetail_(p);
    case 'questions': return listPublicQuestions_(p);
    case 'comments': return listPublicComments_(p);
    default: return { ok: false, error: 'Aksi GET tidak dikenal.' };
  }
}

function routePost_(action, p) {
  switch (action) {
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
    default: return { ok: false, error: 'Aksi POST tidak dikenal.' };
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
  const comments = objects_('Comments').filter(c => String(c.status).toUpperCase() === 'APPROVED' && (!articleId || String(c.articleId) === articleId));
  comments.sort((a,b) => new Date(a.createdAt).getTime() - new Date(b.createdAt).getTime());
  const limit = Math.min(100, Math.max(1, parseInt(p.limit || '50', 10) || 50));
  return { ok: true, data: comments.slice(0, limit).map(c => ({ id:c.id, name:c.name || 'Pembaca', content:c.content, createdAt:iso_(c.createdAt) })) };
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
  append_('Comments', { id:uuid_(), articleId, name, email, content, status:'PENDING', createdAt:new Date() });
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
    return { ok:true, article:publicArticle_(article, countWhere_('ArticleLikes','articleId',id), true), newsletter };
  });
}

function deleteArticle_(p) {
  const id = String(p.id || '');
  if (!id) throw new Error('ID artikel tidak valid.');
  withLock_(() => {
    deleteByField_('Articles', 'id', id);
    deleteByField_('Comments', 'articleId', id);
    deleteByField_('ArticleLikes', 'articleId', id);
  });
  return { ok:true };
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
        htmlBody: '<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;color:#263026;line-height:1.7"><h2 style="color:#556b2f">Aryo Journal</h2><p>Hai ' + escapeHtml_(question.name || 'teman') + ', pertanyaanmu sudah mendapat balasan.</p><blockquote style="padding:12px 16px;background:#edf2e9;border-left:3px solid #6b7d3b">' + escapeHtml_(answer).replace(/\n/g,'<br>') + '</blockquote><p>Terima kasih sudah berbagi cerita.</p><p><a href="' + escapeHtml_(String(PropertiesService.getScriptProperties().getProperty('SITE_URL') || SITE_URL).replace(/\/$/, '') + '/tanya.html') + '">Lihat halaman Tanya Aryo</a></p></div>'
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
  const site = PropertiesService.getScriptProperties().getProperty('SITE_URL') || SITE_URL;
  let sent = 0;
  let failed = 0;

  batch.forEach(sub => {
    const title = sub.language === 'en' && article.titleEn ? article.titleEn : article.title;
    const excerpt = sub.language === 'en' && article.excerptEn ? article.excerptEn : article.excerpt;
    const url = site.replace(/\/$/, '') + '/detail.html?slug=' + encodeURIComponent(article.slug);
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
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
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
