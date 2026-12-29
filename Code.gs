/**
 * ============================================================
 *  متجر مخطط رمضان ٢٠٢٧ — الباك-إند (Google Apps Script)
 *  ملف واحد كامل: منتجات + طلبات + تقييمات
 * ============================================================
 *  الشيتات (الأسماء بالحروف الصغيرة زي ما هي):
 *    products : id | name | desc | image | active
 *    orders   : date | product | mode | email | phone | to | msg | amount | proof | status | note
 *    reviews  : date | product | name | rating | comment | approved
 *
 *  - الأعمدة بتتقري بالاسم من صف العناوين، فترتيب الأعمدة مش مهم.
 *  - status في orders: 'pending' (مستني مراجعة الإيصال) أو 'sent' (اتسلّم).
 *  - عدد التحميلات = عدد صفوف orders اللي حالتها 'sent'.
 *  - reviews.approved: TRUE تظهر على طول، FALSE تستنى موافقتك من الشيت.
 *
 *  بيشتغل بطريقتين:
 *  1) مربوط بشيت (Bound): من جوه الشيت ← Extensions ← Apps Script. مفيش حاجة تتظبط.
 *  2) مشروع مستقل (Standalone): من script.google.com — في الحالة دي لازم تحط
 *     SPREADSHEET_ID تحت (الـ ID اللي في رابط الشيت بين /d/ و /edit)،
 *     لأن المشروع المستقل مش عارف هو تابع لأنهي شيت.
 * ============================================================
 */

/**
 * ID الشيت اللي الكود بيشتغل عليه.
 * سيبه فاضي لو الكود مربوط بالشيت (Extensions ← Apps Script).
 * لو المشروع مستقل، حط الـ ID: docs.google.com/spreadsheets/d/[ID هنا]/edit
 */
const SPREADSHEET_ID = '';

const CONFIG = {
  SHEET_PRODUCTS: 'products',
  SHEET_ORDERS: 'orders',
  SHEET_REVIEWS: 'reviews',

  // اختياري: لو ملف الـ PDF على Drive حط الـ ID هنا، هيتبعت مرفق في إيميل التسليم
  PDF_FILE_ID: '',
  // رابط تحميل بديل (بيتحط في الإيميل لو مفيش ملف مرفق)
  PDF_URL: '',
  // إيميلك: بيوصلك عليه إشعار بكل طلب جديد
  ADMIN_EMAIL: '',
  // اسم المرسل في الإيميلات
  SENDER_NAME: 'مخطط رمضان ٢٠٢٧',

  // التقييمات: true = تظهر على طول، false = تفضل مستنية موافقتك من الشيت
  AUTO_APPROVE_REVIEWS: true,
  // إرسال إيميلات التسليم والإشعارات
  SEND_EMAILS: true,
  // أقصى عدد حروف للتعليق
  MAX_COMMENT: 500
};

/* ============================================================
   1) الأدوات المساعدة
   ============================================================ */

/**
 * بيرجّع الشيت اللي الكود بيشتغل عليه:
 * بالمُعرِّف لو SPREADSHEET_ID متظبط (مشروع مستقل)، وإلا الشيت المربوط.
 */
function ss_() {
  if (SPREADSHEET_ID) {
    try {
      return SpreadsheetApp.openById(SPREADSHEET_ID);
    } catch (err) {
      throw new Error('مش قادر أفتح الشيت بالـ ID المكتوب في SPREADSHEET_ID. راجع الـ ID وإن الإيميل ده عنده صلاحية عليه.');
    }
  }
  const active = SpreadsheetApp.getActive();
  if (!active) {
    throw new Error('مفيش شيت مربوط بالمشروع. لو بتشتغل من مشروع مستقل (script.google.com) حط ID الشيت في SPREADSHEET_ID فوق.');
  }
  return active;
}

/** بيرجّع رد JSON للفرونت-إند */
function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/** بيرجّع شيت بالاسم، وبيرمي رسالة واضحة لو مش موجود */
function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) {
    throw new Error('مفيش شيت اسمه "' + name + '". شغّل setupSheets() مرة واحدة أو ضيفه يدوي.');
  }
  return sh;
}

/** بيقرا الشيت كله ويرجّعه مصفوفة أوبجكتس بالمفاتيح من صف العناوين */
function rows_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) return [];
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(function (h) { return String(h).trim(); });
  const out = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.join('') === '') continue; // صف فاضي
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      obj[headers[c]] = row[c];
    }
    out.push(obj);
  }
  return out;
}

/**
 * بتنضّف أي قيمة جاية من المستخدم قبل ما تتكتب في الشيت:
 * تشيل المسافات والتحكم، وتمنع الصيغ (=, +, -, @) اللي ممكن الشيت ينفّذها.
 */
function safe_(value) {
  let s = (value === null || value === undefined) ? '' : String(value);
  s = s.replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim();
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/** بتشيل علامة الحماية اللي safe_ بيحطها، وقت القراءة */
function safeOut_(value) {
  return String(value === null || value === undefined ? '' : value).replace(/^'/, '').trim();
}

/** TRUE / "true" / 1 / "نعم" → true */
function toBool_(value) {
  if (value === true) return true;
  if (value === false || value === '' || value === null || value === undefined) return false;
  if (typeof value === 'number') return value === 1;
  const s = String(value).trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes' || s === 'نعم';
}

/** بيضيف صف بالاسم، مش بالترتيب: بيطابق المفاتيح مع صف العناوين */
function appendRow_(sheetName, obj) {
  const sh = sheet_(sheetName);
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  const row = headers.map(function (h) {
    return Object.prototype.hasOwnProperty.call(obj, h) ? obj[h] : '';
  });
  sh.appendRow(row);
  return row;
}

/** تاريخ جاهز للنص: 2026-12-29 */
function dateOnly_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(value || '').trim();
}

/* ============================================================
   2) doGet — المنتجات + عدد التحميلات + التقييمات
   ============================================================ */

function doGet() {
  try {
    return json_(buildProducts_());
  } catch (err) {
    return json_({ ok: false, message: String(err && err.message ? err.message : err) });
  }
}

function buildProducts_() {
  const products = rows_(CONFIG.SHEET_PRODUCTS).filter(function (p) { return toBool_(p.active); });
  const orders = rows_(CONFIG.SHEET_ORDERS);
  const reviews = rows_(CONFIG.SHEET_REVIEWS).filter(function (r) { return toBool_(r.approved); });

  return products.map(function (p) {
    const id = String(p.id || '').trim();

    // عدد اللي استلموا الملف فعلاً
    const downloads = orders.filter(function (o) {
      return String(o.product || '').trim() === id &&
             String(o.status || '').trim().toLowerCase() === 'sent';
    }).length;

    // تقييمات المنتج — الأحدث الأول
    const productReviews = reviews
      .filter(function (r) { return String(r.product || '').trim() === id; })
      .map(function (r) {
        return {
          date: dateOnly_(r.date),
          name: safeOut_(r.name),
          rating: Number(r.rating) || 0,
          comment: safeOut_(r.comment)
        };
      })
      .reverse();

    const avgRating = productReviews.length
      ? Math.round((productReviews.reduce(function (sum, r) { return sum + r.rating; }, 0) / productReviews.length) * 10) / 10
      : 0;

    return {
      id: id,
      name: p.name,
      desc: p.desc,
      image: p.image,
      downloads: downloads,
      avgRating: avgRating,
      reviewCount: productReviews.length,
      reviews: productReviews
    };
  });
}

/* ============================================================
   3) doPost — طلب جديد أو تقييم جديد
   ============================================================ */

function doPost(e) {
  let d = {};
  try {
    d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, message: 'صيغة الطلب غير صحيحة.' });
  }

  if (d && d.action === 'review') return handleReview_(d);
  return handleOrder_(d);
}

/* ---------- التقييمات ---------- */

function handleReview_(d) {
  const product = safe_(d.product);
  const name = safe_(d.name);
  const rating = Number(d.rating);
  const comment = safe_(d.comment || '').slice(0, CONFIG.MAX_COMMENT);

  if (!product || !name || !(rating >= 1 && rating <= 5)) {
    return json_({ ok: false, message: 'اكتب اسمك واختار عدد النجوم.' });
  }
  if (name.length > 40) {
    return json_({ ok: false, message: 'الاسم طويل أوي، اختصره شوية.' });
  }

  appendRow_(CONFIG.SHEET_REVIEWS, {
    date: new Date(),
    product: product,
    name: name,
    rating: rating,
    comment: comment,
    approved: CONFIG.AUTO_APPROVE_REVIEWS
  });

  return json_({
    ok: true,
    message: CONFIG.AUTO_APPROVE_REVIEWS
      ? 'شكراً لتقييمك! ظهر الآن للجميع.'
      : 'شكراً لتقييمك! هيظهر بعد المراجعة.'
  });
}

/* ---------- الطلبات ---------- */

function handleOrder_(d) {
  const emailRegex = /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/;
  const phoneRegex = /^01[0125]\d{8}$/;

  const product = safe_(d.product);
  const email = String(d.email || '').trim().toLowerCase();
  const phone = String(d.phone || '').trim();
  const mode = (d.mode === 'paid' || d.mode === 'gift') ? d.mode : 'free';

  if (!product) return json_({ ok: false, message: 'المنتج غير محدد.' });
  if (!emailRegex.test(email)) return json_({ ok: false, message: 'يرجى كتابة بريد إلكتروني صحيح.' });
  if (!phoneRegex.test(phone)) {
    return json_({ ok: false, message: 'يرجى إدخال رقم هاتف مصري صحيح يبدأ بـ 010 أو 011 أو 012 أو 015.' });
  }

  const to = mode === 'gift' ? String(d.to || '').trim().toLowerCase() : '';
  if (mode === 'gift' && !emailRegex.test(to)) {
    return json_({ ok: false, message: 'يرجى كتابة البريد الإلكتروني للمُهدى إليه بشكل صحيح.' });
  }

  const amount = mode === 'free' ? 0 : Math.max(0, Math.round(Number(d.amount) || 0));
  const needsProof = mode === 'paid' || (mode === 'gift' && amount > 0);
  const proof = needsProof ? String(d.proof || '') : '';

  if (mode === 'paid' && amount <= 0) {
    return json_({ ok: false, message: 'يرجى تحديد قيمة المساهمة بالجنيه المصري.' });
  }
  if (needsProof && proof.indexOf('data:image/') !== 0) {
    return json_({ ok: false, message: 'يرجى رفع صورة إيصال التحويل (PNG أو JPG).' });
  }

  // الإيصال بيتحفظ على Drive، والرابط بيتسجل في الشيت
  let proofUrl = '';
  if (proof) {
    try {
      proofUrl = saveProof_(proof, email);
    } catch (err) {
      proofUrl = 'تعذر حفظ الإيصال: ' + String(err && err.message ? err.message : err);
    }
  }

  const status = needsProof ? 'pending' : 'sent';

  const row = {
    date: new Date(),
    product: product,
    mode: mode,
    email: email,
    phone: phone,
    to: to,
    msg: mode === 'gift' ? safe_(d.msg || '').slice(0, 300) : '',
    amount: amount,
    proof: proofUrl,
    status: status,
    note: ''
  };
  appendRow_(CONFIG.SHEET_ORDERS, row);

  if (CONFIG.SEND_EMAILS) {
    try {
      notifyAdmin_(row);
    } catch (err) {
      // إشعار الأدمن مش لازم يوقف الطلب
    }
    if (status === 'sent') {
      try {
        sendDelivery_(row);
      } catch (err) {
        return json_({
          ok: true,
          message: 'تم استلام طلبك، لكن حصلت مشكلة في إرسال الإيميل. هنتواصل معاك على رقمك.'
        });
      }
    } else {
      try {
        sendPending_(row);
      } catch (err) {
        // الطلب محفوظ، فمفيش داعي نرجّع خطأ
      }
    }
  }

  return json_({
    ok: true,
    message: status === 'sent'
      ? (mode === 'gift'
          ? 'تم إرسال الهدية! وصلك إيميل بالتأكيد، والمُهدى إليه استلم نسخته.'
          : 'تم استلام طلبك! تفقد بريدك الإلكتروني (أو الـ Spam).')
      : 'استلمنا طلبك وإيصال التحويل. سيصلك المخطط فور المراجعة.'
  });
}

/* ---------- حفظ صورة الإيصال على Drive ---------- */

function saveProof_(dataUrl, email) {
  const parts = dataUrl.split(',');
  const meta = parts[0] || '';
  const base64 = parts[1] || '';
  const mime = (meta.match(/data:(image\/[a-z+]+);base64/i) || [])[1] || 'image/jpeg';
  const ext = mime.indexOf('png') > -1 ? 'png' : (mime.indexOf('webp') > -1 ? 'webp' : 'jpg');

  const folderName = 'إيصالات مخطط رمضان';
  const it = DriveApp.getFoldersByName(folderName);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(folderName);

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  const file = folder.createFile(
    Utilities.newBlob(Utilities.base64Decode(base64), mime, 'receipt-' + stamp + '-' + email + '.' + ext)
  );
  return file.getUrl();
}

/* ---------- الإيميلات ---------- */

function deliveryOptions_(withAttachment) {
  const options = { name: CONFIG.SENDER_NAME };
  if (withAttachment && CONFIG.PDF_FILE_ID) {
    try {
      options.attachments = [DriveApp.getFileById(CONFIG.PDF_FILE_ID).getBlob()];
    } catch (err) {
      // لو الـ ID غلط، الإيميل يتبعت من غير مرفق
    }
  }
  return options;
}

function deliveryHtml_(greeting, giftNote) {
  const link = CONFIG.PDF_URL
    ? '<p style="margin:0 0 18px"><a href="' + CONFIG.PDF_URL + '" style="background:#3B134C;color:#fff;padding:12px 22px;border-radius:14px;text-decoration:none;display:inline-block;font-weight:bold">حمّل المخطط</a></p>'
    : '';
  return '' +
    '<div dir="rtl" style="font-family:Cairo,Tahoma,Arial,sans-serif;background:#FAF8F5;padding:24px">' +
      '<div style="max-width:520px;margin:0 auto;background:#fff;border-radius:20px;padding:26px;border:1px solid #EFE9F2">' +
        '<p style="color:#C8A96A;font-weight:bold;letter-spacing:2px;font-size:12px;margin:0 0 14px">RAMADAN 2027</p>' +
        '<h2 style="color:#3B134C;margin:0 0 10px;font-size:20px">' + greeting + '</h2>' +
        '<p style="color:#5A4A62;line-height:1.9;font-size:14px;margin:0 0 16px">' +
          'مخطط رمضان ٢٠٢٧ جاهز: مساحة يومية لتنظيم الورد، العادات، والأهداف — بتصميم هادي وعملي.' +
        '</p>' +
        (giftNote || '') +
        link +
        '<p style="color:#8A7A92;font-size:12px;line-height:1.8;margin:0">' +
          'لو محتاج أي حاجة، رد على الإيميل ده وهنوصلك على طول.<br/>كل عام وأنت بخير.' +
        '</p>' +
      '</div>' +
    '</div>';
}

function sendDelivery_(row) {
  const toEmail = row.mode === 'gift' && row.to ? row.to : row.email;
  const greeting = row.mode === 'gift' ? 'هدية لك من صديق' : 'أهلاً بك 🌙';
  const giftNote = row.mode === 'gift' && row.msg
    ? '<div style="background:#FBF7EE;border:1px solid #EADFC6;border-radius:14px;padding:14px;margin:0 0 16px">' +
        '<p style="margin:0 0 4px;color:#8A6A28;font-size:11px;font-weight:bold">رسالة من صديقك</p>' +
        '<p style="margin:0;color:#3B134C;font-size:14px;line-height:1.8">' + escapeHtml_(row.msg) + '</p>' +
      '</div>'
    : '';

  MailApp.sendEmail({
    to: toEmail,
    subject: 'مخطط رمضان ٢٠٢٧ — نسختك جاهزة',
    htmlBody: deliveryHtml_(greeting, giftNote),
    name: CONFIG.SENDER_NAME,
    attachments: deliveryOptions_(true).attachments
  });

  if (row.mode === 'gift' && row.to && row.to !== row.email) {
    MailApp.sendEmail({
      to: row.email,
      subject: 'تم إرسال هديتك 🎁',
      htmlBody: deliveryHtml_('تم إرسال هديتك', '<p style="color:#5A4A62;font-size:13px;margin:0 0 16px">النسخة وصلت لـ ' + escapeHtml_(row.to) + '.</p>'),
      name: CONFIG.SENDER_NAME
    });
  }
}

function sendPending_(row) {
  MailApp.sendEmail({
    to: row.email,
    subject: 'استلمنا طلبك — مخطط رمضان ٢٠٢٧',
    htmlBody: deliveryHtml_('استلمنا طلبك', '<p style="color:#5A4A62;font-size:13px;margin:0 0 16px">إيصال التحويل وصل، وبيراجَع دلوقتي. المخطط هيوصلك على نفس الإيميل ده في أقرب وقت.</p>'),
    name: CONFIG.SENDER_NAME
  });
}

function notifyAdmin_(row) {
  if (!CONFIG.ADMIN_EMAIL) return;
  const lines = [
    'طلب جديد: ' + row.product,
    'الطريقة: ' + row.mode,
    'الإيميل: ' + row.email,
    'الموبايل: ' + row.phone,
    row.to ? 'المُهدى إليه: ' + row.to : '',
    row.amount ? 'المبلغ: ' + row.amount + ' ج.م' : '',
    row.proof ? 'الإيصال: ' + row.proof : '',
    'الحالة: ' + row.status
  ].filter(Boolean).join('\n');

  MailApp.sendEmail({
    to: CONFIG.ADMIN_EMAIL,
    subject: 'طلب جديد — ' + row.mode + (row.amount ? ' (' + row.amount + ' ج.م)' : ''),
    body: lines,
    name: CONFIG.SENDER_NAME
  });
}

function escapeHtml_(value) {
  return String(value === null || value === undefined ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/* ============================================================
   4) التجهيز — شغّل الدالة دي مرة واحدة من محرر Apps Script
   ============================================================ */

/** بتضيف شيت التقييمات لو مش موجود */
function setupReviews() {
  const ss = ss_();
  if (!ss.getSheetByName(CONFIG.SHEET_REVIEWS)) {
    const r = ss.insertSheet(CONFIG.SHEET_REVIEWS);
    r.appendRow(['date', 'product', 'name', 'rating', 'comment', 'approved']);
    r.setFrozenRows(1);
  }
  return 'تم تجهيز شيت ' + CONFIG.SHEET_REVIEWS;
}

/** بتضيف الشيتات التلاتة بعناوينها لو مش موجودة (مش بتلمس أي شيت موجود) */
function setupSheets() {
  const ss = ss_();
  const plan = [
    [CONFIG.SHEET_PRODUCTS, ['id', 'name', 'desc', 'image', 'active']],
    [CONFIG.SHEET_ORDERS, ['date', 'product', 'mode', 'email', 'phone', 'to', 'msg', 'amount', 'proof', 'status', 'note']],
    [CONFIG.SHEET_REVIEWS, ['date', 'product', 'name', 'rating', 'comment', 'approved']]
  ];

  const created = [];
  plan.forEach(function (item) {
    const name = item[0];
    if (!ss.getSheetByName(name)) {
      const sh = ss.insertSheet(name);
      sh.appendRow(item[1]);
      sh.setFrozenRows(1);
      created.push(name);
    }
  });
  return created.length ? 'تم إنشاء: ' + created.join(', ') : 'كل الشيتات موجودة بالفعل.';
}

/**
 * بتفتح صفحة الطلبات: أي طلب حالته pending (اتحول الإيصال) بعد ما تتأكد من التحويل
 * غيّر الحالة لـ sent وشغّل الدالة دي، وهتتبعت نسخة العميل.
 */
function sendPendingOrders() {
  const ss = ss_();
  const sh = ss.getSheetByName(CONFIG.SHEET_ORDERS);
  if (!sh) return 'مفيش شيت orders.';

  const values = sh.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const col = {};
  headers.forEach(function (h, i) { col[h] = i; });
  if (col.status === undefined || col.email === undefined) return 'شيت orders ناقصه عمود status أو email.';

  let sent = 0;
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (String(row[col.status] || '').trim().toLowerCase() !== 'pending') continue;

    const order = {};
    headers.forEach(function (h, c) { order[h] = row[c]; });

    try {
      sendDelivery_({
        mode: order.mode || 'paid',
        email: String(order.email || '').trim().toLowerCase(),
        to: String(order.to || '').trim().toLowerCase(),
        msg: order.msg || ''
      });
      sh.getRange(i + 1, col.status + 1).setValue('sent');
      sent++;
    } catch (err) {
      sh.getRange(i + 1, col.status + 1).setValue('pending — فشل الإرسال: ' + String(err));
    }
  }
  return 'تم إرسال ' + sent + ' طلب.';
}
