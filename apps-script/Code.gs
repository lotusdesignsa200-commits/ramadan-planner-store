// حط معرّف ملف PDF من رابط Google Drive بين /d/ و/view.
const PDF_FILE_ID = '18OzAbWgejTcrNC4j3YW0yEVu9X_g-K3C';
// حط معرّف الشيت من الرابط بين /d/ و/edit.
const SHEET_ID = '1fljpXageSwBqV6lH9-fysiX5zJihsipBD6T96oLcntg';
// حط إيميلك اللي يستقبل إشعار المساهمة.
const OWNER_EMAIL = 'Lotusdesignsa200@gmail.com';

const ORDERS_SHEET_NAME = 'orders';
const STATUS_SENDING = 'جاري الإرسال';
const STATUS_PENDING = 'مستني تأكيد';
const STATUS_SENT = 'تم الإرسال';
const OWNER_CONFIRMATION = 'تم';
const HEADERS = ['timestamp', 'email', 'phone', 'amount', 'status', 'note'];

// يستقبل الطلب من الصفحة ويرسل الملف أو إشعار المساهمة.
function doPost(e) {
  try {
    const data = readRequest_(e);
    const email = String(data.email || '').trim().toLowerCase();
    const phone = String(data.phone || '').trim();
    const rawAmount = data.amount;
    const amount = rawAmount === undefined || rawAmount === null || String(rawAmount).trim() === ''
      ? 0
      : Number(rawAmount);

    if (!isEmail_(email)) return json_({ ok: false, message: 'اكتب بريد إلكتروني صحيح.' });
    if (!Number.isFinite(amount) || amount < 0) {
      return json_({ ok: false, message: 'المبلغ غير صحيح.' });
    }
    if (amount > 0 && !isEmail_(OWNER_EMAIL)) {
      return json_({ ok: false, message: 'اكتب إيميلك في OWNER_EMAIL أولاً.' });
    }

    const sheet = getSheet_();
    const status = amount > 0 ? STATUS_PENDING : STATUS_SENDING;
    const rowNumber = appendOrder_(sheet, {
      timestamp: new Date(), email: email, phone: phone,
      amount: amount, status: status, note: ''
    });

    if (amount === 0) {
      try {
        sendPdf_(email);
        setOrderValue_(sheet, rowNumber, 'status', STATUS_SENT);
        return json_({ ok: true, message: 'تم إرسال المخطط على بريدك.' });
      } catch (err) {
        setOrderValue_(sheet, rowNumber, 'status', 'فشل الإرسال');
        setOrderValue_(sheet, rowNumber, 'note', 'راجع إعدادات الملف والصلاحيات ثم أعد المحاولة.');
        return json_({ ok: false, message: 'تعذّر إرسال الملف. راجع الإعدادات.' });
      }
    }

    try {
      const ownerMessage = {
        to: OWNER_EMAIL,
        subject: 'مساهمة جديدة مستنية تأكيدك',
        body: 'فيه مساهمة مستنية مراجعتك.\nالمبلغ: ' + amount +
          '\nإيميل صاحب الطلب: ' + email + '\nالهاتف: ' + phone +
          '\nرقم الصف في الشيت: ' + rowNumber,
        name: 'مخطط رمضان ٢٠٢٧'
      };
      const receipt = receiptAttachment_(data);
      if (receipt) ownerMessage.attachments = [receipt];
      MailApp.sendEmail(ownerMessage);
      return json_({ ok: true, message: 'وصل طلب المساهمة لصاحب المتجر للمراجعة.' });
    } catch (err) {
      setOrderValue_(sheet, rowNumber, 'note', 'تعذّر إرسال إشعار المساهمة.');
      return json_({ ok: false, message: 'تعذّر إرسال إشعار المساهمة.' });
    }
  } catch (err) {
    return json_({ ok: false, message: 'راجع إعدادات SHEET_ID وصلاحية الوصول للشيت.' });
  }
}

// ينشئ مشغّل التعديل مرة واحدة، شغّلها يدوياً بعد لصق الكود.
function installOnEditTrigger() {
  if (!SHEET_ID) throw new Error('حط معرّف الشيت في SHEET_ID أولاً.');
  const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
  const exists = ScriptApp.getProjectTriggers().some(function (trigger) {
    return trigger.getHandlerFunction() === 'onEdit' &&
      trigger.getEventType() === ScriptApp.EventType.ON_EDIT &&
      trigger.getTriggerSourceId() === SHEET_ID;
  });
  if (!exists) {
    ScriptApp.newTrigger('onEdit').forSpreadsheet(spreadsheet).onEdit().create();
  }
  return 'تم تجهيز مشغّل تأكيد التحويل.';
}

// يرسل الملف بعد كتابة «تم» مكان حالة «مستني تأكيد» في صف مدفوع.
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const rowNumber = e.range.getRow();
  if (sheet.getName() !== ORDERS_SHEET_NAME || rowNumber < 2 ||
      e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;

  const columns = getColumns_(sheet);
  if (e.range.getColumn() !== columns.status ||
      String(e.value || '').trim() !== OWNER_CONFIRMATION ||
      String(e.oldValue || '').trim() !== STATUS_PENDING) return;

  const values = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
  const amount = Number(values[columns.amount - 1]) || 0;
  const email = String(values[columns.email - 1] || '').trim().toLowerCase();
  if (amount <= 0 || !isEmail_(email)) return;

  try {
    sendPdf_(email);
    setOrderValue_(sheet, rowNumber, 'status', STATUS_SENT);
    setOrderValue_(sheet, rowNumber, 'note', 'تم إرسال الملف بعد تأكيد التحويل.');
  } catch (err) {
    setOrderValue_(sheet, rowNumber, 'status', STATUS_PENDING);
    setOrderValue_(sheet, rowNumber, 'note', 'فشل الإرسال. راجع إعدادات الملف والصلاحيات.');
    throw err;
  }
}

// يفتح الشيت من معرّفه فقط، وينشئ تبويب الطلبات لو مش موجود.
function getSheet_() {
  if (!SHEET_ID) throw new Error('حط معرّف الشيت في SHEET_ID.');
  const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
  let sheet = spreadsheet.getSheetByName(ORDERS_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(ORDERS_SHEET_NAME);
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sheet;
}

// يضيف الحقول المطلوبة حسب أسماء العناوين، ويدعم تبويب orders الحالي.
function appendOrder_(sheet, order) {
  const columns = getColumns_(sheet);
  const width = Math.max(sheet.getLastColumn(), columns.note);
  const values = new Array(width).fill('');
  values[columns.timestamp - 1] = order.timestamp;
  values[columns.email - 1] = order.email;
  values[columns.phone - 1] = order.phone;
  values[columns.amount - 1] = order.amount;
  values[columns.status - 1] = order.status;
  values[columns.note - 1] = order.note;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rowNumber = sheet.getLastRow() + 1;
    sheet.getRange(rowNumber, 1, 1, width).setValues([values]);
    return rowNumber;
  } finally {
    lock.releaseLock();
  }
}

// يطابق الأعمدة بالاسم؛ date هو عنوان التاريخ في الشيت القديم.
function getColumns_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (value) { return String(value).trim().toLowerCase(); });
  function find(names) {
    const index = headers.findIndex(function (header) { return names.indexOf(header) !== -1; });
    if (index < 0) throw new Error('تأكد من وجود عناوين timestamp أو date وemail وphone وamount وstatus وnote.');
    return index + 1;
  }
  return {
    timestamp: find(['timestamp', 'date']),
    email: find(['email']),
    phone: find(['phone']),
    amount: find(['amount']),
    status: find(['status']),
    note: find(['note'])
  };
}

// يغيّر حالة الطلب أو ملاحظته في العمود الصحيح.
function setOrderValue_(sheet, rowNumber, name, value) {
  const columns = getColumns_(sheet);
  sheet.getRange(rowNumber, columns[name]).setValue(value);
}

// يرسل نسخة PDF كمرفق من Google Drive.
function sendPdf_(email) {
  if (!PDF_FILE_ID) throw new Error('حط معرّف الملف في PDF_FILE_ID.');
  const file = DriveApp.getFileById(PDF_FILE_ID);
  const attachment = file.getBlob().setName('ramadan-planner-2027.pdf');
  MailApp.sendEmail({
    to: email,
    subject: 'مخطط رمضان ٢٠٢٧',
    body: 'المخطط جاهز. رمضان مبارك ✨',
    name: 'مخطط رمضان ٢٠٢٧',
    attachments: [attachment]
  });
}

// يقرأ JSON القادم من الصفحة أو الحقول العادية.
function readRequest_(e) {
  const body = e && e.postData && e.postData.contents;
  if (body) {
    try { return JSON.parse(body); } catch (err) {}
  }
  return e && e.parameter ? e.parameter : {};
}

function receiptAttachment_(data) {
  try {
    const encoded = typeof data.receiptBase64 === 'string' ? data.receiptBase64.trim() : '';
    const filename = typeof data.receiptFilename === 'string' ? data.receiptFilename.trim() : '';
    const mimeType = String(data.receiptMimeType || '').trim().toLowerCase();
    if (!encoded || !filename || mimeType !== 'image/jpeg' || encoded.length > 7 * 1024 * 1024) return null;
    if (encoded.length % 4 !== 0 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(encoded)) return null;

    const bytes = Utilities.base64Decode(encoded);
    if (bytes.length < 4 || bytes.length > 5 * 1024 * 1024) return null;
    if ((bytes[0] & 255) !== 0xff || (bytes[1] & 255) !== 0xd8 ||
        (bytes[bytes.length - 2] & 255) !== 0xff || (bytes[bytes.length - 1] & 255) !== 0xd9) return null;

    const baseName = filename.replace(/[\u0000-\u001f\u007f\\/]/g, '_').replace(/\.[^.]*$/, '').slice(0, 100) || 'receipt';
    return Utilities.newBlob(bytes, 'image/jpeg', baseName + '.jpg');
  } catch (err) {
    return null;
  }
}

// يتحقق من صيغة البريد الإلكتروني.
function isEmail_(email) {
  return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(email || ''));
}

// يرجّع النتيجة بصيغة JSON للصفحة.
function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
