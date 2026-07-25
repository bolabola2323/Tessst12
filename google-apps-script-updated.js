// ==========================================
// كود Google Apps Script - النسخة الكاملة المطورة
// العمال + العملاء + التقييمات + الحجوزات + التجديد + Push
// ==========================================

const SHEET_ID = '1O0_PxIMXATm3RRpWuoRcuMA0k13Q16HB0T-lqIllGg8';

// ══ OneSignal Keys ══
const ONESIGNAL_APP_ID  = '8d14141a-7207-4dec-bd21-78fa725c2ce3';
const ONESIGNAL_API_KEY = 'os_v2_app_rukbigtsa5g6zpjbpd5hexbm4o2d6475g3belz532srvexel26fgxnjxsythhgo6arhjr3ifs5dirjq63yeepegs5zd4vx44xbvdbuq';

// ==========================================
// doPost - استقبال البيانات
// ==========================================
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    if (data.action === 'addReview')             return saveReview(data);
    if (data.action === 'markCodeUsed')          return markCodeUsed(data);
    if (data.action === 'addBooking')            return saveBooking(data);
    if (data.action === 'renewSubscription')     return renewSubscription(data);
    if (data.action === 'savePushSubscription')  return savePushSubscription(data);
    if (data.action === 'addActivationCode')     return addActivationCode(data);
    if (data.action === 'extendWorker')          return extendWorker(data);

    // ══ جديد: تسجيل عميل ══
    if (data.action === 'saveClient')            return saveClient(data);
    if (data.action === 'saveClientPush')        return saveClientPushSubscription(data);
    // ══ جديد: حالة الحجز + العروض + الإحالة ══
    if (data.action === 'updateBookingStatus')   return updateBookingStatus(data);
    if (data.action === 'addOffer')              return addOffer(data);
    if (data.action === 'deleteOffer')           return deleteOffer(data);

    return saveWorker(data);

  } catch (error) {
    return respond({ success: false, message: error.toString() });
  }
}

// ==========================================
// doGet - استرجاع البيانات
// ==========================================
function doGet(e) {
  try {
    const action = e.parameter.action;

    if (action === 'checkName')            return checkName(e.parameter.name);
    if (action === 'checkPhone')           return checkPhone(e.parameter.phone);
    if (action === 'checkActivationCode')  return checkActivationCode(e.parameter.code);
    if (action === 'checkWorkerStatus')    return checkWorkerStatus(e.parameter.phone);
    if (action === 'deleteWorker')         return deleteWorkerData(e.parameter.phone, e.parameter.code);
    if (action === 'getWorkers')           return getWorkers();
    if (action === 'getRatings')           return getAllRatings();
    if (action === 'getReviews')           return getWorkerReviews(e.parameter.workerPhone);
    if (action === 'getWorkerBookings')    return getWorkerBookings(e.parameter.phone);
    if (action === 'getAllBookings')        return getAllBookings();
    if (action === 'getBookingByRef')      return getBookingByRef(e.parameter.ref);
    if (action === 'getCodes')             return getCodes();
    if (action === 'getAllWorkers')        return getWorkersAdmin();

    // ══ جديد: بيانات العميل ══
    if (action === 'checkClientPhone')     return checkClientPhone(e.parameter.phone);
    if (action === 'getClientByPhone')     return getClientByPhone(e.parameter.phone);
    if (action === 'getClientBookings')    return getClientBookings(e.parameter.phone);
    if (action === 'getOffers')            return getOffers(e.parameter.profession);
    if (action === 'getAllOffers')         return getAllOffers();
    if (action === 'checkClientBooked')   return checkClientBooked(e.parameter.clientPhone, e.parameter.workerPhone);

    if (action === 'renewSubscription')    return renewSubscription({
      phone:         e.parameter.phone         || '',
      code:          e.parameter.code          || '',
      workerName:    e.parameter.workerName    || '',
      newExpireDate: e.parameter.newExpireDate || ''
    });

    return respond({ success: false, message: 'No action' });
  } catch (error) {
    return respond({ success: false, message: error.toString() });
  }
}

// ==========================================
// ✅ جديد: تسجيل عميل جديد
// شيت منفصل "العملاء" — مش بيلمس شيت العمال خالص
// ==========================================
function saveClient(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('العملاء');

  // إنشاء الشيت لو مش موجود
  if (!sheet) {
    sheet = ss.insertSheet('العملاء');
    const h = sheet.getRange(1, 1, 1, 5);
    h.setValues([['التاريخ', 'الاسم', 'رقم الهاتف', 'المحافظة', 'عدد الحجوزات']]);
    h.setBackground('#06b6d4').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 5, 160);
  }

  const phone    = (data.phone || '').toString().trim().replace(/[^0-9]/g,'').slice(-10);
  const name     = (data.name  || '').toString().trim();
  const governa  = (data.governorate || 'بورسعيد').toString().trim();

  if (!phone || !name) return respond({ success: false, message: 'بيانات ناقصة' });

  // تحقق من التكرار بالرقم
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const rowPhone = String(rows[i][2] || '').replace(/[^0-9]/g,'').slice(-10);
    if (rowPhone === phone) {
      // عميل موجود — ارجع بياناته
      return respond({
        success: true,
        exists: true,
        client: {
          name:       rows[i][1],
          phone:      rows[i][2],
          governorate: rows[i][3]
        },
        message: 'مرحباً بك مجدداً!'
      });
    }
  }

  // عميل جديد
  sheet.appendRow([
    new Date().toLocaleString(),
    name,
    data.phone,
    governa,
    0  // عدد الحجوزات
  ]);

  return respond({
    success: true,
    exists: false,
    client: { name, phone: data.phone, governorate: governa },
    message: 'تم التسجيل بنجاح!'
  });
}

// ==========================================
// ✅ جديد: التحقق من رقم العميل
// ==========================================
function checkClientPhone(phone) {
  if (!phone) return respond({ exists: false });
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('العملاء');
  if (!sheet) return respond({ exists: false });

  const clean = phone.toString().replace(/[^0-9]/g,'').slice(-10);
  const rows  = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const rowPhone = String(rows[i][2] || '').replace(/[^0-9]/g,'').slice(-10);
    if (rowPhone === clean) {
      return respond({
        exists: true,
        client: { name: rows[i][1], phone: rows[i][2], governorate: rows[i][3] }
      });
    }
  }
  return respond({ exists: false });
}

// ==========================================
// ✅ جديد: جيب بيانات عميل بالرقم
// ==========================================
function getClientByPhone(phone) {
  if (!phone) return respond({ success: false });
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('العملاء');
  if (!sheet) return respond({ success: false, message: 'مفيش عملاء مسجلين' });

  const clean = phone.toString().replace(/[^0-9]/g,'').slice(-10);
  const rows  = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const rowPhone = String(rows[i][2] || '').replace(/[^0-9]/g,'').slice(-10);
    if (rowPhone === clean) {
      return respond({
        success: true,
        client: { name: rows[i][1], phone: rows[i][2], governorate: rows[i][3], bookingCount: rows[i][4] || 0 }
      });
    }
  }
  return respond({ success: false, message: 'العميل مش مسجل' });
}

// ==========================================
// ✅ جديد: جيب حجوزات عميل بالرقم
// ==========================================
function getClientBookings(phone) {
  if (!phone) return respond({ success: false, message: 'مفيش رقم' });
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('الحجوزات');
  if (!sheet) return respond({ success: true, bookings: [] });

  const clean = phone.toString().replace(/[^0-9]/g,'').slice(-10);
  const rows  = sheet.getDataRange().getValues();
  rows.shift();

  const bookings = rows
    .filter(row => {
      if (!row[3]) return false;
      return String(row[3]).replace(/[^0-9]/g,'').slice(-10) === clean;
    })
    .map(row => ({
      timestamp:   row[0],
      refNum:      row[1],
      clientName:  row[2],
      clientPhone: row[3],
      workerName:  row[5],
      workerPhone: row[6],
      workerProf:  row[7],
      bookDate:    row[8],
      bookTime:    row[9],
      jobType:     row[10],
      address:     row[11]
    }))
    .reverse();

  return respond({ success: true, bookings });
}

// ==========================================
// ✅ جديد: حفظ Push Subscription للعميل
// ==========================================
function saveClientPushSubscription(data) {
  const phone = String(data.clientPhone || '').replace(/[^0-9]/g,'').slice(-10);
  const sub   = data.subscription || '';
  if (!phone || !sub) return respond({ success: false });

  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('Client Push');
  if (!sheet) {
    sheet = ss.insertSheet('Client Push');
    sheet.getRange(1,1,1,4).setValues([['التاريخ','الاسم','الرقم','Subscription']]);
    sheet.getRange(1,1,1,4).setBackground('#06b6d4').setFontColor('#fff').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const rp = String(rows[i][2]||'').replace(/[^0-9]/g,'').slice(-10);
    if (rp === phone) {
      sheet.getRange(i+1,1).setValue(new Date().toLocaleString());
      sheet.getRange(i+1,4).setValue(sub);
      return respond({ success: true });
    }
  }
  sheet.appendRow([new Date().toLocaleString(), data.clientName||'', data.clientPhone||'', sub]);
  return respond({ success: true });
}

// ==========================================
// ✅ جديد: بعت Push للعميل
// ==========================================
function sendPushToClient(clientPhone, title, body, url) {
  try {
    const phone = String(clientPhone||'').replace(/[^0-9]/g,'').slice(-10);
    if (!phone) return;

    const ss    = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName('Client Push');
    if (!sheet) return;

    const rows = sheet.getDataRange().getValues();
    let subId = null;
    for (let i = 1; i < rows.length; i++) {
      const rp = String(rows[i][2]||'').replace(/[^0-9]/g,'').slice(-10);
      if (rp === phone) {
        const sub = String(rows[i][3]||'');
        if (sub && !sub.startsWith('onesignal:') && sub.length > 10) subId = sub;
        break;
      }
    }

    const payload = subId ? {
      app_id: ONESIGNAL_APP_ID,
      include_subscription_ids: [subId],
      headings: { ar: title, en: title },
      contents: { ar: body,  en: body },
      url: 'https://mahara-24.netlify.app' + (url||'/'),
      ttl: 86400
    } : {
      app_id: ONESIGNAL_APP_ID,
      included_segments: ['Total Subscriptions'],
      headings: { ar: title, en: title },
      contents: { ar: body,  en: body },
      url: 'https://mahara-24.netlify.app' + (url||'/'),
      ttl: 86400
    };

    UrlFetchApp.fetch('https://onesignal.com/api/v1/notifications', {
      method: 'post',
      headers: { 'Content-Type':'application/json', 'Authorization':'Basic '+ONESIGNAL_API_KEY },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  } catch(err) { Logger.log('Client push error: '+err); }
}

// ==========================================
// 🔔 حفظ Push Subscription للعامل
// ==========================================
function savePushSubscription(data) {
  const phone        = String(data.workerPhone || '').replace(/[^0-9]/g,'').slice(-10);
  const subscription = data.subscription || '';
  const workerName   = data.workerName || '';

  if (!phone || !subscription) return respond({ success: false, message: 'بيانات ناقصة' });

  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('Push Subscriptions');
  if (!sheet) {
    sheet = ss.insertSheet('Push Subscriptions');
    sheet.getRange(1,1,1,4).setValues([['التاريخ','اسم العامل','رقم العامل','Subscription JSON']]);
    sheet.getRange(1,1,1,4).setBackground('#8b5cf6').setFontColor('#fff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(4, 600);
  }

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const rp = String(rows[i][2]||'').replace(/[^0-9]/g,'').slice(-10);
    if (rp === phone) {
      sheet.getRange(i+1,1).setValue(new Date().toLocaleString());
      sheet.getRange(i+1,4).setValue(subscription);
      return respond({ success: true, message: 'تم تحديث الاشتراك' });
    }
  }
  sheet.appendRow([new Date().toLocaleString(), workerName, data.workerPhone, subscription]);
  return respond({ success: true, message: 'تم حفظ الاشتراك' });
}

// ==========================================
// 🔔 بعت Push للعامل
// ==========================================
function sendPushToWorker(workerPhone, title, body, url) {
  try {
    const phone = String(workerPhone||'').replace(/[^0-9]/g,'').slice(-10);
    if (!phone) return;

    const ss    = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName('Push Subscriptions');
    if (!sheet) return;

    const rows = sheet.getDataRange().getValues();
    let subId = null;
    for (let i = 1; i < rows.length; i++) {
      const rp = String(rows[i][2]||'').replace(/[^0-9]/g,'').slice(-10);
      if (rp === phone) {
        const sub = String(rows[i][3]||'');
        if (sub && !sub.startsWith('onesignal:') && sub.length > 10) subId = sub;
        break;
      }
    }

    const payload = subId ? {
      app_id: ONESIGNAL_APP_ID,
      include_subscription_ids: [subId],
      headings: { ar: title, en: title },
      contents: { ar: body,  en: body },
      url: 'https://mahara-24.netlify.app' + (url||'/'),
      ttl: 86400
    } : {
      app_id: ONESIGNAL_APP_ID,
      included_segments: ['Total Subscriptions'],
      headings: { ar: title, en: title },
      contents: { ar: body,  en: body },
      url: 'https://mahara-24.netlify.app' + (url||'/'),
      ttl: 86400
    };

    const res = UrlFetchApp.fetch('https://onesignal.com/api/v1/notifications', {
      method: 'post',
      headers: { 'Content-Type':'application/json', 'Authorization':'Basic '+ONESIGNAL_API_KEY },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    Logger.log('OneSignal: ' + res.getContentText());
  } catch(err) { Logger.log('Push error: '+err); }
}

// ==========================================
// حفظ تقييم + Push للعامل
// ==========================================
function saveReview(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('التقييمات');
  if (!sheet) {
    sheet = ss.insertSheet('التقييمات');
    sheet.getRange(1,1,1,6).setValues([['التاريخ','اسم العامل','هاتف العامل','المقيّم','التقييم (نجوم)','التعليق']]);
    sheet.getRange(1,1,1,6).setBackground('#f59e0b').setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('center');
  }
  sheet.appendRow([data.timestamp, data.workerName, data.workerPhone, data.reviewerName||'مستخدم', data.rating, data.comment]);

  try {
    const stars = '★'.repeat(Number(data.rating))+'☆'.repeat(5-Number(data.rating));
    sendPushToWorker(
      data.workerPhone,
      '⭐ تقييم جديد على مهارة!',
      `${data.reviewerName||'مستخدم'} قيّمك ${stars}\n"${data.comment}"`,
      '/worker-details.html'
    );
  } catch(e) {}

  return respond({ success: true, message: 'تم حفظ التقييم' });
}

// ==========================================
// حفظ حجز + Push للعامل + Push للعميل
// ==========================================
function saveBooking(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('الحجوزات');
  if (!sheet) {
    sheet = ss.insertSheet('الحجوزات');
    sheet.getRange(1,1,1,12).setValues([[
      'التاريخ','رقم الحجز','اسم العميل','تليفون العميل','واتساب العميل',
      'اسم العامل','هاتف العامل','المهنة',
      'تاريخ الموعد','وقت الموعد','نوع الشغل','العنوان والملاحظات'
    ]]);
    sheet.getRange(1,1,1,12).setBackground('#10b981').setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }

  sheet.appendRow([
    data.timestamp, data.refNum,
    data.clientName, data.clientPhone, data.clientWhatsapp||data.clientPhone,
    data.workerName, data.workerPhone, data.workerProf,
    data.bookDate, data.bookTime, data.jobType,
    data.address + (data.notes ? ' | ملاحظات: '+data.notes : '')
  ]);

  // زوّد عداد حجوزات العميل
  try {
    const cSheet = ss.getSheetByName('العملاء');
    if (cSheet) {
      const cPhone = String(data.clientPhone||'').replace(/[^0-9]/g,'').slice(-10);
      const cRows  = cSheet.getDataRange().getValues();
      for (let i = 1; i < cRows.length; i++) {
        const rp = String(cRows[i][2]||'').replace(/[^0-9]/g,'').slice(-10);
        if (rp === cPhone) {
          const cur = Number(cRows[i][4]||0);
          cSheet.getRange(i+1, 5).setValue(cur + 1);
          break;
        }
      }
    }
  } catch(e) {}

  // 🔔 Push للعامل
  try {
    sendPushToWorker(
      data.workerPhone,
      '📅 طلب حجز جديد على مهارة!',
      `${data.clientName} طلب حجز يوم ${data.bookDate} الساعة ${data.bookTime}\nنوع الشغل: ${data.jobType}`,
      '/my-bookings.html'
    );
  } catch(e) {}

  // 🔔 Push للعميل (تأكيد الحجز)
  try {
    sendPushToClient(
      data.clientPhone,
      '✅ تم تأكيد حجزك!',
      `حجزت ${data.workerName} (${data.workerProf}) يوم ${data.bookDate} الساعة ${data.bookTime}\nرقم حجزك: ${data.refNum}`,
      '/track.html'
    );
  } catch(e) {}

  return respond({ success: true, message: 'تم حفظ الحجز', refNum: data.refNum });
}

// ==========================================
// حفظ عامل جديد (بدون أي تغيير)
// ==========================================
function saveWorker(data) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('العمال')
             || SpreadsheetApp.openById(SHEET_ID).getActiveSheet();

  if (sheet.getLastRow() === 0) {
    const header = sheet.getRange(1,1,1,10);
    header.setValues([['التاريخ والوقت','الاسم','السن','المهنة','رقم الهاتف','رقم الواتساب','المحافظة','الكود','صورة الوجه الأمامي','صورة الوجه الخلفي','تاريخ الانتهاء']]);
    header.setBackground('#8b5cf6').setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('center');
  }

  const all = sheet.getDataRange().getValues();
  const dupName  = all.some((r,i) => i>0 && r[1] && r[1].toString().trim().toLowerCase()===data.name.trim().toLowerCase());
  if (dupName)  return respond({ success:false, duplicate:true, message:'الاسم مسجل مسبقاً' });

  const dupPhone = all.some((r,i) => i>0 && r[4] && r[4].toString().trim()===(data.phone||'').toString().trim());
  if (dupPhone) return respond({ success:false, duplicatePhone:true, message:'رقم التليفون ده مسجل مسبقاً' });

  const dupCode  = all.some((r,i) => i>0 && r[7] && r[7].toString().trim().toUpperCase()===(data.code||'').toString().trim().toUpperCase());
  if (dupCode)  return respond({ success:false, duplicateCode:true, message:'كود العامل مستخدم من قبل، اطلب كود جديد' });

  const actCode = (data.activationCode||'').toString().trim().toUpperCase();
  if (!actCode) return respond({ success:false, message:'🔑 كود التفعيل مطلوب' });

  const ss2 = SpreadsheetApp.openById(SHEET_ID);
  const codesSheet = ss2.getSheetByName('أكواد التفعيل');
  if (!codesSheet) return respond({ success:false, message:'⚠️ شيت أكواد التفعيل مش موجود' });

  const codesData = codesSheet.getDataRange().getValues();
  let codeRow = -1;
  for (let i = 1; i < codesData.length; i++) {
    const c    = codesData[i][0] ? codesData[i][0].toString().trim().toUpperCase() : '';
    const used = codesData[i][1] ? codesData[i][1].toString().trim() : '';
    if (c === actCode && used !== 'مستخدم') { codeRow = i+1; break; }
  }
  if (codeRow === -1) return respond({ success:false, invalidActivation:true, message:'❌ كود التفعيل غلط أو مستخدم من قبل' });

  codesSheet.getRange(codeRow,2).setValue('مستخدم');
  codesSheet.getRange(codeRow,3).setValue(new Date().toLocaleString());
  codesSheet.getRange(codeRow,4).setValue(data.name);

  let frontUrl='', backUrl='';
  try {
    const folder = getOrCreateFolder('بطاقات العمال');
    if (data.frontCard) {
      const f = folder.createFile(dataUriToBlob(data.frontCard,`front_${data.name}_${Date.now()}.jpg`));
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      frontUrl = `=HYPERLINK("${f.getUrl()}","📷 وش البطاقة")`;
    }
    if (data.backCard) {
      const b = folder.createFile(dataUriToBlob(data.backCard,`back_${data.name}_${Date.now()}.jpg`));
      b.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      backUrl = `=HYPERLINK("${b.getUrl()}","📷 ظهر البطاقة")`;
    }
  } catch(imgErr) { Logger.log('Image error: '+imgErr); }

  const expireDate = new Date();
  expireDate.setDate(expireDate.getDate()+30);
  const expireStr = Utilities.formatDate(expireDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const row = sheet.getLastRow()+1;
  sheet.getRange(row,1,1,8).setValues([[data.timestamp,data.name,data.age,data.profession,data.phone,data.whatsapp,data.governorate,data.code]]);
  if (frontUrl) sheet.getRange(row,9).setFormula(frontUrl);
  if (backUrl)  sheet.getRange(row,10).setFormula(backUrl);
  sheet.getRange(row,11).setValue(expireStr);

  return respond({ success:true, message:'تم التسجيل بنجاح', expireDate:expireStr });
}

// ==========================================
// تجديد الاشتراك (بدون تغيير)
// ==========================================
function renewSubscription(data) {
  const phone     = (data.phone||'').toString().trim();
  const code      = (data.code||'').toString().trim().toUpperCase();
  const newExpire = (data.newExpireDate||'').toString().trim();
  const wName     = (data.workerName||'').toString().trim();

  if (!phone||!newExpire) return respond({ success:false, message:'بيانات ناقصة' });

  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('العمال')||ss.getActiveSheet();
  const rows  = sheet.getDataRange().getValues();
  const cPhone= phone.replace(/[^0-9]/g,'').slice(-10);

  let found=false;
  for (let i=1;i<rows.length;i++) {
    const rp=rows[i][4]?rows[i][4].toString().trim().replace(/[^0-9]/g,'').slice(-10):'';
    if (rp===cPhone) { sheet.getRange(i+1,11).setValue(newExpire); found=true; break; }
  }
  if (!found) return respond({ success:false, message:'العامل مش موجود' });

  if (code) {
    const cSheet=ss.getSheetByName('أكواد التفعيل');
    if (cSheet) {
      const cd=cSheet.getDataRange().getValues();
      for (let i=1;i<cd.length;i++) {
        const c=cd[i][0]?cd[i][0].toString().trim().toUpperCase():'';
        if (c===code) {
          cSheet.getRange(i+1,2).setValue('مستخدم');
          cSheet.getRange(i+1,3).setValue(new Date().toLocaleString());
          cSheet.getRange(i+1,4).setValue(wName);
          break;
        }
      }
    }
  }
  return respond({ success:true, message:'تم تجديد الاشتراك', newExpireDate:newExpire });
}

// ==========================================
// باقي الدوال (بدون أي تغيير)
// ==========================================
function getWorkerBookings(phone) {
  if (!phone) return respond({ success:false, message:'مفيش رقم' });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('الحجوزات');
  if (!sheet) return respond({ success:true, bookings:[] });
  const data=sheet.getDataRange().getValues(); data.shift();
  const cPhone=phone.trim().replace(/[^0-9]/g,'').slice(-10);
  const bookings=data.filter(r=>{
    if(!r[6])return false;
    return r[6].toString().trim().replace(/[^0-9]/g,'').slice(-10)===cPhone;
  }).map(r=>({
    timestamp:r[0],refNum:r[1],clientName:r[2],clientPhone:r[3],clientWhatsapp:r[4],
    workerName:r[5],workerPhone:r[6],workerProf:r[7],bookDate:r[8],bookTime:r[9],jobType:r[10],address:r[11]
  })).reverse();
  return respond({ success:true, bookings });
}

function getWorkers() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('العمال')||ss.getSheetByName('Sheet1')||ss.getActiveSheet();
  const data=sheet.getDataRange().getValues(); data.shift();
  const workers=data.map(r=>({
    timestamp:r[0],name:r[1],age:r[2],profession:r[3],
    phone:r[4],whatsapp:r[5],governorate:r[6],code:r[7]
  })).filter(w=>w.name);
  return respond({ success:true, workers });
}

function getAllRatings() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('التقييمات');
  if (!sheet) return respond({ success:true, ratings:[] });
  const data=sheet.getDataRange().getValues(); data.shift();
  const ratings=data.map(r=>({
    timestamp:r[0],workerName:r[1],workerPhone:r[2],reviewerName:r[3],rating:r[4],comment:r[5]
  })).filter(r=>r.workerPhone);
  return respond({ success:true, ratings });
}

function getWorkerReviews(phone) {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('التقييمات');
  if (!sheet) return respond({ success:true, reviews:[] });
  const data=sheet.getDataRange().getValues(); data.shift();
  const reviews=data.filter(r=>{
    if(!r[2])return false;
    return r[2].toString().replace(/[^0-9]/g,'').slice(-10)===phone.toString().replace(/[^0-9]/g,'').slice(-10);
  }).map(r=>({
    timestamp:r[0],workerName:r[1],workerPhone:r[2],reviewerName:r[3],rating:Number(r[4]),comment:r[5]
  }));
  return respond({ success:true, reviews });
}

function checkName(name) {
  if (!name) return respond({ exists:false });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('العمال')||ss.getSheetByName('Sheet1')||ss.getActiveSheet();
  const data=sheet.getDataRange().getValues();
  const exists=data.some((r,i)=>i>0&&r[1]&&r[1].toString().trim().toLowerCase()===name.trim().toLowerCase());
  return respond({ exists });
}

function markCodeUsed(data) {
  const code=(data.code||'').toString().trim().toUpperCase();
  if (!code) return respond({ success:false });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('أكواد التفعيل');
  if (!sheet) return respond({ success:false });
  const rows=sheet.getDataRange().getValues();
  for (let i=1;i<rows.length;i++) {
    const c=rows[i][0]?rows[i][0].toString().trim().toUpperCase():'';
    if (c===code) {
      sheet.getRange(i+1,2).setValue('مستخدم');
      sheet.getRange(i+1,3).setValue(new Date().toLocaleString());
      sheet.getRange(i+1,4).setValue(data.workerName||'');
      return respond({ success:true });
    }
  }
  return respond({ success:false });
}

function checkActivationCode(code) {
  if (!code) return respond({ valid:false, message:'🔑 ادخل كود التفعيل' });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('أكواد التفعيل');
  if (!sheet) return respond({ valid:false, message:'⚠️ شيت أكواد التفعيل مش موجود' });
  const data=sheet.getDataRange().getValues();
  const clean=code.toString().trim().toUpperCase();
  for (let i=1;i<data.length;i++) {
    const c=data[i][0]?data[i][0].toString().trim().toUpperCase():'';
    const used=data[i][1]?data[i][1].toString().trim():'';
    if (c===clean) {
      if (used==='مستخدم') return respond({ valid:false, message:'❌ الكود ده اتستخدم قبل كده' });
      return respond({ valid:true, message:'✅ كود صح' });
    }
  }
  return respond({ valid:false, message:'❌ كود التفعيل غلط' });
}

function checkWorkerStatus(phone) {
  if (!phone) return respond({ status:'not_found' });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('العمال')||ss.getSheetByName('Sheet1')||ss.getActiveSheet();
  const data=sheet.getDataRange().getValues();
  const clean=phone.toString().trim().replace(/[^0-9]/g,'').slice(-10);
  for (let i=1;i<data.length;i++) {
    const rp=data[i][4]?data[i][4].toString().trim().replace(/[^0-9]/g,'').slice(-10):'';
    if (rp!==clean) continue;
    const name=data[i][1], profession=data[i][3], expireVal=data[i][10];
    if (!expireVal) return respond({ status:'active', name, profession, daysLeft:999 });
    let expireDateObj;
    if (expireVal instanceof Date) { expireDateObj=new Date(expireVal.getTime()); }
    else {
      const parts=expireVal.toString().trim().split('-');
      expireDateObj=parts.length===3 ? new Date(parseInt(parts[0]),parseInt(parts[1])-1,parseInt(parts[2])) : new Date(expireVal);
    }
    const today=new Date(); today.setHours(0,0,0,0); expireDateObj.setHours(0,0,0,0);
    const daysLeft=Math.ceil((expireDateObj-today)/(1000*60*60*24));
    return daysLeft>0
      ? respond({ status:'active',   name, profession, daysLeft, expireDate:expireVal })
      : respond({ status:'expired',  name, profession, daysLeft:0, expireDate:expireVal });
  }
  return respond({ status:'not_found' });
}

function deleteWorkerData(phone,code) {
  if (!phone) return respond({ success:false, message:'مفيش رقم' });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const cPhone=phone.toString().replace(/[^0-9]/g,'').slice(-10);
  const wSheet=ss.getSheetByName('العمال')||ss.getActiveSheet();
  const wData=wSheet.getDataRange().getValues();
  for (let i=wData.length-1;i>=1;i--) {
    const rp=wData[i][4]?wData[i][4].toString().replace(/[^0-9]/g,'').slice(-10):'';
    if (rp===cPhone) wSheet.deleteRow(i+1);
  }
  const rSheet=ss.getSheetByName('التقييمات');
  if (rSheet) {
    const rData=rSheet.getDataRange().getValues();
    for (let i=rData.length-1;i>=1;i--) {
      const rp=rData[i][2]?rData[i][2].toString().replace(/[^0-9]/g,'').slice(-10):'';
      if (rp===cPhone) rSheet.deleteRow(i+1);
    }
  }
  return respond({ success:true, message:'تم مسح بيانات العامل' });
}

function checkPhone(phone) {
  if (!phone) return respond({ exists:false });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('العمال')||ss.getSheetByName('Sheet1')||ss.getActiveSheet();
  const data=sheet.getDataRange().getValues();
  const exists=data.some((r,i)=>i>0&&r[4]&&r[4].toString().trim()===phone.trim());
  return respond({ exists });
}

function getBookingByRef(ref) {
  if (!ref) return respond({ success:false, message:'مفيش رقم حجز' });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('الحجوزات');
  if (!sheet) return respond({ success:false, message:'مفيش حجوزات' });
  const data=sheet.getDataRange().getValues();
  const clean=ref.toString().trim().toUpperCase();
  for (let i=1;i<data.length;i++) {
    const rr=data[i][1]?data[i][1].toString().trim().toUpperCase():'';
    if (rr===clean) return respond({ success:true, booking:{
      timestamp:data[i][0],refNum:data[i][1],clientName:data[i][2],clientPhone:data[i][3],
      workerName:data[i][5],workerPhone:data[i][6],workerProf:data[i][7],
      bookDate:data[i][8],bookTime:data[i][9],jobType:data[i][10],address:data[i][11]
    }});
  }
  return respond({ success:false, message:'مش لاقي الحجز' });
}

function getAllBookings() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('الحجوزات');
  if (!sheet) return respond({ success:true, bookings:[] });
  const data=sheet.getDataRange().getValues(); data.shift();
  const bookings=data.map(r=>({
    timestamp:r[0],refNum:r[1],clientName:r[2],clientPhone:r[3],clientWhatsapp:r[4],
    workerName:r[5],workerPhone:r[6],workerProf:r[7],bookDate:r[8],bookTime:r[9],jobType:r[10],address:r[11]
  })).filter(b=>b.refNum);
  return respond({ success:true, bookings });
}

function getWorkersAdmin() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('العمال')||ss.getActiveSheet();
  const data=sheet.getDataRange().getValues(); data.shift();
  const workers=data.map(r=>({
    timestamp:r[0],name:r[1],age:r[2],profession:r[3],phone:r[4],
    whatsapp:r[5],governorate:r[6],code:r[7],expireDate:r[10]?r[10].toString():''
  })).filter(w=>w.name);
  return respond({ success:true, workers });
}

function getCodes() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('أكواد التفعيل');
  if (!sheet) return respond({ success:true, codes:[] });
  const data=sheet.getDataRange().getValues(); data.shift();
  const codes=data.map(r=>({
    code:r[0]?r[0].toString().trim():'',
    used:r[1]?r[1].toString().trim():'',
    date:r[2]?r[2].toString():'',
    usedBy:r[3]?r[3].toString():''
  })).filter(c=>c.code);
  return respond({ success:true, codes });
}

function addActivationCode(data) {
  const code=(data.code||'').toString().trim().toUpperCase();
  if (!code) return respond({ success:false, message:'كود فاضي' });
  const ss=SpreadsheetApp.openById(SHEET_ID);
  let sheet=ss.getSheetByName('أكواد التفعيل');
  if (!sheet) {
    sheet=ss.insertSheet('أكواد التفعيل');
    sheet.getRange(1,1,1,4).setValues([['الكود','الحالة','التاريخ','اسم العامل']]);
    sheet.getRange(1,1,1,4).setBackground('#8b5cf6').setFontColor('#fff').setFontWeight('bold');
  }
  const rows=sheet.getDataRange().getValues();
  for (let i=1;i<rows.length;i++) {
    if (rows[i][0]&&rows[i][0].toString().trim().toUpperCase()===code)
      return respond({ success:false, message:'الكود موجود' });
  }
  sheet.appendRow([code,'','','']);
  return respond({ success:true, message:'تم إضافة الكود' });
}

function extendWorker(data) {
  return renewSubscription({ phone:data.phone||'', newExpireDate:data.newExpireDate||'', workerName:data.workerName||'', code:'' });
}

// ==========================================
// 🔔 تذكير العمال المنتهي اشتراكهم (Time Trigger)
// ==========================================
function checkExpiringWorkers() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('العمال')||ss.getActiveSheet();
  const rows=sheet.getDataRange().getValues();
  const today=new Date(); today.setHours(0,0,0,0);
  let notified=0;

  for (let i=1;i<rows.length;i++) {
    const name=rows[i][1]?rows[i][1].toString().trim():'';
    const phone=rows[i][4]?rows[i][4].toString().trim():'';
    const expireVal=rows[i][10];
    if (!name||!phone||!expireVal) continue;

    let expireDate;
    if (expireVal instanceof Date) { expireDate=new Date(expireVal.getTime()); }
    else {
      const parts=expireVal.toString().trim().split('-');
      expireDate=parts.length===3?new Date(parseInt(parts[0]),parseInt(parts[1])-1,parseInt(parts[2])):new Date(expireVal);
    }
    expireDate.setHours(0,0,0,0);
    const daysLeft=Math.ceil((expireDate-today)/(1000*60*60*24));

    if (daysLeft>0&&daysLeft<=3) {
      sendPushToWorker(phone, '⏰ اشتراكك هينتهي قريباً!',
        daysLeft===1 ? `${name}، اشتراكك هينتهي بكره! جدده دلوقتي.` : `${name}، اشتراكك هينتهي بعد ${daysLeft} أيام. جدده قبل ما تفوتك!`,
        '/my-account.html');
      notified++;
    }
    if (daysLeft===0) {
      sendPushToWorker(phone,'🔴 انتهى اشتراكك!',`${name}، اشتراكك انتهى النهارده. جدده فوراً!`,'/my-account.html');
      notified++;
    }
  }
  Logger.log('checkExpiringWorkers done. Notified: '+notified);
  return notified;
}

// ==========================================
// 🔔 تذكير العملاء بالمواعيد القادمة (جديد)
// بيتشغل تلقائياً كل يوم الساعة 8 الصبح
// ==========================================
function remindClientsOfBookings() {
  const ss=SpreadsheetApp.openById(SHEET_ID);
  const sheet=ss.getSheetByName('الحجوزات');
  if (!sheet) return 0;

  const rows=sheet.getDataRange().getValues(); rows.shift();
  const tomorrow=new Date();
  tomorrow.setDate(tomorrow.getDate()+1);
  const tomorrowStr=Utilities.formatDate(tomorrow, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  let notified=0;
  rows.forEach(r => {
    const bookDate=r[8]?r[8].toString().trim():'';
    if (!bookDate||!bookDate.includes(tomorrowStr.slice(0,7))) return;
    if (bookDate!==tomorrowStr) return;

    const clientPhone=r[3]?r[3].toString():'';
    const clientName=r[2]?r[2].toString():'';
    const workerName=r[5]?r[5].toString():'';
    const bookTime=r[9]?r[9].toString():'';
    const refNum=r[1]?r[1].toString():'';

    if (!clientPhone) return;

    sendPushToClient(
      clientPhone,
      '📅 تذكير بموعدك بكره!',
      `${clientName}، عندك موعد بكره مع ${workerName} الساعة ${bookTime}\nرقم الحجز: ${refNum}`,
      '/track.html'
    );
    notified++;
  });

  Logger.log('remindClientsOfBookings done. Notified: '+notified);
  return notified;
}

// ==========================================
// إعداد التريجرز التلقائية (شغّلها مرة واحدة)
// ==========================================
function setupAllTriggers() {
  // امسح القديم
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['checkExpiringWorkers','remindClientsOfBookings'].includes(t.getHandlerFunction()))
      ScriptApp.deleteTrigger(t);
  });

  // عمال — كل يوم 9 ص
  ScriptApp.newTrigger('checkExpiringWorkers').timeBased().everyDays(1).atHour(9).create();
  // عملاء — كل يوم 8 ص
  ScriptApp.newTrigger('remindClientsOfBookings').timeBased().everyDays(1).atHour(8).create();

  Logger.log('✅ All triggers set!');
}

// ==========================================
// ✅ تحديث حالة الحجز (قبول / رفض / مكتمل / ملغي)
// ==========================================
function updateBookingStatus(data) {
  const ref    = (data.refNum || '').toString().trim().toUpperCase();
  const status = (data.status || '').toString().trim();
  const workerPhone = (data.workerPhone || '').toString().replace(/[^0-9]/g,'').slice(-10);

  if (!ref || !status) return respond({ success:false, message:'بيانات ناقصة' });

  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('الحجوزات');
  if (!sheet) return respond({ success:false, message:'مفيش حجوزات' });

  const rows = sheet.getDataRange().getValues();

  // لو مفيش عمود الحالة — أضفه
  let statusCol = 13; // العمود M (index 12)
  if (rows[0].length < 13) {
    sheet.getRange(1, 13).setValue('الحالة');
    sheet.getRange(1, 13).setBackground('#6366f1').setFontColor('#fff').setFontWeight('bold');
  }

  for (let i = 1; i < rows.length; i++) {
    const rowRef = rows[i][1] ? rows[i][1].toString().trim().toUpperCase() : '';
    const rowWorkerPhone = rows[i][6] ? rows[i][6].toString().replace(/[^0-9]/g,'').slice(-10) : '';

    if (rowRef === ref && rowWorkerPhone === workerPhone) {
      sheet.getRange(i + 1, 13).setValue(status);

      // 🔔 Push للعميل عند القبول أو الرفض
      const clientPhone = rows[i][3] ? rows[i][3].toString() : '';
      const clientName  = rows[i][2] ? rows[i][2].toString() : '';
      const workerName  = rows[i][5] ? rows[i][5].toString() : '';
      const bookDate    = rows[i][8] ? rows[i][8].toString() : '';
      const bookTime    = rows[i][9] ? rows[i][9].toString() : '';

      if (clientPhone) {
        if (status === 'مقبول') {
          sendPushToClient(clientPhone, '✅ تم قبول حجزك!',
            `${workerName} قبل حجزك يوم ${bookDate} الساعة ${bookTime}. استعد! 🎉`,
            '/track.html');
        } else if (status === 'مرفوض') {
          sendPushToClient(clientPhone, '❌ تم رفض الحجز',
            `${workerName} مش متاح في الموعد ده. احجز مع حرفي تاني.`,
            '/index.html');
        } else if (status === 'مكتمل') {
          sendPushToClient(clientPhone, '🌟 الشغل اتخلص!',
            `قيّم تجربتك مع ${workerName} — رأيك مهم جداً`,
            '/worker-details.html');
        }
      }

      return respond({ success:true, status, message:'تم تحديث الحالة' });
    }
  }

  return respond({ success:false, message:'الحجز مش موجود' });
}

// ==========================================
// ✅ التحقق إن العميل حجز فعلاً قبل التقييم
// ==========================================
function checkClientBooked(clientPhone, workerPhone) {
  if (!clientPhone || !workerPhone) return respond({ booked:false });

  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('الحجوزات');
  if (!sheet) return respond({ booked:false });

  const rows = sheet.getDataRange().getValues();
  const cPhone = clientPhone.toString().replace(/[^0-9]/g,'').slice(-10);
  const wPhone = workerPhone.toString().replace(/[^0-9]/g,'').slice(-10);

  for (let i = 1; i < rows.length; i++) {
    const rc = rows[i][3] ? rows[i][3].toString().replace(/[^0-9]/g,'').slice(-10) : '';
    const rw = rows[i][6] ? rows[i][6].toString().replace(/[^0-9]/g,'').slice(-10) : '';
    if (rc === cPhone && rw === wPhone) {
      return respond({ booked:true, bookingRef: rows[i][1] || '' });
    }
  }

  return respond({ booked:false });
}

// ==========================================
// ✅ العروض — إضافة وجلب وحذف
// ==========================================
function addOffer(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('العروض');
  if (!sheet) {
    sheet = ss.insertSheet('العروض');
    sheet.getRange(1,1,1,7).setValues([[
      'التاريخ','اسم العامل','هاتف العامل','المهنة','العرض','السعر','ينتهي في'
    ]]);
    sheet.getRange(1,1,1,7).setBackground('#f59e0b').setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }

  const phone = (data.workerPhone||'').toString().replace(/[^0-9]/g,'').slice(-10);

  // لو عنده عرض قديم — شيله الأول
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    const rp = rows[i][2] ? rows[i][2].toString().replace(/[^0-9]/g,'').slice(-10) : '';
    if (rp === phone) sheet.deleteRow(i + 1);
  }

  // تاريخ انتهاء العرض — بعد 24 ساعة
  const expires = new Date();
  expires.setHours(expires.getHours() + 24);
  const expiresStr = Utilities.formatDate(expires, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

  sheet.appendRow([
    new Date().toLocaleString(),
    data.workerName || '',
    data.workerPhone || '',
    data.profession  || '',
    data.offerText   || '',
    data.price       || '',
    expiresStr
  ]);

  return respond({ success:true, message:'تم إضافة العرض', expires:expiresStr });
}

function deleteOffer(data) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('العروض');
  if (!sheet) return respond({ success:true });

  const phone = (data.workerPhone||'').toString().replace(/[^0-9]/g,'').slice(-10);
  const rows  = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    const rp = rows[i][2] ? rows[i][2].toString().replace(/[^0-9]/g,'').slice(-10) : '';
    if (rp === phone) sheet.deleteRow(i + 1);
  }
  return respond({ success:true });
}

function getOffers(profession) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('العروض');
  if (!sheet) return respond({ success:true, offers:[] });

  const now  = new Date();
  const rows = sheet.getDataRange().getValues();
  rows.shift();

  const offers = rows
    .filter(r => {
      if (!r[4]) return false;
      // تحقق من تاريخ الانتهاء
      try {
        const exp = new Date(r[6]);
        if (exp < now) return false;
      } catch { return false; }
      if (profession && profession !== 'all' && r[3] !== profession) return false;
      return true;
    })
    .map(r => ({
      workerName: r[1], workerPhone: r[2], profession: r[3],
      offerText: r[4], price: r[5], expires: r[6]
    }));

  return respond({ success:true, offers });
}

function getAllOffers() {
  return getOffers('all');
}

// ==========================================
// دوال مساعدة
// ==========================================
function respond(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function dataUriToBlob(dataUri,filename) {
  const parts=dataUri.split(',');
  const mime=parts[0].match(/:(.*?);/)[1];
  const raw=Utilities.base64Decode(parts[1]);
  return Utilities.newBlob(raw,mime,filename);
}
function getOrCreateFolder(name) {
  const f=DriveApp.getFoldersByName(name);
  return f.hasNext()?f.next():DriveApp.createFolder(name);
}
function doOptions(e) {
  return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.JSON);
}
function testSendPush() {
  const res=UrlFetchApp.fetch('https://onesignal.com/api/v1/notifications',{
    method:'post',
    headers:{'Content-Type':'application/json','Authorization':'Basic '+ONESIGNAL_API_KEY},
    payload:JSON.stringify({
      app_id:ONESIGNAL_APP_ID,
      include_subscription_ids:['c978eb64-16ec-4711-a5c6-5626ec3bcbf9'],
      headings:{ar:'🔔 تجربة مهارة',en:'Test'},
      contents:{ar:'إشعار تجريبي - لو وصل يبقي شغال! 🎉',en:'Test'}
    }),
    muteHttpExceptions:true
  });
  Logger.log('Status: '+res.getResponseCode()+' | '+res.getContentText());
}
