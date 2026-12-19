// ============================================================================
// GOOGLE APPS SCRIPT DATABASE BACKEND FOR DHU AL-FIQAR HOTEL (فندق ذو الفقار)
// جدول حجوزات الباصات - النجف الأشرف
// ============================================================================
// خطوات التفعيل لربط المزامنة السحابية بين الأجهزة:
// 1. أنشئ ملف Google Sheets جديداً باسم: فندق ذو الفقار - جدول الباصات
// 2. من القائمة العلوية اختر: Extensions (الإضافات) > Apps Script
// 3. امسح أي كود موجود والصق هذا الكود بالكامل ثم اضغط حفظ (Ctrl+S)
// 4. اضغط Deploy (نشر) > New deployment (نشر جديد)
// 5. اختر النوع: Web app (تطبيق ويب)
//    - Execute as (التنفيذ بصفتي): Me
//    - Who has access (من لديه صلاحية الوصول): Anyone (الجميع)
// 6. انسخ رابط Web app (ينتهي بـ /exec) وضعه في إعدادات الجدول داخل الموقع
//    (لوحة الإدارة -> إعدادات الجدول والباصات -> رابط المزامنة السحابية)
// ============================================================================

const SHEET_NAME = 'BusSync';
const DATA_KEY = 'dhulfiqar_bus_sync_v1';
const CHUNK_SIZE = 40000; // أقل من حد خلية جوجل شيت (50,000 حرف) لضمان عدم الفشل مستقبلاً

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getBusData';

    if (action === 'getBusData' || action === 'getSettings' || action === 'getBusSync') {
      return handleGetBusData(action);
    }

    return createResponse('error', 'Action not found or invalid GET request.');
  } catch (err) {
    return createResponse('error', 'GET exception: ' + err.toString());
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var bodyStr = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var requestData = JSON.parse(bodyStr);
    var action = requestData.action;

    if (action === 'saveBusData') {
      return handleSaveBusData(requestData.data);
    }
    if (action === 'saveBusSync') {
      var syncPayload = (typeof requestData.payload === 'string') ? JSON.parse(requestData.payload) : (requestData.payload || requestData.data);
      return handleSaveBusData(syncPayload);
    }
    if (action === 'saveImages' && requestData.images) {
      var payload = requestData.images[DATA_KEY] || requestData.images.bus_sync_v1 || requestData.images;
      return handleSaveBusData(payload);
    }

    return createResponse('error', 'Action not found or invalid POST request.');
  } catch (err) {
    return createResponse('error', 'POST exception: ' + err.toString());
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

function handleGetBusData(action) {
  var payload = readChunkedJson(DATA_KEY);

  if (action === 'getSettings') {
    var wrapped = {};
    wrapped[DATA_KEY] = payload;
    return createResponse('success', [
      { key: 'dhulfiqar_bus_sync', value: wrapped }
    ]);
  }

  if (action === 'getBusSync') {
    if (!payload) {
      return createResponse('success', { format: 'empty', payload: null });
    }
    return createResponse('success', { format: 'chunked', payload: JSON.stringify(payload) });
  }

  return createResponse('success', payload);
}

function handleSaveBusData(dataObj) {
  if (typeof dataObj === 'string') {
    try {
      dataObj = JSON.parse(dataObj);
    } catch (_) {}
  }
  if (!dataObj || typeof dataObj !== 'object') {
    return createResponse('error', 'Bus sync data is missing.');
  }

  var info = writeChunkedJson(DATA_KEY, dataObj);
  return createResponse('success', 'تم حفظ بيانات فندق ذو الفقار سحابياً بنجاح (' + info.chunks + ' جزء / ' + info.length + ' حرف).');
}

function getOrCreateSyncSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['key', 'chunk_index', 'value', 'updated_at']);
    sheet.getRange('A1:D1').setFontWeight('bold');
  }
  return sheet;
}

function readChunkedJson(key) {
  var sheet = getOrCreateSyncSheet();
  var values = sheet.getDataRange().getValues();
  var chunks = [];

  for (var i = 1; i < values.length; i++) {
    if (values[i][0] === key) {
      chunks.push({
        idx: Number(values[i][1]) || 0,
        val: String(values[i][2] || '')
      });
    }
  }

  if (chunks.length === 0) return null;

  chunks.sort(function(a, b) { return a.idx - b.idx; });
  var raw = chunks.map(function(c) { return c.val; }).join('');
  try {
    return JSON.parse(raw);
  } catch (err) {
    return null;
  }
}

function writeChunkedJson(key, obj) {
  var sheet = getOrCreateSyncSheet();
  var jsonStr = (typeof obj === 'string') ? obj : JSON.stringify(obj);
  var nowIso = new Date().toISOString();

  var parts = [];
  for (var i = 0; i < jsonStr.length; i += CHUNK_SIZE) {
    parts.push(jsonStr.slice(i, i + CHUNK_SIZE));
  }
  if (parts.length === 0) parts.push('{}');

  var rows = parts.map(function(part, idx) {
    return [key, idx, part, nowIso];
  });

  // جمع الصفوف الأخرى (إن وجدت) ثم كتابة جميع الأجزاء دفعة واحدة بدون حذف بطيء متكرر
  var values = sheet.getDataRange().getValues();
  var otherRows = [];
  for (var r = 1; r < values.length; r++) {
    if (values[r][0] && values[r][0] !== key) {
      otherRows.push(values[r]);
    }
  }

  var allRows = otherRows.concat(rows);
  var existingLastRow = sheet.getLastRow();
  if (allRows.length > 0) {
    sheet.getRange(2, 1, allRows.length, 4).setValues(allRows);
  }
  if (existingLastRow > allRows.length + 1) {
    sheet.getRange(allRows.length + 2, 1, existingLastRow - (allRows.length + 1), 4).clearContent();
  }

  return { chunks: parts.length, length: jsonStr.length };
}

function createResponse(status, payload) {
  var out = { status: status };
  if (status === 'success') {
    out.data = payload;
  } else {
    out.message = payload;
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
