export const DEFAULT_APPS_SCRIPT_URL =
  'https://script.google.com/macros/s/AKfycbwBgKWZrgLABd9E6ENSiKcVjlHwm4z1tIC3DAQWPosDpxNO3Eq4pKNtt83MXKJ9GaDY/exec';

export function cleanAppsScriptUrl(raw: string): string {
  return String(raw || '')
    .replace(/[\u200B-\u200D\uFEFF\s]+/g, '')
    .trim();
}

export function isValidAppsScriptUrl(rawUrl: string): boolean {
  const cleaned = cleanAppsScriptUrl(rawUrl);
  return /^https:\/\/script\.google\.com\/(?:a\/[^/]+\/)?macros\/s\/[A-Za-z0-9_-]+\/exec\/?(\?.*)?$/.test(
    cleaned,
  );
}

export const APPS_SCRIPT_CODE = `// 1. Atur sandi masuk web di Script Properties (ACCESS_PASSWORD) atau ubah variabel di bawah ini:
var ACCESS_PASSWORD = 'GANTI_SANDI_ANDA';
// 2. Untuk fitur Input Teks AI, tambahkan GEMINI_API_KEY di Project Settings > Script Properties.
// 3. Setelah tempel kode ini, pilih fungsi "izinkanAksesAI" lalu klik Run (1x) untuk memberi izin UrlFetchApp.

function izinkanAksesAI() {
  SpreadsheetApp.getActiveSpreadsheet().getName();
  UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });
  Logger.log('Izin SpreadsheetApp dan UrlFetchApp aktif.');
}

var DEFAULT_SESSION_MINUTES = 60; // 1 jam
var MIN_SESSION_MINUTES = 5;
var MAX_SESSION_MINUTES = 10080; // 7 hari

function normalizeSessionMinutes(raw) {
  var num = Number(raw);
  if (!isFinite(num) || num <= 0) return null;
  var rounded = Math.round(num);
  if (rounded < MIN_SESSION_MINUTES) return MIN_SESSION_MINUTES;
  if (rounded > MAX_SESSION_MINUTES) return MAX_SESSION_MINUTES;
  return rounded;
}

function getConfiguredSessionMinutes(overrideRaw) {
  var fromReq = normalizeSessionMinutes(overrideRaw);
  if (fromReq !== null) return fromReq;
  var propMin = PropertiesService.getScriptProperties().getProperty('SESSION_TTL_MINUTES');
  var fromProp = normalizeSessionMinutes(propMin);
  if (fromProp !== null) return fromProp;
  return DEFAULT_SESSION_MINUTES;
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getConfiguredPassword() {
  var propPass = PropertiesService.getScriptProperties().getProperty('ACCESS_PASSWORD');
  if (propPass && String(propPass).trim() !== '') {
    return String(propPass).trim();
  }
  return String(ACCESS_PASSWORD || '').trim();
}

function getGeminiApiKey() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  return key ? String(key).trim() : '';
}

function getSessionSecret() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('SESSION_SECRET');
  if (!secret || String(secret).length < 16) {
    secret = Utilities.getUuid() + '-' + Utilities.getUuid();
    props.setProperty('SESSION_SECRET', secret);
  }
  return secret;
}

function toBase64Url(bytes) {
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
}

function constantTimeEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) {
    return false;
  }
  var diff = 0;
  for (var i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function signSessionToken(expiresAt) {
  var payloadObj = { exp: expiresAt, nonce: Utilities.getUuid() };
  var payloadBytes = Utilities.newBlob(JSON.stringify(payloadObj)).getBytes();
  var payloadB64 = toBase64Url(payloadBytes);
  var sigBytes = Utilities.computeHmacSha256Signature(payloadB64, getSessionSecret());
  var sigB64 = toBase64Url(sigBytes);
  return payloadB64 + '.' + sigB64;
}

function verifySessionToken(token) {
  if (!token || typeof token !== 'string') return null;
  var parts = token.split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1]) return null;
  var expectedBytes = Utilities.computeHmacSha256Signature(parts[0], getSessionSecret());
  var expectedSig = toBase64Url(expectedBytes);
  if (!constantTimeEqual(parts[1], expectedSig)) return null;
  try {
    var jsonStr = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    var parsed = JSON.parse(jsonStr);
    if (typeof parsed.exp !== 'number' || Date.now() >= parsed.exp) {
      return null;
    }
    return { expiresAt: parsed.exp };
  } catch (err) {
    return null;
  }
}

function parseRowValues(row, isExpense) {
  var dateStr = String(row[0] || '').trim();
  var dateVal = dateStr;
  var m = dateStr.match(/^(\\d{4})-(\\d{2})-(\\d{2})$/);
  if (m) {
    dateVal = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  }
  if (isExpense) {
    return [dateVal, String(row[1] || ''), String(row[2] || ''), Number(row[3]) || 0];
  }
  return [dateVal, String(row[1] || ''), Number(row[2]) || 0];
}

function findSheet(ss, name) {
  var exact = ss.getSheetByName(name);
  if (exact) return exact;
  var lower = String(name || '').toLowerCase();
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase() === lower) return sheets[i];
  }
  return null;
}

function readSheetDisplayRows(ss, sheetName, colCount) {
  var sheet = findSheet(ss, sheetName);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];
  return sheet.getRange(1, 1, lastRow, colCount).getDisplayValues();
}

function readTopSheetDisplayRows(ss, sheetName, colCount, maxRows) {
  var sheet = findSheet(ss, sheetName);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];
  var count = maxRows && lastRow > maxRows ? maxRows : lastRow;
  return sheet.getRange(1, 1, count, colCount).getDisplayValues();
}

var LOG_SHEET_NAME = 'LogData';
var LOG_DATA_HEADERS = [
  'Waktu',
  'Aksi',
  'Sheet Target',
  'Baris / Target',
  'Data Sebelumnya',
  'Data Sesudahnya',
  'Ringkasan Perubahan',
  'Status & Sumber'
];

function safeLogCellText(val) {
  var s = String(val === undefined || val === null ? '' : val).trim();
  if (!s) return '(kosong)';
  if (/^[=+@-]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function formatLogCurrency(num) {
  var n = Math.round(Number(num) || 0);
  var abs = Math.abs(n);
  var str = String(abs);
  var out = '';
  while (str.length > 3) {
    out = '.' + str.slice(-3) + out;
    str = str.slice(0, -3);
  }
  out = str + out;
  return (n < 0 ? '-Rp' : 'Rp') + out;
}

function parseLogAmount(raw) {
  var s = String(raw || '').replace(/rp|idr|\\s+/gi, '').trim();
  if (!s) return 0;
  if (/^\\d{1,3}(\\.\\d{3})+(,\\d+)?$/.test(s)) {
    s = s.replace(/\\./g, '').replace(',', '.');
  } else if (/^\\d{1,3}(,\\d{3})+(\\.\\d+)?$/.test(s)) {
    s = s.replace(/,/g, '');
  } else if (/^\\d+,\\d{1,2}$/.test(s)) {
    s = s.replace(',', '.');
  } else {
    var dots = (s.match(/\\./g) || []).length;
    var commas = (s.match(/,/g) || []).length;
    if (dots > 1) s = s.replace(/\\./g, '');
    if (commas > 1) s = s.replace(/,/g, '');
    s = s.replace(/,/g, '');
  }
  var n = Number(s);
  return isFinite(n) ? Math.round(Math.abs(n)) : 0;
}

function normalizeLogDate(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var iso = s.match(/^(\\d{4})[-/](\\d{1,2})[-/](\\d{1,2})/);
  if (iso) {
    var mm1 = ('0' + Number(iso[2])).slice(-2);
    var dd1 = ('0' + Number(iso[3])).slice(-2);
    return iso[1] + '-' + mm1 + '-' + dd1;
  }
  var dmy = s.match(/^(\\d{1,2})[-/](\\d{1,2})[-/](\\d{2,4})/);
  if (dmy) {
    var day = Number(dmy[1]);
    var mon = Number(dmy[2]);
    var yr = Number(dmy[3]);
    if (yr < 100) yr += 2000;
    if (mon > 12 && day <= 12) {
      var tmp = day;
      day = mon;
      mon = tmp;
    }
    return yr + '-' + ('0' + mon).slice(-2) + '-' + ('0' + day).slice(-2);
  }
  return s;
}

function formatTxLogSnapshot(isExpense, dateVal, descVal, catVal, amtVal) {
  var d = dateVal || '(kosong)';
  var k = descVal || '(kosong)';
  var nom = formatLogCurrency(amtVal);
  if (isExpense) {
    return 'Tanggal: ' + d + ' | Keterangan: ' + k + ' | Kategori: ' + (catVal || '(kosong)') + ' | Nominal: ' + nom;
  }
  return 'Tanggal: ' + d + ' | Keterangan: ' + k + ' | Nominal: ' + nom;
}

function ensureLogDataSheet(ss) {
  var logSheet = findSheet(ss, LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET_NAME);
  }
  var lastRow = logSheet.getLastRow();
  var needsHeader = lastRow < 1;
  if (!needsHeader) {
    var firstRow = logSheet.getRange(1, 1, 1, LOG_DATA_HEADERS.length).getDisplayValues()[0] || [];
    var hasAnyHeaderText = false;
    for (var h = 0; h < firstRow.length; h++) {
      if (String(firstRow[h] || '').trim() !== '') {
        hasAnyHeaderText = true;
        break;
      }
    }
    if (!hasAnyHeaderText) {
      needsHeader = true;
    }
  }
  if (needsHeader) {
    var headerRange = logSheet.getRange(1, 1, 1, LOG_DATA_HEADERS.length);
    headerRange.setValues([LOG_DATA_HEADERS]);
    headerRange
      .setFontWeight('bold')
      .setBackground('#F1F5F9')
      .setFontColor('#0F172A')
      .setVerticalAlignment('middle');
    logSheet.setFrozenRows(1);
    var colWidths = [155, 135, 155, 130, 320, 320, 320, 170];
    for (var w = 0; w < colWidths.length; w++) {
      logSheet.setColumnWidth(w + 1, colWidths[w]);
    }
  } else if (logSheet.getFrozenRows() < 1) {
    logSheet.setFrozenRows(1);
  }
  return logSheet;
}

function appendLogDataEntries(ss, entries) {
  if (!Array.isArray(entries) || entries.length === 0) return;
  try {
    var targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
    var logSheet = ensureLogDataSheet(targetSs);
    var tz = targetSs.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Jakarta';
    var timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    var rowsToInsert = [];
    for (var i = 0; i < entries.length; i++) {
      var item = entries[i] || {};
      rowsToInsert.push([
        timestamp,
        safeLogCellText(item.action || 'Perubahan Data'),
        safeLogCellText(item.sheetTarget || '-'),
        safeLogCellText(item.rowTarget || '-'),
        safeLogCellText(item.previousData || '(tidak ada)'),
        safeLogCellText(item.newData || '(tidak ada)'),
        safeLogCellText(item.summary || '-'),
        safeLogCellText(item.statusSource || 'Berhasil · Web App BukuKas')
      ]);
    }

    logSheet.insertRowsAfter(1, rowsToInsert.length);
    var insertRange = logSheet.getRange(2, 1, rowsToInsert.length, LOG_DATA_HEADERS.length);
    insertRange.setValues(rowsToInsert);
    insertRange
      .setFontWeight('normal')
      .setBackground(null)
      .setFontColor('#0F172A')
      .setVerticalAlignment('top')
      .setWrap(true);
  } catch (logErr) {
    Logger.log('Gagal menulis LogData: ' + String((logErr && logErr.message) || logErr));
  }
}

function getCategoryIconsMap() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty('CATEGORY_ICONS_JSON');
    if (!raw) return {};
    var parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

function setCategoryIconInProps(name, iconKey, oldName, hasExplicitIcon) {
  var map = getCategoryIconsMap();
  var normNew = String(name || '').trim().toLowerCase();
  var normOld = String(oldName || '').trim().toLowerCase();
  var prevIcon = (normOld && map[normOld]) || (normNew && map[normNew]) || '';
  var migrated = normOld && normOld !== normNew && map[normOld] ? map[normOld] : '';
  if (normOld && normOld !== normNew) {
    delete map[normOld];
  }
  var nextIcon = prevIcon;
  if (hasExplicitIcon) {
    var cleanIcon = String(iconKey || '').trim().slice(0, 60);
    if (normNew) {
      if (cleanIcon) {
        map[normNew] = cleanIcon;
      } else {
        delete map[normNew];
      }
    }
    nextIcon = cleanIcon;
  } else if (migrated && normNew) {
    map[normNew] = migrated;
    nextIcon = migrated;
  }
  PropertiesService.getScriptProperties().setProperty('CATEGORY_ICONS_JSON', JSON.stringify(map));
  return { prevIcon: prevIcon, nextIcon: nextIcon };
}

function normalizeParsedItem(raw, categoryNames, fallbackDate) {
  var rawType = String((raw && raw.type) || '').toLowerCase().trim();
  var type = rawType === 'pemasukan' ? 'pemasukan' : 'pengeluaran';
  var amountNum = Number(raw && raw.amount);
  if (!isFinite(amountNum) || amountNum <= 0) return null;

  var candidateDate = String((raw && raw.date) || '').trim();
  var date = /^\\d{4}-\\d{2}-\\d{2}$/.test(candidateDate) ? candidateDate : fallbackDate;

  var matchedCategory = '';
  if (type === 'pengeluaran') {
    var rawCategory = String((raw && raw.category) || '').trim();
    if (categoryNames.length > 0) {
      for (var i = 0; i < categoryNames.length; i++) {
        if (categoryNames[i].toLowerCase() === rawCategory.toLowerCase()) {
          matchedCategory = categoryNames[i];
          break;
        }
      }
      if (!matchedCategory && rawCategory) {
        for (var j = 0; j < categoryNames.length; j++) {
          var catLower = categoryNames[j].toLowerCase();
          var rawLower = rawCategory.toLowerCase();
          if (catLower.indexOf(rawLower) !== -1 || rawLower.indexOf(catLower) !== -1) {
            matchedCategory = categoryNames[j];
            break;
          }
        }
      }
      if (!matchedCategory) {
        matchedCategory = categoryNames[0];
      }
    } else {
      matchedCategory = rawCategory || 'Lainnya';
    }
  }

  var description = String((raw && raw.description) || '').trim() || 'Transaksi';
  var note = String((raw && raw.note) || '').trim();

  var result = {
    type: type,
    date: date,
    category: matchedCategory,
    amount: Math.round(amountNum),
    description: description
  };
  if (note) result.note = note;
  return result;
}

function handleParseTransactions(body) {
  var apiKey = getGeminiApiKey();
  if (!apiKey) {
    return jsonOutput({
      ok: false,
      error: 'GEMINI_API_KEY belum diatur di Apps Script (Project Settings > Script Properties).'
    });
  }

  var text = String(body.text || '').trim();
  if (!text) {
    return jsonOutput({ ok: false, error: 'Teks transaksi tidak boleh kosong.' });
  }

  var rawRules = Array.isArray(body.categoryRules) ? body.categoryRules : [];
  var categoryRules = [];
  var categoryNames = [];
  for (var i = 0; i < rawRules.length; i++) {
    var rName = String((rawRules[i] && rawRules[i].name) || '').trim();
    var rGuide = String((rawRules[i] && rawRules[i].guide) || '').trim();
    if (rName) {
      categoryRules.push({ name: rName, guide: rGuide });
      categoryNames.push(rName);
    }
  }

  var refDate = String(body.referenceDate || '').trim();
  if (!/^\\d{4}-\\d{2}-\\d{2}$/.test(refDate)) {
    refDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  }

  var rulesLines = [];
  if (categoryRules.length > 0) {
    for (var k = 0; k < categoryRules.length; k++) {
      rulesLines.push((k + 1) + '. "' + categoryRules[k].name + '" — Acuan Kolom B: ' + (categoryRules[k].guide || '(gunakan makna nama kategori)'));
    }
  } else {
    rulesLines.push('1. "Lainnya" — Acuan Kolom B: pengeluaran umum');
  }

  var systemInstruction = [
    'Kamu adalah asisten pencatat keuangan pribadi berbahasa Indonesia yang sangat teliti.',
    'Tugasmu mengekstrak catatan transaksi bebas pengguna menjadi daftar transaksi JSON yang siap disimpan ke Google Sheets.',
    '',
    'Aturan wajib:',
    '1. Jenis transaksi (type): pilih "pengeluaran" atau "pemasukan". Jika tidak disebut jelas, anggap "pengeluaran".',
    '2. Kategori (category) — BACA KONTEKS PENERIMA & TUJUAN DENGAN TELITI:',
    '   - Evaluasi SETIAP transaksi secara terpisah; jangan menyamakan kategori transaksi kedua dengan transaksi pertama.',
    '   - Untuk "pengeluaran": WAJIB pilih PERSIS salah satu nama kategori dari KOLOM A sheet "KATEGORI" berdasarkan kecocokan paling spesifik dengan Kolom A dan Acuan Kolom B.',
    '   - ATURAN PRIORITAS PENERIMA/TUJUAN: Jika catatan menyebut penerima atau peruntukan khusus (contoh: "untuk bapak", "buat ibu", "untuk orang tua", "untuk keluarga", "buat anak/adik/kakak/istri/suami", "untuk teman", "kado", "sedekah/donasi"), PRIORITASKAN kategori yang sesuai dengan penerima/tujuan tersebut (misalnya kategori Orang Tua & Keluarga) di atas jenis barangnya (meskipun barangnya makanan/minuman/belanja).',
    '   - Contoh penting: "nasi goreng untuk bapak olean rp9.000" -> penerimanya adalah bapak, sehingga JANGAN dimasukkan ke pengeluaran/makan pribadi jika ada kategori keluarga/orang tua di Kolom A; pilih kategori keluarga/orang tua tersebut.',
    '   - Jika tidak ada penerima/tujuan khusus, baru cocokkan berdasarkan jenis barang/aktivitas dengan Kolom B.',
    '   - Jangan pernah membuat nama kategori baru di luar daftar Kolom A.',
    '   - Untuk "pemasukan": isi category dengan string kosong "".',
    '3. Nominal (amount) & Perhitungan Jumlah:',
    '   - Tafsirkan angka dan singkatan Rupiah Indonesia secara tepat ("3rb"/"3k" -> 3000, "10.000"/"rp9.000" -> 10000/9000, "1.5jt" -> 1500000).',
    '   - Jika beberapa item berbeda ditulis berurutan dengan SATU nominal di akhir (contoh: "Nasi pecel 3 kerupuk bawang 2 10.000"), anggap nominal terakhir tersebut sebagai HARGA TOTAL gabungan semua item itu (amount = 10000), bukan dikalikan.',
    '   - Hanya jika jelas satu jenis barang diikuti jumlah dan harga satuan (misal "bakso 3 3rb", "es teh 2 @5k", "3 gorengan 2000an"), KALIKAN jumlah dengan harga satuan untuk mendapatkan total akhir (3 x 3000 = 9000).',
    '   - Jika nominal sudah merupakan harga total keseluruhan (misal "bakso 3 porsi 30rb" atau "kopi 2 gelas total 25k"), gunakan total tersebut tanpa dikalikan lagi.',
    '4. Tanggal (date): format YYYY-MM-DD dengan acuan hari ini = ' + refDate + '.',
    '5. Keterangan (description) & Alasan (note):',
    '   - description: tulis ringkas, natural, dan informatif (contoh: "Nasi pecel 3, kerupuk bawang 2" atau "Nasi goreng untuk bapak Olean").',
    '   - note: jelaskan singkat 1 kalimat alasan pemilihan kategori berdasarkan penerima/tujuan dan Acuan Kolom B.'
  ].join('\\n');

  var userPrompt = [
    'Tanggal acuan hari ini: ' + refDate,
    'Daftar Kategori Resmi (Kolom A) beserta Acuan Penggunaan (Kolom B):',
    rulesLines.join('\\n'),
    '',
    'Teks input pengguna:',
    text
  ].join('\\n');

  var baseGenerationConfig = {
    responseMimeType: 'application/json',
    responseSchema: {
      type: 'OBJECT',
      properties: {
        transactions: {
          type: 'ARRAY',
          items: {
            type: 'OBJECT',
            properties: {
              type: { type: 'STRING' },
              date: { type: 'STRING' },
              description: { type: 'STRING' },
              note: { type: 'STRING' },
              category: { type: 'STRING' },
              amount: { type: 'NUMBER' }
            },
            required: ['type', 'date', 'description', 'note', 'category', 'amount']
          }
        }
      },
      required: ['transactions']
    }
  };

  var isVertexExpressKey = apiKey.indexOf('AQ.') === 0;
  var targets = isVertexExpressKey
    ? [
        {
          url: 'https://aiplatform.googleapis.com/v1/publishers/google/models/gemini-3.5-flash-lite:generateContent',
          thinkingConfig: null
        },
        {
          url: 'https://aiplatform.googleapis.com/v1/publishers/google/models/gemini-3.5-flash:generateContent',
          thinkingConfig: null
        },
        {
          url: 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent',
          thinkingConfig: null
        },
        {
          url: 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash:generateContent',
          thinkingConfig: null
        }
      ]
    : [
        {
          url: 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent',
          thinkingConfig: null
        },
        {
          url: 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash:generateContent',
          thinkingConfig: null
        },
        {
          url: 'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.1-flash-lite:generateContent',
          thinkingConfig: { thinkingLevel: 'MINIMAL' }
        },
        {
          url: 'https://generativelanguage.googleapis.com/v1beta/models/gemini-4-hydrogen:generateContent',
          thinkingConfig: { thinkingLevel: 'LOW' }
        }
      ];

  var scriptProps = PropertiesService.getScriptProperties();
  var keyTag = apiKey.slice(0, 10);
  var cachedEndpoint = scriptProps.getProperty('WORKING_GEMINI_ENDPOINT');
  var cachedTag = scriptProps.getProperty('WORKING_GEMINI_KEY_TAG');
  if (cachedEndpoint && cachedTag === keyTag) {
    for (var tIdx = 0; tIdx < targets.length; tIdx++) {
      if (targets[tIdx].url === cachedEndpoint && tIdx > 0) {
        var foundTarget = targets.splice(tIdx, 1)[0];
        targets.unshift(foundTarget);
        break;
      }
    }
  }

  var responseText = '';
  var lastError = 'Gagal menghubungi Gemini AI.';
  var lastStatusCode = 0;
  var retryableTargets = [];

  for (var pass = 0; pass < 2 && !responseText; pass++) {
    var activeTargets = pass === 0 ? targets : retryableTargets.slice(0, 1);
    if (activeTargets.length === 0) break;
    if (pass === 1) {
      Utilities.sleep(600);
    }
    var nextRetryTargets = [];

    for (var m = 0; m < activeTargets.length; m++) {
      var target = activeTargets[m];
      var genCfg = {
        responseMimeType: baseGenerationConfig.responseMimeType,
        responseSchema: baseGenerationConfig.responseSchema
      };
      if (target.thinkingConfig) {
        genCfg.thinkingConfig = target.thinkingConfig;
      }
      var requestPayload = {
        systemInstruction: { parts: [{ text: systemInstruction }] },
        contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
        generationConfig: genCfg
      };

      var res;
      try {
        res = UrlFetchApp.fetch(target.url, {
          method: 'post',
          contentType: 'application/json',
          headers: {
            'x-goog-api-key': apiKey
          },
          payload: JSON.stringify(requestPayload),
          muteHttpExceptions: true
        });
      } catch (fetchErr) {
        var fetchMsg = String((fetchErr && fetchErr.message) || fetchErr || '');
        if (/permission|urlfetchapp|auth/i.test(fetchMsg)) {
          return jsonOutput({
            ok: false,
            error: 'Izin UrlFetchApp di Apps Script belum diaktifkan. Buka editor Apps Script, pilih fungsi "izinkanAksesAI", klik Run dan izinkan akses, lalu Deploy New Version.'
          });
        }
        lastError = 'Gagal memanggil Gemini API: ' + fetchMsg;
        continue;
      }
      var code = res.getResponseCode();
      var rawBody = res.getContentText();
      lastStatusCode = code;

      if (code >= 200 && code < 300) {
        var data = JSON.parse(rawBody);
        var candidate = data.candidates && data.candidates[0];
        var parts = (candidate && candidate.content && candidate.content.parts) || [];
        responseText = '';
        for (var pIdx = 0; pIdx < parts.length; pIdx++) {
          if (parts[pIdx] && !parts[pIdx].thought && parts[pIdx].text) {
            responseText = String(parts[pIdx].text);
            break;
          }
        }
        if (responseText) {
          if (cachedEndpoint !== target.url || cachedTag !== keyTag) {
            scriptProps.setProperty('WORKING_GEMINI_ENDPOINT', target.url);
            scriptProps.setProperty('WORKING_GEMINI_KEY_TAG', keyTag);
          }
          break;
        }
      }

      if ((code === 400 || code === 404 || code === 410) && cachedEndpoint === target.url) {
        scriptProps.deleteProperty('WORKING_GEMINI_ENDPOINT');
        scriptProps.deleteProperty('WORKING_GEMINI_KEY_TAG');
        cachedEndpoint = '';
      }

      lastError = 'Gemini API error (' + code + ')';
      try {
        var errObj = JSON.parse(rawBody);
        if (errObj && errObj.error && errObj.error.message) {
          lastError = errObj.error.message;
        }
      } catch (ignore) {}

      if (code === 429 || code === 502 || code === 503 || code === 504) {
        nextRetryTargets.push(target);
        continue;
      }
      if (code >= 400 && code < 600) {
        continue;
      }
      break;
    }

    retryableTargets = nextRetryTargets;
  }

  if (!responseText) {
    if (lastStatusCode === 503 || /high demand/i.test(lastError)) {
      return jsonOutput({
        ok: false,
        error: 'Server Gemini AI sedang mengalami lonjakan trafik sementara (503). Tunggu beberapa detik lalu coba proses lagi.'
      });
    }
    return jsonOutput({ ok: false, error: lastError });
  }

  var parsedJson;
  try {
    parsedJson = JSON.parse(responseText);
  } catch (err) {
    return jsonOutput({ ok: false, error: 'Respons AI tidak dalam format JSON yang valid.' });
  }

  var rawItems = Array.isArray(parsedJson.transactions) ? parsedJson.transactions : [];
  var normalized = [];
  for (var x = 0; x < rawItems.length; x++) {
    var item = normalizeParsedItem(rawItems[x], categoryNames, refDate);
    if (item) normalized.push(item);
  }

  if (normalized.length === 0) {
    return jsonOutput({
      ok: false,
      error: 'Tidak ditemukan nominal transaksi yang valid dari teks tersebut. Contoh: "nasi pecel 15rb".'
    });
  }

  return jsonOutput({ ok: true, transactions: normalized });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (body.action === 'verifyPassword') {
      var expected = getConfiguredPassword();
      if (!expected || expected === 'GANTI_SANDI_ANDA') {
        return jsonOutput({
          ok: false,
          error: 'Sandi belum diatur di Apps Script. Ubah ACCESS_PASSWORD terlebih dahulu lalu Deploy New Version.'
        });
      }
      var supplied = String(body.password || '');
      if (constantTimeEqual(supplied, expected)) {
        var sessionMinutes = getConfiguredSessionMinutes(body.sessionDurationMinutes);
        var expiresAt = Date.now() + sessionMinutes * 60 * 1000;
        var token = signSessionToken(expiresAt);
        return jsonOutput({
          ok: true,
          token: token,
          expiresAt: expiresAt,
          sessionDurationMinutes: sessionMinutes
        });
      }
      return jsonOutput({ ok: false, error: 'Sandi yang Anda masukkan salah.' });
    }

    var auth = verifySessionToken(body.token);
    if (!auth) {
      return jsonOutput({
        ok: false,
        unauthorized: true,
        error: 'Sesi Anda telah berakhir atau belum masuk. Silakan masukkan sandi kembali.'
      });
    }

    if (body.action === 'changePassword') {
      var currentPass = String(body.currentPassword || '');
      var expectedPass = getConfiguredPassword();
      if (!constantTimeEqual(currentPass, expectedPass)) {
        return jsonOutput({
          ok: false,
          error: 'Sandi saat ini yang Anda masukkan tidak sesuai.'
        });
      }
      var newPass = String(body.newPassword || '').trim();
      if (newPass.length < 4 || newPass.length > 128 || newPass === 'GANTI_SANDI_ANDA') {
        return jsonOutput({
          ok: false,
          error: 'Sandi baru harus terdiri dari 4 hingga 128 karakter.'
        });
      }
      var props = PropertiesService.getScriptProperties();
      props.setProperty('ACCESS_PASSWORD', newPass);
      props.setProperty('SESSION_SECRET', Utilities.getUuid() + '-' + Utilities.getUuid());
      var chMinutes = getConfiguredSessionMinutes(body.sessionDurationMinutes);
      var nextExpiresAt = Date.now() + chMinutes * 60 * 1000;
      var nextToken = signSessionToken(nextExpiresAt);
      appendLogDataEntries(SpreadsheetApp.getActiveSpreadsheet(), [{
        action: 'Ubah Sandi',
        sheetTarget: 'Pengaturan Sistem',
        rowTarget: 'Script Properties (ACCESS_PASSWORD)',
        previousData: 'Sandi akses lama (disembunyikan demi keamanan)',
        newData: 'Sandi akses baru diperbarui (' + newPass.length + ' karakter)',
        summary: 'Mengubah sandi masuk Web App dan merotasi token sesi aktif'
      }]);
      return jsonOutput({
        ok: true,
        token: nextToken,
        expiresAt: nextExpiresAt,
        sessionDurationMinutes: chMinutes
      });
    }

    if (body.action === 'updateSessionDuration') {
      var nextMinutes = normalizeSessionMinutes(body.minutes);
      if (nextMinutes === null) {
        return jsonOutput({
          ok: false,
          error: 'Durasi sesi harus antara 5 menit hingga 10080 menit (7 hari).'
        });
      }
      var prevMinutes = getConfiguredSessionMinutes(null);
      PropertiesService.getScriptProperties().setProperty('SESSION_TTL_MINUTES', String(nextMinutes));
      var refreshedExpiresAt = Date.now() + nextMinutes * 60 * 1000;
      var refreshedToken = signSessionToken(refreshedExpiresAt);
      appendLogDataEntries(SpreadsheetApp.getActiveSpreadsheet(), [{
        action: 'Ubah Durasi Sesi',
        sheetTarget: 'Pengaturan Sistem',
        rowTarget: 'Script Properties (SESSION_TTL_MINUTES)',
        previousData: prevMinutes + ' menit',
        newData: nextMinutes + ' menit',
        summary: prevMinutes === nextMinutes
          ? 'Menetapkan ulang durasi sesi logout otomatis (' + nextMinutes + ' menit)'
          : 'Mengubah durasi sesi logout otomatis: ' + prevMinutes + ' menit -> ' + nextMinutes + ' menit'
      }]);
      return jsonOutput({
        ok: true,
        token: refreshedToken,
        expiresAt: refreshedExpiresAt,
        sessionDurationMinutes: nextMinutes
      });
    }

    if (body.action === 'readAll') {
      var ssRead = SpreadsheetApp.getActiveSpreadsheet();
      return jsonOutput({
        ok: true,
        spreadsheetTitle: ssRead.getName(),
        spreadsheetId: ssRead.getId(),
        categoryRows: readSheetDisplayRows(ssRead, 'KATEGORI', 2),
        expenseRows: readSheetDisplayRows(ssRead, 'input PENGELUARAN', 4),
        incomeRows: readSheetDisplayRows(ssRead, 'input PEMASUKAN', 3),
        logRows: readTopSheetDisplayRows(ssRead, LOG_SHEET_NAME, LOG_DATA_HEADERS.length, 201),
        categoryIcons: getCategoryIconsMap()
      });
    }

    if (body.action === 'addCategory') {
      var ssCatAdd = SpreadsheetApp.getActiveSpreadsheet();
      var catSheetAdd = findSheet(ssCatAdd, body.sheetTitle || 'KATEGORI');
      if (!catSheetAdd) {
        return jsonOutput({ ok: false, error: 'Sheet KATEGORI tidak ditemukan.' });
      }
      var newCatName = String(body.name || '').trim();
      var newCatGuide = String(body.guide || '').trim();
      if (!newCatName || newCatName.length > 80) {
        return jsonOutput({ ok: false, error: 'Nama kategori wajib diisi (maksimal 80 karakter).' });
      }
      if (newCatGuide.length > 500) {
        return jsonOutput({ ok: false, error: 'Keterangan kategori maksimal 500 karakter.' });
      }
      var lastCatAdd = catSheetAdd.getLastRow();
      var existingColA = lastCatAdd > 0 ? catSheetAdd.getRange(1, 1, lastCatAdd, 1).getDisplayValues() : [];
      var lastNonEmptyCatRow = 0;
      for (var caIdx = 0; caIdx < existingColA.length; caIdx++) {
        var cCell = String(existingColA[caIdx][0] || '').trim();
        if (cCell !== '') {
          lastNonEmptyCatRow = caIdx + 1;
          var cNorm = cCell.toLowerCase();
          if (!(caIdx === 0 && (cNorm === 'kategori' || cNorm === 'category')) && cNorm === newCatName.toLowerCase()) {
            return jsonOutput({ ok: false, error: 'Kategori "' + cCell + '" sudah ada di sheet KATEGORI.' });
          }
        }
      }
      if (lastNonEmptyCatRow === 0) {
        catSheetAdd.getRange(1, 1, 1, 2).setValues([['kategori', 'keterangan kategori']]);
        lastNonEmptyCatRow = 1;
      }
      var insertCatRow = lastNonEmptyCatRow + 1;
      catSheetAdd.getRange(insertCatRow, 1, 1, 2).setValues([[newCatName, newCatGuide]]);
      var newCatIcon = typeof body.iconKey === 'string' ? String(body.iconKey || '').trim() : '';
      if (newCatIcon) {
        setCategoryIconInProps(newCatName, newCatIcon, '', true);
      }
      appendLogDataEntries(ssCatAdd, [{
        action: 'Tambah Kategori',
        sheetTarget: catSheetAdd.getName(),
        rowTarget: 'Baris ' + insertCatRow,
        previousData: '(data baru)',
        newData: 'Kategori: ' + newCatName + ' | Keterangan AI: ' + (newCatGuide || '(kosong)') + (newCatIcon ? ' | Icon: ' + newCatIcon : ''),
        summary: 'Menambah kategori baru "' + newCatName + '"' + (newCatGuide ? ' beserta keterangan acuan AI' : '')
      }]);
      return jsonOutput({ ok: true, rowIndex: insertCatRow });
    }

    if (body.action === 'updateCategoryIcon') {
      var iconCatName = String(body.name || '').trim();
      if (!iconCatName || iconCatName.length > 80) {
        return jsonOutput({ ok: false, error: 'Nama kategori tidak valid.' });
      }
      var nextIconVal = String(body.iconKey || '').trim().slice(0, 60);
      var iconRes = setCategoryIconInProps(iconCatName, nextIconVal, '', true);
      if (iconRes.prevIcon !== iconRes.nextIcon) {
        appendLogDataEntries(SpreadsheetApp.getActiveSpreadsheet(), [{
          action: 'Edit Kategori',
          sheetTarget: 'KATEGORI (Icon)',
          rowTarget: iconCatName,
          previousData: 'Icon: ' + (iconRes.prevIcon || 'Otomatis'),
          newData: 'Icon: ' + (iconRes.nextIcon || 'Otomatis'),
          summary: 'Mengubah icon kategori "' + iconCatName + '": ' + (iconRes.prevIcon || 'Otomatis') + ' -> ' + (iconRes.nextIcon || 'Otomatis')
        }]);
      }
      return jsonOutput({ ok: true });
    }

    if (body.action === 'updateCategory') {
      var ssCatUpd = SpreadsheetApp.getActiveSpreadsheet();
      var catSheetUpd = findSheet(ssCatUpd, body.sheetTitle || 'KATEGORI');
      if (!catSheetUpd) {
        return jsonOutput({ ok: false, error: 'Sheet KATEGORI tidak ditemukan.' });
      }
      var oldCatName = String(body.oldName || '').trim();
      var updCatName = String(body.name || '').trim();
      var updCatGuide = String(body.guide || '').trim();
      if (!updCatName || updCatName.length > 80) {
        return jsonOutput({ ok: false, error: 'Nama kategori wajib diisi (maksimal 80 karakter).' });
      }
      if (updCatGuide.length > 500) {
        return jsonOutput({ ok: false, error: 'Keterangan kategori maksimal 500 karakter.' });
      }
      var lastCatUpd = catSheetUpd.getLastRow();
      if (lastCatUpd < 1) {
        return jsonOutput({ ok: false, error: 'Data kategori belum tersedia di sheet KATEGORI.' });
      }
      var catCols = catSheetUpd.getRange(1, 1, lastCatUpd, 2).getDisplayValues();
      var reqCatRow = Number(body.rowIndex);
      var targetCatRow = 0;
      if (isFinite(reqCatRow) && reqCatRow >= 1 && reqCatRow <= lastCatUpd) {
        var rowAtReq = String(catCols[reqCatRow - 1][0] || '').trim();
        if (!oldCatName || rowAtReq.toLowerCase() === oldCatName.toLowerCase()) {
          targetCatRow = reqCatRow;
        }
      }
      if (targetCatRow === 0 && oldCatName) {
        for (var fIdx = 0; fIdx < catCols.length; fIdx++) {
          var cand = String(catCols[fIdx][0] || '').trim();
          if (cand && cand.toLowerCase() === oldCatName.toLowerCase()) {
            targetCatRow = fIdx + 1;
            break;
          }
        }
      }
      if (targetCatRow === 0) {
        return jsonOutput({ ok: false, error: 'Kategori "' + oldCatName + '" tidak ditemukan di sheet KATEGORI.' });
      }
      for (var dIdx = 0; dIdx < catCols.length; dIdx++) {
        if (dIdx + 1 === targetCatRow) continue;
        var otherCat = String(catCols[dIdx][0] || '').trim();
        var otherNorm = otherCat.toLowerCase();
        if (dIdx === 0 && (otherNorm === 'kategori' || otherNorm === 'category')) continue;
        if (otherCat && otherNorm === updCatName.toLowerCase()) {
          return jsonOutput({ ok: false, error: 'Nama kategori "' + otherCat + '" sudah digunakan di baris lain.' });
        }
      }
      var prevCatNameLog = String(catCols[targetCatRow - 1][0] || '').trim();
      var prevCatGuideLog = String(catCols[targetCatRow - 1][1] || '').trim();
      catSheetUpd.getRange(targetCatRow, 1, 1, 2).setValues([[updCatName, updCatGuide]]);

      var syncedExpenseCount = 0;
      if (body.syncExpenseRows === true && oldCatName && oldCatName !== updCatName) {
        var expCatSheet = findSheet(ssCatUpd, 'input PENGELUARAN');
        if (expCatSheet && expCatSheet.getLastRow() >= 2) {
          var expRowsCount = expCatSheet.getLastRow() - 1;
          var expCatRange = expCatSheet.getRange(2, 3, expRowsCount, 1);
          var expCatValues = expCatRange.getValues();
          var anyChanged = false;
          for (var eIdx = 0; eIdx < expCatValues.length; eIdx++) {
            var existingCatVal = String(expCatValues[eIdx][0] || '').trim();
            if (existingCatVal.toLowerCase() === oldCatName.toLowerCase()) {
              expCatValues[eIdx][0] = updCatName;
              anyChanged = true;
              syncedExpenseCount += 1;
            }
          }
          if (anyChanged) {
            expCatRange.setValues(expCatValues);
          }
        }
      }
      var hasExplicitIcon = typeof body.iconKey === 'string';
      var iconSyncRes = setCategoryIconInProps(
        updCatName,
        hasExplicitIcon ? body.iconKey : '',
        prevCatNameLog || oldCatName,
        hasExplicitIcon
      );
      var catDiffs = [];
      if (prevCatNameLog !== updCatName) {
        catDiffs.push('Nama: "' + prevCatNameLog + '" -> "' + updCatName + '"');
      }
      if (prevCatGuideLog !== updCatGuide) {
        catDiffs.push('Keterangan AI: "' + (prevCatGuideLog || '(kosong)') + '" -> "' + (updCatGuide || '(kosong)') + '"');
      }
      if (hasExplicitIcon && iconSyncRes.prevIcon !== iconSyncRes.nextIcon) {
        catDiffs.push('Icon: ' + (iconSyncRes.prevIcon || 'Otomatis') + ' -> ' + (iconSyncRes.nextIcon || 'Otomatis'));
      }
      if (syncedExpenseCount > 0) {
        catDiffs.push('Menyesuaikan ' + syncedExpenseCount + ' baris pada input PENGELUARAN');
      }
      appendLogDataEntries(ssCatUpd, [{
        action: 'Edit Kategori',
        sheetTarget: catSheetUpd.getName() + (syncedExpenseCount > 0 ? ' + input PENGELUARAN' : ''),
        rowTarget: 'Baris ' + targetCatRow + (syncedExpenseCount > 0 ? ' (+' + syncedExpenseCount + ' transaksi)' : ''),
        previousData: 'Kategori: ' + prevCatNameLog + ' | Keterangan AI: ' + (prevCatGuideLog || '(kosong)') + (iconSyncRes.prevIcon ? ' | Icon: ' + iconSyncRes.prevIcon : ''),
        newData: 'Kategori: ' + updCatName + ' | Keterangan AI: ' + (updCatGuide || '(kosong)') + (iconSyncRes.nextIcon ? ' | Icon: ' + iconSyncRes.nextIcon : ''),
        summary: catDiffs.length > 0 ? catDiffs.join('; ') : 'Menyimpan ulang kategori "' + updCatName + '" tanpa perubahan isi'
      }]);
      return jsonOutput({
        ok: true,
        rowIndex: targetCatRow,
        updatedTransactionsCount: syncedExpenseCount
      });
    }

    if (body.action === 'parseTransactions') {
      return handleParseTransactions(body);
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = findSheet(ss, body.sheetTitle);
    if (!sheet) {
      return jsonOutput({ ok: false, error: 'Sheet tidak ditemukan: ' + body.sheetTitle });
    }
    var sheetLower = sheet.getName().toLowerCase();
    var isExpense = sheetLower.indexOf('pengeluaran') !== -1;
    var isIncome = sheetLower.indexOf('pemasukan') !== -1;
    if (!isExpense && !isIncome) {
      return jsonOutput({ ok: false, error: 'Sheet tujuan tidak diizinkan: ' + body.sheetTitle });
    }

    if (body.action === 'append') {
      if (!Array.isArray(body.rows) || body.rows.length === 0 || body.rows.length > 500) {
        return jsonOutput({
          ok: false,
          error: 'Daftar baris transaksi tidak valid atau kosong (maksimal 500 baris per simpan).'
        });
      }
      var colA = sheet.getRange(1, 1, sheet.getMaxRows(), 1).getValues();
      var lastRow = 1;
      for (var i = colA.length - 1; i >= 0; i--) {
        if (String(colA[i][0]).trim() !== '') { lastRow = i + 1; break; }
      }
      var values = body.rows.map(function(r) {
        return parseRowValues(Array.isArray(r) ? r : [], isExpense);
      });
      sheet.getRange(lastRow + 1, 1, values.length, values[0].length).setValues(values);

      var appendLogs = [];
      for (var aIdx = body.rows.length - 1; aIdx >= 0; aIdx--) {
        var rawAppend = Array.isArray(body.rows[aIdx]) ? body.rows[aIdx] : [];
        var appDate = normalizeLogDate(rawAppend[0]) || String(rawAppend[0] || '').trim();
        var appDesc = String(rawAppend[1] || '').trim();
        var appCat = isExpense ? String(rawAppend[2] || '').trim() : '';
        var appAmt = Math.round(Number(rawAppend[isExpense ? 3 : 2]) || 0);
        var insertedRowNum = lastRow + 1 + aIdx;
        appendLogs.push({
          action: 'Tambah Transaksi',
          sheetTarget: sheet.getName(),
          rowTarget: 'Baris ' + insertedRowNum,
          previousData: '(data baru)',
          newData: formatTxLogSnapshot(isExpense, appDate, appDesc, appCat, appAmt),
          summary: 'Menambah transaksi ' + (isExpense ? 'pengeluaran' : 'pemasukan') + ' (' + (appDesc || 'Tanpa keterangan') + ' · ' + formatLogCurrency(appAmt) + ')'
        });
      }
      appendLogDataEntries(ss, appendLogs);
    } else if (body.action === 'update') {
      var updateRowIdx = Number(body.rowIndex);
      if (!isFinite(updateRowIdx) || Math.floor(updateRowIdx) !== updateRowIdx || updateRowIdx < 2 || updateRowIdx > sheet.getMaxRows()) {
        return jsonOutput({
          ok: false,
          error: 'Nomor baris (rowIndex) tidak valid untuk diperbarui (minimal baris 2).'
        });
      }
      if (!Array.isArray(body.row)) {
        return jsonOutput({ ok: false, error: 'Data baris untuk pembaruan tidak valid.' });
      }
      var prevRowDisp = sheet.getRange(updateRowIdx, 1, 1, isExpense ? 4 : 3).getDisplayValues()[0] || [];
      var oldDateDisp = String(prevRowDisp[0] || '').trim();
      var oldDateNorm = normalizeLogDate(oldDateDisp);
      var oldDesc = String(prevRowDisp[1] || '').trim();
      var oldCat = isExpense ? String(prevRowDisp[2] || '').trim() : '';
      var oldAmt = parseLogAmount(prevRowDisp[isExpense ? 3 : 2]);

      var rowVal = parseRowValues(body.row, isExpense);
      sheet.getRange(updateRowIdx, 1, 1, rowVal.length).setValues([rowVal]);

      var newDateNorm = normalizeLogDate(body.row[0]) || String(body.row[0] || '').trim();
      var newDesc = String(body.row[1] || '').trim();
      var newCat = isExpense ? String(body.row[2] || '').trim() : '';
      var newAmt = Math.round(Number(body.row[isExpense ? 3 : 2]) || 0);

      var txDiffs = [];
      if ((oldDateNorm || oldDateDisp) !== newDateNorm) {
        txDiffs.push('Tanggal: ' + (oldDateNorm || oldDateDisp || '(kosong)') + ' -> ' + (newDateNorm || '(kosong)'));
      }
      if (oldDesc !== newDesc) {
        txDiffs.push('Keterangan: "' + (oldDesc || '(kosong)') + '" -> "' + (newDesc || '(kosong)') + '"');
      }
      if (isExpense && oldCat !== newCat) {
        txDiffs.push('Kategori: "' + (oldCat || '(kosong)') + '" -> "' + (newCat || '(kosong)') + '"');
      }
      if (oldAmt !== newAmt) {
        txDiffs.push('Nominal: ' + formatLogCurrency(oldAmt) + ' -> ' + formatLogCurrency(newAmt));
      }

      appendLogDataEntries(ss, [{
        action: 'Edit Transaksi',
        sheetTarget: sheet.getName(),
        rowTarget: 'Baris ' + updateRowIdx,
        previousData: formatTxLogSnapshot(isExpense, oldDateNorm || oldDateDisp, oldDesc, oldCat, oldAmt),
        newData: formatTxLogSnapshot(isExpense, newDateNorm, newDesc, newCat, newAmt),
        summary: txDiffs.length > 0 ? txDiffs.join('; ') : 'Menyimpan ulang baris ' + updateRowIdx + ' tanpa perubahan nilai'
      }]);
    } else if (body.action === 'delete') {
      var deleteRowIdx = Number(body.rowIndex);
      if (!isFinite(deleteRowIdx) || Math.floor(deleteRowIdx) !== deleteRowIdx || deleteRowIdx < 2 || deleteRowIdx > sheet.getLastRow()) {
        return jsonOutput({
          ok: false,
          error: 'Nomor baris (rowIndex) tidak valid untuk dihapus (minimal baris 2).'
        });
      }
      var delRowDisp = sheet.getRange(deleteRowIdx, 1, 1, isExpense ? 4 : 3).getDisplayValues()[0] || [];
      var delDateDisp = normalizeLogDate(delRowDisp[0]) || String(delRowDisp[0] || '').trim();
      var delDesc = String(delRowDisp[1] || '').trim();
      var delCat = isExpense ? String(delRowDisp[2] || '').trim() : '';
      var delAmt = parseLogAmount(delRowDisp[isExpense ? 3 : 2]);

      sheet.deleteRow(deleteRowIdx);

      appendLogDataEntries(ss, [{
        action: 'Hapus Transaksi',
        sheetTarget: sheet.getName(),
        rowTarget: 'Baris ' + deleteRowIdx,
        previousData: formatTxLogSnapshot(isExpense, delDateDisp, delDesc, delCat, delAmt),
        newData: '(dihapus)',
        summary: 'Menghapus transaksi ' + (isExpense ? 'pengeluaran' : 'pemasukan') + ' (' + (delDesc || 'Tanpa keterangan') + ' · ' + formatLogCurrency(delAmt) + ')'
      }]);
    } else {
      return jsonOutput({ ok: false, error: 'Aksi tidak dikenal: ' + body.action });
    }

    return jsonOutput({ ok: true });
  } catch (err) {
    return jsonOutput({
      ok: false,
      error: 'Kesalahan di Google Apps Script: ' + String((err && err.message) || err || 'Unknown error')
    });
  }
}`;
