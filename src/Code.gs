/**
 * Our Expenses ✨ — Input, Dashboard & Dompet AI (Google Apps Script Web App)
 *
 * Columns (A:G): Tanggal | Week | Month | Nama | Kategori | Keterangan | Nominal (Rp)
 *
 * AI uses the Gemini API. Set it up once:
 *   Project Settings (gear icon) → Script properties → Add:
 *     GEMINI_API_KEY = <your key from https://aistudio.google.com/apikey>
 *     GEMINI_MODEL   = gemini-3.5-flash-lite   (optional; any Gemini model name works)
 * Without a key, the app still works: quick-add uses the built-in parser and the
 * Dompet AI panel shows how to turn AI on.
 */

var CONFIG = {
  SPREADSHEET_ID: '13S830YP4bYq2sn4Frp98h9zKh7m32fhS8uHzQJK5E_U',
  // Leave empty to auto-pick the tab whose name contains TAB_HINT and holds the most entries.
  SHEET_NAME: '',
  TAB_HINT: 'pengeluaran',
  FIRST_DATA_ROW: 2,
  NUM_COLS: 7,
  COL: { TANGGAL: 1, WEEK: 2, MONTH: 3, NAMA: 4, KATEGORI: 5, KETERANGAN: 6, NOMINAL: 7 },
  DATE_FORMAT: 'mm/dd/yyyy',
  CURRENCY_FORMAT: '[$Rp]#,##0',
  MAX_NOMINAL: 1000000000,
  MAX_KETERANGAN: 200,
  USE_MINGGU_5: false, // false = days 22–31 are "Minggu 4", same as the sheet's formula
  APP_TITLE: 'Our Expenses ✨'
};

var AI = {
  KEY_PROP: 'GEMINI_API_KEY',
  MODEL_PROP: 'GEMINI_MODEL',
  DEFAULT_MODEL: 'gemini-3.5-flash-lite',
  ENDPOINT: 'https://generativelanguage.googleapis.com/v1beta/models/',
  MAX_CONTEXT_ROWS: 350
};

/* ================================================================== */
/* Web app                                                             */
/* ================================================================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setFaviconUrl('https://fonts.gstatic.com/s/e/notoemoji/latest/1f45b/512.png');
}

/* ================================================================== */
/* Public: data                                                        */
/* ================================================================== */

/** Everything the page needs on load. Only plain values (no Date objects). */
function getInitialData(tabName) {
  try {
    var sheet = getSheet_(tabName);
    return buildPayload_(sheet, getLastDataRow_(sheet));
  } catch (err) {
    return { ok: false, message: errorMessage_(err) };
  }
}

/** Validates and writes one expense, then returns the refreshed payload. */
function addExpense(form, tabName) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { ok: false, message: 'Lagi ada yang menyimpan juga. Coba lagi beberapa detik lagi ya.' };
  }
  try {
    var sheet = getSheet_(tabName);
    var lastRow = getLastDataRow_(sheet);
    var options = getOptions_(sheet, lastRow);
    var clean = validateExpense_(form, options);

    var targetRow = lastRow + 1;
    if (targetRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
    var prevRow = targetRow - 1 >= CONFIG.FIRST_DATA_ROW ? targetRow - 1 : 0;
    var C = CONFIG.COL;

    sheet.getRange(targetRow, C.TANGGAL).setValue(clean.date).setNumberFormat(CONFIG.DATE_FORMAT);
    writeDerivedColumn_(sheet, targetRow, prevRow, C.WEEK, weekFormula_);
    writeDerivedColumn_(sheet, targetRow, prevRow, C.MONTH, function (r) {
      return '=IF(ISBLANK(A' + r + '), "", MONTH(A' + r + '))';
    });
    sheet.getRange(targetRow, C.NAMA, 1, 4)
      .setValues([[clean.nama, clean.kategori, clean.keterangan, clean.nominal]]);
    sheet.getRange(targetRow, C.NOMINAL).setNumberFormat(CONFIG.CURRENCY_FORMAT);

    if (prevRow) {
      var dv = sheet.getRange(targetRow, C.NAMA, 1, 2).getDataValidations()[0];
      if (!dv[0] || !dv[1]) {
        sheet.getRange(prevRow, C.NAMA, 1, 2).copyTo(
          sheet.getRange(targetRow, C.NAMA, 1, 2),
          SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      }
    }
    SpreadsheetApp.flush();

    var payload = buildPayload_(sheet, targetRow);
    payload.message = formatRupiah_(clean.nominal) + ' tercatat di baris ' + targetRow + '.';
    payload.savedRow = targetRow;
    return payload;
  } catch (err) {
    return { ok: false, message: errorMessage_(err) };
  } finally {
    lock.releaseLock();
  }
}

/* ================================================================== */
/* Public: AI                                                          */
/* ================================================================== */

/**
 * Turns a casual sentence ("bakso 25rb kemarin adek") into a form draft.
 * The draft is only returned to the page; nothing is saved until the user presses Simpan.
 */
function aiParseExpense(text, tabName) {
  try {
    text = String(text == null ? '' : text).trim();
    if (text.length < 2) throw new Error('Tulis dulu pengeluarannya, misal "bakso 25rb kemarin".');
    if (text.length > 300) throw new Error('Kalimatnya kepanjangan, maksimal 300 karakter.');

    var sheet = getSheet_(tabName);
    var options = getOptions_(sheet, getLastDataRow_(sheet));
    var tz = getTimeZone_(sheet);
    var now = new Date();
    var today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    var dayName = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'][Number(Utilities.formatDate(now, tz, 'u')) % 7];

    var system = [
      'Kamu "Dompet", asisten pencatat pengeluaran rumah tangga pasangan di Indonesia.',
      'Ubah kalimat pengguna menjadi SATU objek JSON dengan kunci persis:',
      '{"tanggal":"YYYY-MM-DD","nama":"","kategori":"","keterangan":"","nominal":0,"komentar":""}',
      'Aturan:',
      '- Hari ini ' + dayName + ', ' + today + '. Pahami "hari ini", "tadi", "kemarin/kemaren", "2 hari lalu", nama hari ("senin") = hari itu yang paling dekat ke belakang. Tanpa info tanggal → hari ini.',
      '- nama WAJIB salah satu dari: ' + JSON.stringify(options.names) + '. "mas", "ammar" → nama yang mengandung Ammar; "adek", "dek", "adik", "maulia", "lia" → nama yang mengandung Maulia. Kalau tidak jelas → "".',
      '- kategori WAJIB salah satu dari (tulis persis, termasuk spasi): ' + JSON.stringify(options.categories) + '. Pilih yang paling cocok.',
      '- nominal = bilangan bulat rupiah. "25rb"/"25k"=25000, "1,5jt"=1500000, "25.000"=25000, "goceng"=5000, "ceban"=10000, "gocap"=50000, "seceng"=1000. Kalau tidak ada angka → 0.',
      '- keterangan = deskripsi singkat yang rapi (huruf kapital di awal), tanpa nominal, tanggal, atau nama orang.',
      '- komentar = reaksi lucu dan ramah maksimal 10 kata, bahasa santai, boleh 1 emoji. Jangan menghakimi.',
      'Balas HANYA JSON.'
    ].join('\n');

    var out = callGemini_(system, text);
    var draft = {
      tanggal: /^\d{4}-\d{2}-\d{2}$/.test(String(out.tanggal || '')) ? out.tanggal : today,
      nama: matchOption_(out.nama, options.names) || '',
      kategori: matchOption_(out.kategori, options.categories) || '',
      keterangan: String(out.keterangan || '').slice(0, CONFIG.MAX_KETERANGAN).trim(),
      nominal: Math.max(0, Math.round(Number(String(out.nominal || 0).replace(/[^\d.]/g, '')) || 0)),
      komentar: String(out.komentar || '').slice(0, 90)
    };
    return { ok: true, draft: draft, source: 'ai' };
  } catch (err) {
    return { ok: false, message: errorMessage_(err), aiOff: !aiConfig_().key };
  }
}

/**
 * Dompet AI: answers a question (or gives a roast / tips) about the filtered data.
 * @param {string} question  free text or a preset prompt
 * @param {string} tone      'santai' | 'pedas' | 'bijak'
 * @param {string} tabName
 * @param {{month:string, week:string, nama:string, kategori:string}} filters
 */
function askDompet(question, tone, tabName, filters) {
  try {
    question = String(question == null ? '' : question).trim().slice(0, 400);
    if (!question) throw new Error('Tanya apa ke Dompet?');
    var sheet = getSheet_(tabName);
    var tz = getTimeZone_(sheet);
    var all = readTransactions_(sheet, getLastDataRow_(sheet), tz);
    var ctx = buildAiContext_(all, filters || {});

    var tones = {
      santai: 'Gaya santai dan hangat seperti teman dekat, sedikit bercanda.',
      pedas: 'Gaya "roasting" lucu dan pedas tapi tetap sayang: sindir kebiasaan belanjanya dengan jenaka, JANGAN menghina orangnya, jangan kasar.',
      bijak: 'Gaya bijak dan menenangkan seperti perencana keuangan yang ramah.'
    };
    var system = [
      'Kamu "Dompet", asisten keuangan rumah tangga untuk pasangan Mas Ammar dan Adek Maulia.',
      tones[tone] || tones.santai,
      'Jawab dalam Bahasa Indonesia sehari-hari. Gunakan HANYA data yang diberikan; jangan mengarang angka.',
      'Tulis rupiah seperti "Rp 125.000". Kalau datanya tidak cukup untuk menjawab, bilang terus terang.',
      'Balas SATU objek JSON: {"emoji":"satu emoji","judul":"maks 8 kata","poin":["2-4 kalimat pendek berisi temuan dengan angka"],"tips":"1 saran praktis maks 25 kata"}',
      'Balas HANYA JSON.'
    ].join('\n');
    var user = 'DATA (JSON):\n' + JSON.stringify(ctx) + '\n\nPERTANYAAN: ' + question;

    var out = callGemini_(system, user);
    var poin = Array.isArray(out.poin) ? out.poin : (out.poin ? [out.poin] : []);
    return {
      ok: true,
      answer: {
        emoji: String(out.emoji || '👛').slice(0, 8),
        judul: String(out.judul || 'Kata Dompet').slice(0, 80),
        poin: poin.slice(0, 5).map(function (p) { return String(p).slice(0, 300); }),
        tips: String(out.tips || '').slice(0, 300)
      },
      period: ctx.periode,
      count: ctx.jumlah_transaksi
    };
  } catch (err) {
    return { ok: false, message: errorMessage_(err), aiOff: !aiConfig_().key };
  }
}

/* ================================================================== */
/* AI helpers                                                          */
/* ================================================================== */

function aiConfig_() {
  var p = PropertiesService.getScriptProperties();
  return {
    key: String(p.getProperty(AI.KEY_PROP) || '').trim(),
    model: String(p.getProperty(AI.MODEL_PROP) || AI.DEFAULT_MODEL).trim()
  };
}

function callGemini_(systemText, userText) {
  var cfg = aiConfig_();
  if (!cfg.key) {
    throw new Error('AI belum aktif. Tambahkan GEMINI_API_KEY di Project Settings → Script properties.');
  }
  var res = UrlFetchApp.fetch(AI.ENDPOINT + encodeURIComponent(cfg.model) + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': cfg.key },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      systemInstruction: { parts: [{ text: systemText }] },
      contents: [{ role: 'user', parts: [{ text: userText }] }],
      generationConfig: { responseMimeType: 'application/json' }
    })
  });
  var code = res.getResponseCode();
  var body = res.getContentText();
  var apiMsg = '';
  try { apiMsg = (JSON.parse(body).error || {}).message || ''; } catch (e) { /* not JSON */ }

  if (code === 429) throw new Error('Dompet AI lagi kehabisan napas (kuota penuh). Coba lagi sebentar ya.');
  if (code === 400 && /api key/i.test(apiMsg)) throw new Error('GEMINI_API_KEY tidak valid. Cek lagi di Script properties.');
  if (code === 403) throw new Error('API key ditolak (403). Pastikan Gemini API aktif untuk key ini.');
  if (code === 404) throw new Error('Model "' + cfg.model + '" tidak ditemukan. Ubah GEMINI_MODEL di Script properties.');
  if (code >= 300) throw new Error('AI error ' + code + (apiMsg ? ': ' + apiMsg : ''));

  var json = JSON.parse(body);
  var cand = (json.candidates || [])[0] || {};
  var parts = (cand.content || {}).parts || [];
  var text = parts.filter(function (p) { return !p.thought; })
    .map(function (p) { return p.text || ''; }).join('').trim();
  if (!text) {
    var reason = (json.promptFeedback || {}).blockReason || cand.finishReason || 'kosong';
    throw new Error('AI tidak memberi jawaban (' + reason + '). Coba kalimat lain.');
  }
  return parseJsonLoose_(text);
}

function parseJsonLoose_(text) {
  var t = String(text).replace(/^```(?:json)?\s*/i, '').replace(/```\s*$/, '').trim();
  try { return JSON.parse(t); } catch (e) { /* fall through */ }
  var a = t.indexOf('{'), b = t.lastIndexOf('}');
  if (a >= 0 && b > a) {
    try { return JSON.parse(t.slice(a, b + 1)); } catch (e2) { /* fall through */ }
  }
  throw new Error('Jawaban AI tidak bisa dibaca. Coba lagi.');
}

/** Compact, number-first summary of the filtered data for the model. */
function buildAiContext_(all, f) {
  var rows = all.filter(function (t) {
    return (!f.month || ymKey_(t) === f.month) && (!f.week || t.week === f.week) &&
      (!f.nama || t.nama === f.nama) && (!f.kategori || t.kategori === f.kategori);
  });
  var sum = function (list) { return list.reduce(function (s, t) { return s + t.nominal; }, 0); };
  var group = function (list, key) {
    var m = {};
    list.forEach(function (t) { var k = key(t); m[k] = (m[k] || 0) + t.nominal; });
    return m;
  };
  var ctx = {
    periode: (f.month ? monthLabel_(f.month) : 'Semua bulan') + (f.week ? ', ' + f.week : '') +
      (f.nama ? ', hanya ' + f.nama : '') + (f.kategori ? ', kategori ' + f.kategori : ''),
    jumlah_transaksi: rows.length,
    total: sum(rows),
    per_nama: group(rows, function (t) { return t.nama; }),
    per_kategori: group(rows, function (t) { return t.kategori; }),
    per_minggu: group(rows, function (t) { return t.week; }),
    per_bulan: group(rows, ymKey_),
    transaksi_terbesar: rows.slice().sort(function (a, b) { return b.nominal - a.nominal; }).slice(0, 8)
      .map(function (t) { return [t.tanggal, t.nama, t.kategori, t.keterangan, t.nominal].join(' | '); })
  };
  if (f.month) {
    var p = f.month.split('-'), y = Number(p[0]), m = Number(p[1]) - 1;
    if (m === 0) { m = 12; y -= 1; }
    var prevKey = y + '-' + (m < 10 ? '0' : '') + m;
    var prev = all.filter(function (t) { return ymKey_(t) === prevKey; });
    if (prev.length) ctx.total_bulan_sebelumnya = { bulan: monthLabel_(prevKey), total: sum(prev) };
  }
  var recent = rows.slice().sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; })
    .slice(0, AI.MAX_CONTEXT_ROWS);
  ctx.transaksi_csv = 'tanggal,nama,kategori,keterangan,nominal\n' + recent.map(function (t) {
    return [t.tanggal, t.nama, t.kategori, String(t.keterangan).replace(/[,\n]/g, ' '), t.nominal].join(',');
  }).join('\n');
  if (rows.length > recent.length) ctx.catatan = 'CSV hanya ' + recent.length + ' transaksi terbaru; angka total di atas sudah mencakup semua.';
  return ctx;
}

function ymKey_(t) { return t.year + '-' + (t.month < 10 ? '0' : '') + t.month; }
function monthLabel_(key) {
  var names = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var p = key.split('-');
  return names[Number(p[1]) - 1] + ' ' + p[0];
}

/* ================================================================== */
/* Sheet helpers                                                       */
/* ================================================================== */

function getSpreadsheet_() { return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID); }

/**
 * Tab resolution: explicit tabName from the page → CONFIG.SHEET_NAME → the tab whose
 * name contains TAB_HINT (ignoring case/spaces) and has the most entries in column A.
 */
function getSheet_(tabName) {
  var ss = getSpreadsheet_();
  var sheets = ss.getSheets();
  var norm = function (s) { return String(s || '').trim().toLowerCase(); };
  var wanted = norm(tabName) || norm(CONFIG.SHEET_NAME);
  if (wanted) {
    for (var i = 0; i < sheets.length; i++) if (norm(sheets[i].getName()) === wanted) return sheets[i];
  }
  var best = null, bestRow = -1;
  sheets.forEach(function (sh) {
    if (norm(sh.getName()).indexOf(CONFIG.TAB_HINT) < 0) return;
    var last = getLastDataRow_(sh);
    if (last > bestRow) { bestRow = last; best = sh; }
  });
  if (best) return best;
  throw new Error('Tidak ada tab berisi "' + CONFIG.TAB_HINT + '" di spreadsheet.');
}

function listTabs_() {
  return getSpreadsheet_().getSheets()
    .filter(function (sh) { return String(sh.getRange(1, 1).getValue()).trim().toLowerCase() === 'tanggal'; })
    .map(function (sh) { return sh.getName(); });
}

function getTimeZone_(sheet) {
  return sheet.getParent().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

/** Last row with a value in column A (column C may be filled to the bottom by ARRAYFORMULA). */
function getLastDataRow_(sheet) {
  var first = CONFIG.FIRST_DATA_ROW;
  var maxRows = sheet.getMaxRows();
  if (maxRows < first) return first - 1;
  var colA = sheet.getRange(first, CONFIG.COL.TANGGAL, maxRows - first + 1, 1).getValues();
  for (var i = colA.length - 1; i >= 0; i--) {
    if (colA[i][0] !== '' && colA[i][0] !== null) return i + first;
  }
  return first - 1;
}

function columnHasArrayFormula_(sheet, col) {
  return /ARRAYFORMULA/i.test(sheet.getRange(CONFIG.FIRST_DATA_ROW, col).getFormula());
}

/** Never overwrite an ARRAYFORMULA; copy the row-above formula; else write a fresh one. */
function writeDerivedColumn_(sheet, targetRow, prevRow, col, fallbackFormulaFn) {
  if (columnHasArrayFormula_(sheet, col)) return;
  var target = sheet.getRange(targetRow, col);
  if (prevRow) {
    var r1c1 = sheet.getRange(prevRow, col).getFormulaR1C1();
    if (r1c1 && !/ARRAYFORMULA/i.test(r1c1)) { target.setFormulaR1C1(r1c1); return; }
  }
  target.setFormula(fallbackFormulaFn(targetRow));
}

function weekFormula_(row) {
  var a = 'A' + row;
  var tail = CONFIG.USE_MINGGU_5 ? 'DAY(' + a + ')<=28, "Minggu 4", TRUE, "Minggu 5"' : 'TRUE, "Minggu 4"';
  return '=IF(ISBLANK(' + a + '), "", IFS(DAY(' + a + ')<=7, "Minggu 1", DAY(' + a +
    ')<=14, "Minggu 2", DAY(' + a + ')<=21, "Minggu 3", ' + tail + '))';
}

function weekLabel_(day) {
  if (day <= 7) return 'Minggu 1';
  if (day <= 14) return 'Minggu 2';
  if (day <= 21) return 'Minggu 3';
  if (day <= 28 || !CONFIG.USE_MINGGU_5) return 'Minggu 4';
  return 'Minggu 5';
}

/* ---------- Dropdown options (from Data Validation) ---------- */

function getOptions_(sheet, lastRow) {
  var C = CONFIG.COL;
  var names = getValidationList_(sheet, C.NAMA, lastRow);
  var categories = getValidationList_(sheet, C.KATEGORI, lastRow);
  if (!names.length || !categories.length) {
    var n = lastRow - CONFIG.FIRST_DATA_ROW + 1;
    if (n > 0) {
      var vals = sheet.getRange(CONFIG.FIRST_DATA_ROW, C.NAMA, n, 2).getValues();
      if (!names.length) names = uniqueNonEmpty_(vals.map(function (r) { return r[0]; }));
      if (!categories.length) categories = uniqueNonEmpty_(vals.map(function (r) { return r[1]; }));
    }
  }
  return { names: names, categories: categories };
}

function getValidationList_(sheet, col, lastRow) {
  var first = CONFIG.FIRST_DATA_ROW;
  var maxRows = sheet.getMaxRows();
  var probe = [first, Math.max(first, lastRow), Math.min(maxRows, Math.max(first, lastRow + 1))];
  var seen = {}, out = [];
  var T = SpreadsheetApp.DataValidationCriteria;
  probe.forEach(function (row) {
    var rule = sheet.getRange(row, col).getDataValidation();
    if (!rule) return;
    var type = rule.getCriteriaType(), args = rule.getCriteriaValues(), items = [];
    if (type === T.VALUE_IN_LIST) items = args[0] || [];
    else if (type === T.VALUE_IN_RANGE && args[0]) {
      items = args[0].getValues().reduce(function (acc, r) { return acc.concat(r); }, []);
    }
    items.forEach(function (v) {
      var s = String(v), key = s.trim().toLowerCase();
      if (key && !seen[key]) { seen[key] = true; out.push(s); }
    });
  });
  return out;
}

function uniqueNonEmpty_(arr) {
  var seen = {}, out = [];
  arr.forEach(function (v) {
    var s = String(v == null ? '' : v), key = s.trim().toLowerCase();
    if (key && !seen[key]) { seen[key] = true; out.push(s); }
  });
  return out.sort();
}

/* ---------- Reading & serializing ---------- */

function buildPayload_(sheet, lastRow) {
  var tz = getTimeZone_(sheet);
  var cfg = aiConfig_();
  return {
    ok: true,
    tab: sheet.getName(),
    tabs: listTabs_(),
    options: getOptions_(sheet, lastRow),
    transactions: readTransactions_(sheet, lastRow, tz),
    today: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    generatedAt: Utilities.formatDate(new Date(), tz, 'HH:mm'),
    ai: { enabled: !!cfg.key, model: cfg.model }
  };
}

function readTransactions_(sheet, lastRow, tz) {
  var first = CONFIG.FIRST_DATA_ROW;
  if (lastRow < first) return [];
  var values = sheet.getRange(first, 1, lastRow - first + 1, CONFIG.NUM_COLS).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var date = toDate_(r[0]);
    if (!date) continue;
    var iso = Utilities.formatDate(date, tz, 'yyyy-MM-dd');
    var p = iso.split('-');
    var week = String(r[1] == null ? '' : r[1]).trim();
    out.push({
      row: i + first,
      tanggal: iso,
      year: Number(p[0]),
      month: Number(p[1]),
      week: week || weekLabel_(Number(p[2])),
      nama: String(r[3] == null ? '' : r[3]).trim(),
      kategori: String(r[4] == null ? '' : r[4]).trim(),
      keterangan: String(r[5] == null ? '' : r[5]),
      nominal: toNumber_(r[6])
    });
  }
  return out;
}

function toDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === 'string') {
    var m = v.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) {
      var d = new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]), 12);
      return isNaN(d.getTime()) ? null : d;
    }
  }
  return null;
}

function toNumber_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var digits = String(v == null ? '' : v).replace(/[^\d]/g, '');
  return digits ? Number(digits) : 0;
}

/* ---------- Validation ---------- */

function validateExpense_(form, options) {
  if (!form || typeof form !== 'object') throw new Error('Data form tidak terbaca.');
  var m = String(form.tanggal || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Tanggal wajib diisi dengan format yang benar.');
  var y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  var date = new Date(y, mo - 1, d, 12, 0, 0); // noon: no day shift across time zones
  if (isNaN(date.getTime()) || date.getFullYear() !== y || date.getMonth() !== mo - 1 || date.getDate() !== d) {
    throw new Error('Tanggal tidak valid.');
  }
  if (y < 2000 || y > 2100) throw new Error('Tahunnya kok aneh? Cek lagi tanggalnya.');

  var nama = matchOption_(form.nama, options.names);
  if (!nama) throw new Error('Nama wajib dipilih dari daftar.');
  var kategori = matchOption_(form.kategori, options.categories);
  if (!kategori) throw new Error('Kategori wajib dipilih dari daftar.');

  var ket = String(form.keterangan == null ? '' : form.keterangan).replace(/\s+/g, ' ').trim();
  if (!ket) throw new Error('Keterangan wajib diisi.');
  if (ket.length > CONFIG.MAX_KETERANGAN) throw new Error('Keterangan maksimal ' + CONFIG.MAX_KETERANGAN + ' karakter.');
  if (/^[=+\-@]/.test(ket)) ket = "'" + ket; // keep as text, never a formula

  var digits = String(form.nominal == null ? '' : form.nominal).replace(/[^\d]/g, '');
  var nominal = digits ? Number(digits) : 0;
  if (!(nominal > 0)) throw new Error('Nominal harus lebih dari Rp 0.');
  if (nominal > CONFIG.MAX_NOMINAL) throw new Error('Nominal terlalu besar untuk satu transaksi.');

  return { date: date, month: mo, nama: nama, kategori: kategori, keterangan: ket, nominal: nominal };
}

function matchOption_(input, list) {
  var key = String(input == null ? '' : input).trim().toLowerCase();
  if (!key) return null;
  for (var i = 0; i < list.length; i++) {
    if (String(list[i]).trim().toLowerCase() === key) return list[i];
  }
  return null;
}

/* ---------- Misc ---------- */

function formatRupiah_(n) {
  return 'Rp ' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function errorMessage_(err) {
  var msg = err && err.message ? err.message : String(err);
  if (/You do not have permission|Exception: Access denied|insufficient permission/i.test(msg)) {
    return 'Akun ini belum punya akses edit ke spreadsheet "Our Expenses". (' + msg + ')';
  }
  return msg;
}

/** Optional: run once from the editor to check your Gemini key and model. */
function testGemini() {
  var out = callGemini_('Balas JSON {"halo":"..."} dengan sapaan singkat bahasa Indonesia.', 'tes');
  Logger.log(JSON.stringify(out));
}
