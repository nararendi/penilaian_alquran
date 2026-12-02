/**
 * GOOGLE APPS SCRIPT BACKEND (Code.gs)
 * Aplikasi: DATA CAPAIAN MAPEL AL QURAN SMK ASSALAAM
 *
 * Cara Pasang:
 * 1. Buka Google Spreadsheet baru -> Extensions > Apps Script.
 * 2. Hapus isi default, lalu tempel seluruh kode ini dan Save (Ctrl+S).
 * 3. Klik Deploy > New deployment > Type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Salin Web app URL (.../exec), lalu tempel ke menu Setting di web app:
 *    kolom "URL Web App Google Apps Script (Endpoint API) *".
 */

var JSON_CHUNK_SIZE = 40000;

var SURAH_NAMES = [
  "Al-Fatihah", "Al-Baqarah", "Ali 'Imran", "An-Nisa'", "Al-Ma'idah", "Al-An'am",
  "Al-A'raf", "Al-Anfal", "At-Taubah", "Yunus", "Hud", "Yusuf", "Ar-Ra'd", "Ibrahim",
  "Al-Hijr", "An-Nahl", "Al-Isra'", "Al-Kahf", "Maryam", "Ta-Ha", "Al-Anbiya'",
  "Al-Hajj", "Al-Mu'minun", "An-Nur", "Al-Furqan", "Asy-Syu'ara'", "An-Naml",
  "Al-Qasas", "Al-'Ankabut", "Ar-Rum", "Luqman", "As-Sajdah", "Al-Ahzab", "Saba'",
  "Fatir", "Ya-Sin", "As-Saffat", "Sad", "Az-Zumar", "Ghafir", "Fussilat",
  "Asy-Syura", "Az-Zukhruf", "Ad-Dukhan", "Al-Jasiyah", "Al-Ahqaf", "Muhammad",
  "Al-Fath", "Al-Hujurat", "Qaf", "Az-Zariyat", "At-Tur", "An-Najm", "Al-Qamar",
  "Ar-Rahman", "Al-Waqi'ah", "Al-Hadid", "Al-Mujadilah", "Al-Hasyr", "Al-Mumtahanah",
  "As-Saff", "Al-Jumu'ah", "Al-Munafiqun", "At-Tagabun", "At-Talaq", "At-Tahrim",
  "Al-Mulk", "Al-Qalam", "Al-Haqqah", "Al-Ma'arij", "Nuh", "Al-Jinn", "Al-Muzzammil",
  "Al-Muddassir", "Al-Qiyamah", "Al-Insan", "Al-Mursalat", "An-Naba'", "An-Nazi'at",
  "'Abasa", "At-Takwir", "Al-Infitar", "Al-Mutaffifin", "Al-Insyiqaq", "Al-Buruj",
  "At-Tariq", "Al-A'la", "Al-Gasyiyah", "Al-Fajr", "Al-Balad", "Asy-Syams", "Al-Lail",
  "Ad-Duha", "Asy-Syarh", "At-Tin", "Al-'Alaq", "Al-Qadr", "Al-Bayyinah",
  "Az-Zalzalah", "Al-'Adiyat", "Al-Qari'ah", "At-Takasur", "Al-'Asr", "Al-Humazah",
  "Al-Fil", "Quraisy", "Al-Ma'un", "Al-Kausar", "Al-Kafirun", "An-Nasr",
  "Al-Lahab", "Al-Ikhlas", "Al-Falaq", "An-Nas"
];

function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var ss = getTargetSpreadsheet(params.sheetId || params.sheetUrl || '');
    var taKey = normalizeTA(params.ta || '2026/2027');

    var taSheet = ss.getSheetByName('DB_JSON_' + taKey);
    var taData = taSheet ? readChunkedJson(taSheet) : null;
    if (!taData) {
      taData = { masterSiswa: [], masterPembimbing: [], capaianData: [], users: [] };
    }

    var usersSheet = ss.getSheetByName('DB_USERS');
    var globalUsers = usersSheet ? readChunkedJson(usersSheet) : null;
    var users = (Array.isArray(globalUsers) && globalUsers.length > 0)
      ? globalUsers
      : (taData.users || []);

    return jsonResponse({
      status: 'ok',
      academicYear: taKey.replace('_', '/'),
      masterSiswa: taData.masterSiswa || [],
      masterPembimbing: taData.masterPembimbing || [],
      capaianData: taData.capaianData || [],
      users: users
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: 'error', message: 'Payload kosong' });
    }

    var body = JSON.parse(e.postData.contents);
    var ss = getTargetSpreadsheet(body.sheetId || body.sheetUrl || '');
    var taKey = normalizeTA(body.academicYear || '2026/2027');

    var masterSiswa = Array.isArray(body.masterSiswa) ? body.masterSiswa : [];
    var masterPembimbing = Array.isArray(body.masterPembimbing) ? body.masterPembimbing : [];
    var capaianData = Array.isArray(body.capaianData) ? body.capaianData : [];
    var users = Array.isArray(body.users) ? body.users : [];

    // 1. Simpan state JSON per Tahun Ajaran (dipecah per chunk agar aman > 50rb karakter)
    var storeSheet = getOrCreateSheet(ss, 'DB_JSON_' + taKey, true);
    writeChunkedJson(storeSheet, {
      masterSiswa: masterSiswa,
      masterPembimbing: masterPembimbing,
      capaianData: capaianData,
      users: users,
      syncedAt: body.syncedAt || ''
    });

    // 2. Simpan daftar user lintas Tahun Ajaran
    if (users.length > 0) {
      var usersSheet = getOrCreateSheet(ss, 'DB_USERS', true);
      writeChunkedJson(usersSheet, users);
    }

    // 3. Tulis tabel rapi yang mudah dibaca di Google Sheets
    writeReadableCapaianSheet(ss, taKey, capaianData, masterSiswa);
    writeReadableSiswaSheet(ss, taKey, masterSiswa);
    writeReadablePembimbingSheet(ss, taKey, masterPembimbing, masterSiswa);
    writeReadableUsersSheet(ss, users, masterPembimbing);

    return jsonResponse({
      status: 'ok',
      academicYear: taKey.replace('_', '/'),
      counts: {
        siswa: masterSiswa.length,
        pembimbing: masterPembimbing.length,
        capaian: capaianData.length,
        users: users.length
      }
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getTargetSpreadsheet(idOrUrl) {
  if (idOrUrl && String(idOrUrl).trim() !== '') {
    var val = String(idOrUrl).trim();
    if (val.indexOf('http') === 0) {
      return SpreadsheetApp.openByUrl(val);
    }
    return SpreadsheetApp.openById(val);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function normalizeTA(ta) {
  return String(ta || '2026/2027').trim().replace(/\//g, '_');
}

function getOrCreateSheet(ss, name, shouldHide) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (shouldHide && !sheet.isSheetHidden()) {
    try {
      sheet.hideSheet();
    } catch (e) {
      // Abaikan jika ini satu-satunya sheet yang terlihat
    }
  }
  return sheet;
}

function writeChunkedJson(sheet, dataObj) {
  var jsonStr = JSON.stringify(dataObj);
  var chunks = [];
  for (var i = 0; i < jsonStr.length; i += JSON_CHUNK_SIZE) {
    chunks.push([jsonStr.slice(i, i + JSON_CHUNK_SIZE)]);
  }
  if (chunks.length === 0) {
    chunks.push(['{}']);
  }
  sheet.clearContents();
  sheet.getRange(1, 1, chunks.length, 1).setValues(chunks);
}

function readChunkedJson(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;
  var values = sheet.getRange(1, 1, lastRow, 1).getValues();
  var combined = values.map(function(row) {
    return row[0] ? String(row[0]) : '';
  }).join('');
  if (!combined) return null;
  try {
    return JSON.parse(combined);
  } catch (e) {
    return null;
  }
}

function writeReadableCapaianSheet(ss, taKey, capaianData, masterSiswa) {
  var sheet = getOrCreateSheet(ss, 'CAPAIAN_' + taKey, false);
  var headers = [
    'NIPD', 'Nama Siswa', 'L/P', 'Kelas', 'Pembimbing',
    'Media', 'Capaian (Halaman / Surah)', 'Ayat',
    'Target (Juz)', 'Aktual (Juz)', 'Warna Record', 'Tgl Update'
  ];

  var siswaMap = {};
  masterSiswa.forEach(function(s) {
    siswaMap[String(s.nipd)] = s;
  });

  var rows = [headers];
  capaianData.forEach(function(c) {
    var st = siswaMap[String(c.nipd)] || {};
    var isQuran = c.media === "Al-Qur'an";
    var surahIdx = Number(c.surahNo || 1) - 1;
    var surahName = SURAH_NAMES[surahIdx] || ('Surah No. ' + (c.surahNo || 1));
    var capaianLabel = isQuran
      ? ((c.surahNo || 1) + '. ' + surahName)
      : ('Hal. ' + (c.jilidPage || 1) + (c.jilidNote ? ' (' + c.jilidNote + ')' : ''));

    rows.push([
      String(c.nipd || ''),
      st.name || '',
      st.gender || '',
      st.className || '',
      c.teacher || '',
      c.media || '',
      capaianLabel,
      isQuran ? Number(c.ayat || 1) : '-',
      isQuran ? Number(c.target || 0) : '-',
      isQuran ? Number(c.actual || 0) : '-',
      c.recordColor || '',
      c.updatedAt || ''
    ]);
  });

  writeFormattedTable(sheet, rows, [1]);
}

function writeReadableSiswaSheet(ss, taKey, masterSiswa) {
  var sheet = getOrCreateSheet(ss, 'MASTER_SISWA_' + taKey, false);
  var rows = [['No', 'NIPD', 'Nama Siswa', 'L/P', 'Kelas']];
  masterSiswa.forEach(function(s, idx) {
    rows.push([
      idx + 1,
      String(s.nipd || ''),
      s.name || '',
      s.gender || '',
      s.className || ''
    ]);
  });
  writeFormattedTable(sheet, rows, [2]);
}

function writeReadablePembimbingSheet(ss, taKey, masterPembimbing, masterSiswa) {
  var sheet = getOrCreateSheet(ss, 'PEMBIMBING_' + taKey, false);
  var rows = [['No', 'Nama Pembimbing', 'Kelas Bimbingan', 'Jumlah Siswa Binaan']];
  masterPembimbing.forEach(function(p, idx) {
    var classes = Array.isArray(p.classes) ? p.classes : [];
    var totalBinaan = masterSiswa.filter(function(s) {
      return classes.indexOf(s.className) !== -1;
    }).length;
    rows.push([
      idx + 1,
      p.name || '',
      classes.join(', '),
      totalBinaan
    ]);
  });
  writeFormattedTable(sheet, rows, []);
}

function writeReadableUsersSheet(ss, users, masterPembimbing) {
  var sheet = getOrCreateSheet(ss, 'DATA_USER', false);
  var rows = [['No', 'ID User', 'Nama Lengkap', 'Username', 'Password', 'Role', 'Kelas Bimbingan', 'Status']];
  var pembimbingList = Array.isArray(masterPembimbing) ? masterPembimbing : [];

  users.forEach(function(u, idx) {
    var isSuper = u.role === 'Super User';
    var kelasLabel = 'Semua Kelas';
    if (!isSuper) {
      var linkedP = null;
      for (var i = 0; i < pembimbingList.length; i++) {
        var p = pembimbingList[i];
        if ((u.pembimbingId && Number(p.id) === Number(u.pembimbingId)) ||
            (p.name && u.fullName && String(p.name).toLowerCase() === String(u.fullName).toLowerCase())) {
          linkedP = p;
          break;
        }
      }
      kelasLabel = (linkedP && Array.isArray(linkedP.classes) && linkedP.classes.length > 0)
        ? linkedP.classes.join(', ')
        : 'Belum ada kelas';
    }

    rows.push([
      idx + 1,
      String(u.id || ''),
      u.fullName || '',
      String(u.username || ''),
      String(u.password || ''),
      u.role || 'Pembimbing',
      kelasLabel,
      u.status || 'Aktif'
    ]);
  });

  writeFormattedTable(sheet, rows, [2, 4, 5]);
}

function writeFormattedTable(sheet, rows, textCols) {
  sheet.clear();
  if (!rows || rows.length === 0) return;

  var numRows = rows.length;
  var numCols = rows[0].length;
  if (Array.isArray(textCols) && numRows > 1) {
    textCols.forEach(function(colIdx) {
      sheet.getRange(2, colIdx, numRows - 1, 1).setNumberFormat('@');
    });
  }
  sheet.getRange(1, 1, numRows, numCols).setValues(rows);

  var headerRange = sheet.getRange(1, 1, 1, numCols);
  headerRange
    .setFontWeight('bold')
    .setBackground('#059669')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
