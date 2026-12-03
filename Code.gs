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
    var action = body.action || 'SYNC_PUSH';

    var storeSheet = getOrCreateSheet(ss, 'DB_JSON_' + taKey, true);
    var existing = readChunkedJson(storeSheet) || {
      masterSiswa: [],
      masterPembimbing: [],
      capaianData: [],
      users: []
    };

    if (action === 'UPSERT_CAPAIAN' && body.item) {
      var capList = Array.isArray(existing.capaianData) ? existing.capaianData : [];
      var item = body.item;
      var updated = false;
      for (var i = 0; i < capList.length; i++) {
        if (String(capList[i].nipd) === String(item.nipd) || Number(capList[i].id) === Number(item.id)) {
          item.id = capList[i].id || item.id;
          capList[i] = item;
          updated = true;
          break;
        }
      }
      if (!updated) {
        capList.push(item);
      }
      existing.capaianData = capList;
      existing.syncedAt = body.syncedAt || existing.syncedAt || '';
      writeChunkedJson(storeSheet, existing);
      writeReadableCapaianSheet(ss, taKey, existing.capaianData, existing.masterSiswa || []);
      return jsonResponse({ status: 'ok', action: action, count: capList.length });
    }

    if (action === 'DELETE_CAPAIAN' && body.id !== undefined) {
      var remaining = (Array.isArray(existing.capaianData) ? existing.capaianData : []).filter(function(c) {
        return Number(c.id) !== Number(body.id);
      });
      existing.capaianData = remaining;
      existing.syncedAt = body.syncedAt || existing.syncedAt || '';
      writeChunkedJson(storeSheet, existing);
      writeReadableCapaianSheet(ss, taKey, existing.capaianData, existing.masterSiswa || []);
      return jsonResponse({ status: 'ok', action: action, count: remaining.length });
    }

    var syncScope = body.syncScope || 'full';
    var masterSiswa = Array.isArray(body.masterSiswa) ? body.masterSiswa : (existing.masterSiswa || []);
    var masterPembimbing = Array.isArray(body.masterPembimbing) ? body.masterPembimbing : (existing.masterPembimbing || []);
    var capaianData = (syncScope === 'users_pembimbing' || syncScope === 'master') && Array.isArray(existing.capaianData) && existing.capaianData.length > 0
      ? existing.capaianData
      : (Array.isArray(body.capaianData) ? body.capaianData : []);
    var users = Array.isArray(body.users) ? body.users : (existing.users || []);

    // 1. Simpan state JSON per Tahun Ajaran (dipecah per chunk agar aman > 50rb karakter)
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

function computeCapaianNilaiSheet(c) {
  if (!c || !c.media) return '-';
  if (c.media === "Al-Qur'an") {
    var surahNo = Number(c.surahNo || 1);
    var ayat = Number(c.ayat || 1);
    return (surahNo > 2 || (surahNo === 2 && ayat >= 286)) ? 92 : 91;
  }
  var page = Number(c.jilidPage || 1);
  var rules = {
    'Jilid 1': { low: 80, high: 82 },
    'Jilid 2': { low: 83, high: 84 },
    'Jilid 3': { low: 85, high: 86 },
    'Jilid 4': { low: 87, high: 88 },
    'Jilid 5': { low: 89, high: 90 }
  };
  var rule = rules[c.media] || rules['Jilid 1'];
  return page > 15 ? rule.high : rule.low;
}

function writeReadableCapaianSheet(ss, taKey, capaianData, masterSiswa) {
  var sheet = getOrCreateSheet(ss, 'CAPAIAN_' + taKey, false);
  var headers = [
    'NIPD', 'Nama Siswa', 'L/P', 'Kelas', 'Pembimbing',
    'Media', 'Capaian (Halaman / Surah)', 'Ayat', 'Hafalan (Juz 30)',
    'Nilai', 'Catatan Guru', 'Status Record', 'Tgl Update'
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
    var hafNo = Number(c.hafalanSurahNo || 0);
    var hafOrderNo = hafNo >= 78 ? (hafNo - 77) : hafNo;
    var hafLabel = hafNo >= 78
      ? (hafOrderNo + '. ' + (SURAH_NAMES[hafNo - 1] || ('Surah ' + hafNo)) + ' : Ayat ' + Number(c.hafalanAyat || 1))
      : '-';
    var recordLabel = c.recordColor === 'merah' ? 'Mengulang (Merah)' : 'Lanjut (Hijau)';

    rows.push([
      String(c.nipd || ''),
      st.name || '',
      st.gender || '',
      st.className || '',
      c.teacher || '',
      c.media || '',
      capaianLabel,
      isQuran ? Number(c.ayat || 1) : '-',
      hafLabel,
      computeCapaianNilaiSheet(c),
      c.teacherNote || '',
      recordLabel,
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
    var isFlexible = classes.length === 0;
    var totalBinaan = isFlexible
      ? masterSiswa.length
      : masterSiswa.filter(function(s) {
          return classes.indexOf(s.className) !== -1;
        }).length;
    rows.push([
      idx + 1,
      p.name || '',
      isFlexible ? 'Semua Kelas (Fleksibel)' : classes.join(', '),
      totalBinaan
    ]);
  });
  writeFormattedTable(sheet, rows, []);
}

function writeReadableUsersSheet(ss, users, masterPembimbing) {
  var sheet = getOrCreateSheet(ss, 'DATA_USER', false);
  var rows = [['No', 'ID User', 'Nama Lengkap', 'Username', 'Password', 'Role', 'Kelas Bimbingan', 'Status']];

  users.forEach(function(u, idx) {
    rows.push([
      idx + 1,
      String(u.id || ''),
      u.fullName || '',
      String(u.username || ''),
      String(u.password || ''),
      u.role || 'Pembimbing',
      'Semua Kelas',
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