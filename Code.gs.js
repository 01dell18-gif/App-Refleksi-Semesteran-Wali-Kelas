// ============================================================================
// GOOGLE APPS SCRIPT - SISTEM REFLEKSI PEMBAGIAN RAPOR (SISWA & ORANG TUA)
// Versi: 2.5.0
// ============================================================================
// Spreadsheet ID : 1WRhw4080E3CbfBAmA9Khg7HWNFC-q00FLF5a32Mq7Mw
// Script ID      : 1CV6VSTwJpwkB4YQGT9J4HinrrjlB3WAdH5izuJ5lD3QkwGVkmqr3Hy7H

var SPREADSHEET_ID = '1WRhw4080E3CbfBAmA9Khg7HWNFC-q00FLF5a32Mq7Mw';
var SHEET_SISWA = 'Refleksi_Siswa';
var SHEET_ORTU = 'Refleksi_Orang_Tua';
var SHEET_MASTER_SISWA = 'Data_Siswa';
var SHEET_DATA_MAPEL = 'Data_Mapel';
var SHEET_NILAI_LEGER = 'Nilai_Leger';
var SHEET_PENGATURAN = 'Pengaturan';

var HEADERS_SISWA = [
  'Timestamp',
  'NIS',
  'NISN',
  'Nama Siswa',
  'Kelas',
  '1. Perasaan Menjalani Semester Ini',
  '2. Hal Paling Dibanggakan Semester Ini',
  '3. Pelajaran Paling Disukai',
  '4. Hal yang Masih Ingin Ditingkatkan',
  '5. Target Semester Depan'
];

var HEADERS_ORTU = [
  'Timestamp',
  'NIS',
  'NISN',
  'Nama Anak',
  'Kelas',
  'Nama Orang Tua/Wali',
  '1. Perkembangan Belajar Anak',
  '2. Hal Paling Membanggakan dari Anak',
  '3. Hal yang Perlu Didampingi di Rumah',
  '4. Dukungan yang Akan Diberikan',
  '5. Harapan untuk Semester Depan',
  'TTD Digital Orang Tua'
];

var HEADERS_MASTER_SISWA = ['NIS', 'NISN', 'Nama Siswa', 'Kelas'];
var HEADERS_DATA_MAPEL = ['No', 'Kode Mapel', 'Mata Pelajaran', 'Kelas'];
var HEADERS_NILAI_LEGER_BASE = ['NIS', 'NISN', 'Nama Siswa', 'Kelas', 'Rata-Rata', '3 Mapel Tertinggi', 'Perlu Ditingkatkan'];

function styleHeaderRow(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#164B70')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function resetSheetWithHeaders(ss, sheetName, headers) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }
  styleHeaderRow(sheet, headers);
  return sheet;
}

function setupSheets() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // 0. Sheet Pengaturan (Kolom A: URL Web App, Kolom B: Password Wali Kelas)
  var sheetSetting = ss.getSheetByName(SHEET_PENGATURAN);
  if (!sheetSetting) {
    sheetSetting = ss.insertSheet(SHEET_PENGATURAN);
    styleHeaderRow(sheetSetting, ['URL Web App', 'Password Wali Kelas']);
    sheetSetting.getRange(2, 1, 1, 2).setValues([['', 'admin123']]);
  }

  // 1. Sheet Refleksi Siswa
  var sheetSiswa = ss.getSheetByName(SHEET_SISWA);
  if (!sheetSiswa) {
    sheetSiswa = ss.insertSheet(SHEET_SISWA);
    styleHeaderRow(sheetSiswa, HEADERS_SISWA);
  }

  // 2. Sheet Refleksi Orang Tua
  var sheetOrtu = ss.getSheetByName(SHEET_ORTU);
  if (!sheetOrtu) {
    sheetOrtu = ss.insertSheet(SHEET_ORTU);
    styleHeaderRow(sheetOrtu, HEADERS_ORTU);
  } else {
    var currentLastCol = sheetOrtu.getLastColumn();
    if (currentLastCol < HEADERS_ORTU.length) {
      styleHeaderRow(sheetOrtu, HEADERS_ORTU);
    }
  }

  // 3. Sheet Master Daftar Siswa (Lengkap NIS, NISN, Nama Siswa, Kelas)
  var sheetMaster = ss.getSheetByName(SHEET_MASTER_SISWA);
  if (!sheetMaster) {
    sheetMaster = ss.insertSheet(SHEET_MASTER_SISWA);
    styleHeaderRow(sheetMaster, HEADERS_MASTER_SISWA);
  }

  // 4. Sheet Data Mata Pelajaran (No, Kode Mapel, Mata Pelajaran, Kelas)
  var sheetMapel = ss.getSheetByName(SHEET_DATA_MAPEL);
  if (!sheetMapel) {
    sheetMapel = ss.insertSheet(SHEET_DATA_MAPEL);
    styleHeaderRow(sheetMapel, HEADERS_DATA_MAPEL);
  }

  // 5. Sheet Rekap Nilai Leger Lengkap
  var sheetNilai = ss.getSheetByName(SHEET_NILAI_LEGER);
  if (!sheetNilai) {
    sheetNilai = ss.insertSheet(SHEET_NILAI_LEGER);
    styleHeaderRow(sheetNilai, HEADERS_NILAI_LEGER_BASE);
  }

  return ss;
}

function getSettingsFromSheet(ss) {
  var sheetSetting = ss.getSheetByName(SHEET_PENGATURAN);
  var vals = sheetSetting.getDataRange().getValues();
  var webAppUrl = '';
  var password = '';
  if (vals.length >= 2) {
    webAppUrl = String(vals[1][0] || '').trim();
    password = String(vals[1][1] || '').trim();
  }
  return {
    webAppUrl: webAppUrl,
    password: password
  };
}

function extractFullDatabaseForAdmin(ss) {
  var sheetMapel = ss.getSheetByName(SHEET_DATA_MAPEL);
  var mapelVals = sheetMapel ? sheetMapel.getDataRange().getValues() : [];
  var subjectsList = [];
  if (mapelVals.length > 1) {
    for (var m = 1; m < mapelVals.length; m++) {
      var kode = String(mapelVals[m][1] || '').trim();
      var namaMapel = String(mapelVals[m][2] || '').trim();
      if (namaMapel !== '') {
        subjectsList.push({
          code: kode,
          name: namaMapel,
          kelas: String(mapelVals[m][3] || '').trim()
        });
      }
    }
  }

  var sheetNilai = ss.getSheetByName(SHEET_NILAI_LEGER);
  var nilaiVals = sheetNilai ? sheetNilai.getDataRange().getValues() : [];
  var fullStudents = [];

  if (nilaiVals.length > 1 && nilaiVals[0].length > 7) {
    var headers = nilaiVals[0];
    var subjHeaders = [];
    for (var c = 7; c < headers.length; c++) {
      var hTitle = String(headers[c] || '').trim();
      if (hTitle !== '') {
        subjHeaders.push({ colIdx: c, name: hTitle });
      }
    }

    if (subjectsList.length === 0 && subjHeaders.length > 0) {
      for (var sh = 0; sh < subjHeaders.length; sh++) {
        subjectsList.push({ code: 'MP-' + (sh + 1), name: subjHeaders[sh].name, kelas: '' });
      }
    }

    for (var r = 1; r < nilaiVals.length; r++) {
      var row = nilaiVals[r];
      var nm = String(row[2] || '').trim();
      if (nm === '') continue;

      var nisVal = String(row[0] || '').trim();
      var nisnVal = String(row[1] || '').trim();
      var klsVal = String(row[3] || '').trim() || 'XI DKV 2';

      var grades = [];
      var gradeMap = {};
      for (var s = 0; s < subjHeaders.length; s++) {
        var rawScore = row[subjHeaders[s].colIdx];
        if (rawScore !== '' && rawScore !== null && rawScore !== undefined) {
          var numScore = parseFloat(String(rawScore).replace(',', '.'));
          if (!isNaN(numScore)) {
            grades.push({ subject: subjHeaders[s].name, score: numScore });
            gradeMap[subjHeaders[s].name] = numScore;
          }
        }
      }

      if (grades.length > 0) {
        var sum = 0;
        for (var g = 0; g < grades.length; g++) sum += grades[g].score;
        var avg = sum / grades.length;

        var sortedDesc = grades.slice().sort(function(a, b) { return b.score - a.score; });
        var top3 = sortedDesc.slice(0, 3);
        var sortedAsc = grades.slice().sort(function(a, b) { return a.score - b.score; });
        var needImp = sortedAsc.slice(0, 3);

        fullStudents.push({
          nis: nisVal,
          nisn: nisnVal,
          name: nm,
          kelas: klsVal,
          grades: grades,
          gradeMap: gradeMap,
          average: avg,
          subjectCount: grades.length,
          top3: top3,
          needImprovement: needImp
        });
      }
    }
  }

  return {
    subjects: subjectsList,
    fullStudents: fullStudents
  };
}

function extractReflectionsMap(ss) {
  var siswaMap = {};
  var ortuMap = {};

  var formatTs = function(val) {
    if (!val) return '';
    if (val instanceof Date) {
      return Utilities.formatDate(val, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
    }
    return String(val);
  };

  var sSiswa = ss.getSheetByName(SHEET_SISWA);
  if (sSiswa) {
    var dSiswa = sSiswa.getDataRange().getValues();
    for (var i = 1; i < dSiswa.length; i++) {
      var r = dSiswa[i];
      var nis = String(r[1] || '').trim();
      var nama = String(r[3] || '').trim();
      if (!nama && !nis) continue;
      var obj = {
        timestamp: formatTs(r[0]),
        nis: nis,
        nisn: String(r[2] || '').trim(),
        namaSiswa: nama,
        kelas: String(r[4] || '').trim(),
        q1: String(r[5] || '').trim(),
        q2: String(r[6] || '').trim(),
        q3: String(r[7] || '').trim(),
        q4: String(r[8] || '').trim(),
        q5: String(r[9] || '').trim()
      };
      if (nis) siswaMap['nis:' + nis] = obj;
      if (nama) siswaMap['name:' + nama.toLowerCase()] = obj;
    }
  }

  var sOrtu = ss.getSheetByName(SHEET_ORTU);
  if (sOrtu) {
    var dOrtu = sOrtu.getDataRange().getValues();
    for (var j = 1; j < dOrtu.length; j++) {
      var ro = dOrtu[j];
      var nisO = String(ro[1] || '').trim();
      var namaO = String(ro[3] || '').trim();
      if (!namaO && !nisO) continue;
      var objO = {
        timestamp: formatTs(ro[0]),
        nis: nisO,
        nisn: String(ro[2] || '').trim(),
        namaAnak: namaO,
        kelas: String(ro[4] || '').trim(),
        namaOrtu: String(ro[5] || '').trim(),
        q1: String(ro[6] || '').trim(),
        q2: String(ro[7] || '').trim(),
        q3: String(ro[8] || '').trim(),
        q4: String(ro[9] || '').trim(),
        q5: String(ro[10] || '').trim(),
        ttdDataUrl: String(ro[11] || '').trim()
      };
      if (nisO) ortuMap['nis:' + nisO] = objO;
      if (namaO) ortuMap['name:' + namaO.toLowerCase()] = objO;
    }
  }

  return {
    siswa: siswaMap,
    ortu: ortuMap
  };
}

// ============================================================================
// FUNGSI RPC UNTUK GOOGLE.SCRIPT.RUN (MODE /exec)
// ============================================================================
function getInitialDataForClient() {
  var ss = setupSheets();
  var settings = getSettingsFromSheet(ss);
  var students = extractStudentListFromSpreadsheet(ss);
  var adminDb = extractFullDatabaseForAdmin(ss);
  var reflections = extractReflectionsMap(ss);
  return {
    webAppUrl: settings.webAppUrl,
    students: students,
    subjects: adminDb.subjects,
    fullStudents: adminDb.fullStudents,
    reflections: reflections
  };
}

function verifyPasswordFromClient(inputPass) {
  var ss = setupSheets();
  var settings = getSettingsFromSheet(ss);
  var cleanPass = String(inputPass || '').trim();
  var isValid = (settings.password !== '' && cleanPass === settings.password);
  return {
    status: isValid ? 'success' : 'error',
    valid: isValid,
    message: isValid ? 'Autentikasi berhasil.' : 'Password tidak sesuai dengan Sheet Pengaturan kolom B.'
  };
}

function syncStudentsFromClient(payload) {
  return processSyncStudents(payload);
}

function submitReflectionFromClient(payload) {
  return processSubmitReflection(payload);
}

function clearAllDatabaseFromClient(password) {
  return processClearAllDatabase(password);
}

// ============================================================================
// HTTP ENDPOINTS (doGet & doPost)
// ============================================================================
function doGet(e) {
  try {
    var ss = setupSheets();
    if (!e || !e.parameter || !e.parameter.action) {
      return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle('Portal Refleksi Pembagian Rapor')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    var action = e.parameter.action;
    var settings = getSettingsFromSheet(ss);

    if (action === 'verifyPassword') {
      var inputPass = (e && e.parameter && e.parameter.password) ? String(e.parameter.password).trim() : '';
      var isValid = (settings.password !== '' && inputPass === settings.password);
      return createJsonResponse({
        status: isValid ? 'success' : 'error',
        valid: isValid,
        message: isValid ? 'Password valid.' : 'Password tidak sesuai dengan Sheet Pengaturan kolom B.'
      });
    }

    if (action === 'getReflections') {
      var sSiswa = ss.getSheetByName(SHEET_SISWA).getDataRange().getValues();
      var sOrtu = ss.getSheetByName(SHEET_ORTU).getDataRange().getValues();
      return createJsonResponse({
        status: 'success',
        siswa: sSiswa.slice(1),
        ortu: sOrtu.slice(1)
      });
    }

    var students = extractStudentListFromSpreadsheet(ss);
    var adminDb = extractFullDatabaseForAdmin(ss);
    var reflections = extractReflectionsMap(ss);
    return createJsonResponse({
      status: 'success',
      webAppUrl: settings.webAppUrl,
      students: students,
      subjects: adminDb.subjects,
      fullStudents: adminDb.fullStudents,
      reflections: reflections
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: err.toString()
    });
  }
}

function doPost(e) {
  try {
    var ss = setupSheets();
    var rawData = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(rawData);
    var action = payload.action || 'submitReflection';

    if (action === 'verifyPassword') {
      var settings = getSettingsFromSheet(ss);
      var inputPass = String(payload.password || '').trim();
      var isValid = (settings.password !== '' && inputPass === settings.password);
      return createJsonResponse({
        status: isValid ? 'success' : 'error',
        valid: isValid,
        message: isValid ? 'Autentikasi berhasil.' : 'Password salah! Periksa kembali Sheet Pengaturan kolom B.'
      });
    }

    if (action === 'syncStudents') {
      return createJsonResponse(processSyncStudents(payload));
    }

    if (action === 'clearAllDatabase') {
      return createJsonResponse(processClearAllDatabase(payload.password || ''));
    }

    return createJsonResponse(processSubmitReflection(payload));
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: 'Gagal memproses permintaan: ' + err.toString()
    });
  }
}

// ============================================================================
// PROSES HAPUS SELURUH DATA DATABASE (MENJAGA SHEET PENGATURAN TETAP AMAN)
// ============================================================================
function processClearAllDatabase(inputPass) {
  var ss = setupSheets();
  var settings = getSettingsFromSheet(ss);
  var cleanPass = String(inputPass || '').trim();

  if (settings.password !== '' && cleanPass !== settings.password) {
    return {
      status: 'error',
      message: 'Akses ditolak: Password Wali Kelas tidak valid untuk menghapus database.'
    };
  }

  // Bersihkan 5 sheet data operasional dan kembalikan header rapi (Sheet Pengaturan tidak disentuh)
  resetSheetWithHeaders(ss, SHEET_MASTER_SISWA, HEADERS_MASTER_SISWA);
  resetSheetWithHeaders(ss, SHEET_DATA_MAPEL, HEADERS_DATA_MAPEL);
  resetSheetWithHeaders(ss, SHEET_NILAI_LEGER, HEADERS_NILAI_LEGER_BASE);
  resetSheetWithHeaders(ss, SHEET_SISWA, HEADERS_SISWA);
  resetSheetWithHeaders(ss, SHEET_ORTU, HEADERS_ORTU);

  return {
    status: 'success',
    message: 'Seluruh data database (Data_Siswa, Data_Mapel, Nilai_Leger, Refleksi_Siswa, Refleksi_Orang_Tua) berhasil dihapus. Sheet Pengaturan tetap aman.'
  };
}

// ============================================================================
// PROSES SINKRONISASI DATA SISWA, MAPEL & NILAI LEGER
// ============================================================================
function processSyncStudents(payload) {
  var ss = setupSheets();
  var list = payload.students || [];
  var subjects = payload.subjects || [];

  var sheetMaster = resetSheetWithHeaders(ss, SHEET_MASTER_SISWA, HEADERS_MASTER_SISWA);
  if (list.length > 0) {
    var rows = [];
    for (var i = 0; i < list.length; i++) {
      rows.push([
        list[i].nis || '',
        list[i].nisn || '',
        list[i].name || '',
        list[i].kelas || 'XI DKV 2'
      ]);
    }
    sheetMaster.getRange(2, 1, rows.length, 4).setValues(rows);
    sheetMaster.getRange(2, 1, rows.length, 2).setNumberFormat('@');
  }

  // Simpan daftar mata pelajaran beserta kode aslinya ke sheet Data_Mapel
  var normalizedSubjects = [];
  if (subjects.length > 0) {
    var sheetMapel = resetSheetWithHeaders(ss, SHEET_DATA_MAPEL, HEADERS_DATA_MAPEL);
    var mapelRows = [];
    var kelasUtama = list.length > 0 ? (list[0].kelas || 'XI DKV 2') : 'XI DKV 2';
    for (var m = 0; m < subjects.length; m++) {
      var item = subjects[m];
      var kode = typeof item === 'object' ? (item.code || ('MP-' + (m + 1))) : ('MP-' + (m + 1));
      var nama = typeof item === 'object' ? (item.name || '') : String(item);
      normalizedSubjects.push(nama);
      mapelRows.push([m + 1, kode, nama, kelasUtama]);
    }
    sheetMapel.getRange(2, 1, mapelRows.length, 4).setValues(mapelRows);
  }

  // Simpan rekap nilai lengkap ke sheet Nilai_Leger
  if (list.length > 0) {
    var headersNilai = HEADERS_NILAI_LEGER_BASE.slice();
    for (var sIdx = 0; sIdx < normalizedSubjects.length; sIdx++) {
      headersNilai.push(normalizedSubjects[sIdx]);
    }
    var sheetNilai = resetSheetWithHeaders(ss, SHEET_NILAI_LEGER, headersNilai);

    var nilaiRows = [];
    for (var rIdx = 0; rIdx < list.length; rIdx++) {
      var st = list[rIdx];
      var gradeMap = st.gradeMap || {};
      var rowArr = [
        st.nis || '',
        st.nisn || '',
        st.name || '',
        st.kelas || 'XI DKV 2',
        st.average !== undefined ? Number(st.average).toFixed(2) : '',
        st.top3Text || '',
        st.needImpText || ''
      ];
      for (var cIdx = 0; cIdx < normalizedSubjects.length; cIdx++) {
        var subjName = normalizedSubjects[cIdx];
        rowArr.push(gradeMap[subjName] !== undefined ? gradeMap[subjName] : '');
      }
      nilaiRows.push(rowArr);
    }
    sheetNilai.getRange(2, 1, nilaiRows.length, headersNilai.length).setValues(nilaiRows);
    sheetNilai.getRange(2, 1, nilaiRows.length, 2).setNumberFormat('@');
  }

  return {
    status: 'success',
    message: 'Berhasil menyimpan ' + list.length + ' siswa & ' + normalizedSubjects.length + ' mata pelajaran ke Database (Data_Siswa, Data_Mapel, Nilai_Leger)!'
  };
}

// ============================================================================
// PROSES SIMPAN REFLEKSI SISWA & ORANG TUA (+ TTD DIGITAL)
// ============================================================================
function processSubmitReflection(payload) {
  var ss = setupSheets();
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

  if (payload.role === 'siswa') {
    var sheet = ss.getSheetByName(SHEET_SISWA);
    sheet.appendRow([
      timestamp,
      payload.nis || '',
      payload.nisn || '',
      payload.namaSiswa || '',
      payload.kelas || '',
      payload.q1_perasaan || '',
      payload.q2_banggakan || '',
      payload.q3_sukai || '',
      payload.q4_tingkatkan || '',
      payload.q5_target || ''
    ]);
    return {
      status: 'success',
      message: 'Refleksi Diri Siswa berhasil disimpan ke Spreadsheet!'
    };
  }

  if (payload.role === 'ortu') {
    var sheetO = ss.getSheetByName(SHEET_ORTU);
    sheetO.appendRow([
      timestamp,
      payload.nis || '',
      payload.nisn || '',
      payload.namaSiswa || '',
      payload.kelas || '',
      payload.namaOrtu || '',
      payload.q1_perkembangan || '',
      payload.q2_banggakan || '',
      payload.q3_dampingi || '',
      payload.q4_dukungan || '',
      payload.q5_harapan || '',
      payload.ttdDataUrl || ''
    ]);
    return {
      status: 'success',
      message: 'Refleksi & TTD Digital Orang Tua berhasil disimpan ke Spreadsheet!'
    };
  }

  return {
    status: 'error',
    message: 'Status pengisi (siswa/ortu) tidak valid.'
  };
}

function extractStudentListFromSpreadsheet(ss) {
  var sheetMaster = ss.getSheetByName(SHEET_MASTER_SISWA);
  var masterData = sheetMaster.getDataRange().getValues();
  if (masterData.length > 1) {
    var list = [];
    for (var m = 1; m < masterData.length; m++) {
      var nisVal = String(masterData[m][0] || '').trim();
      var nisnVal = String(masterData[m][1] || '').trim();
      var nm = String(masterData[m][2] || '').trim();
      if (nm !== '') {
        list.push({
          nis: nisVal,
          nisn: nisnVal,
          name: nm,
          kelas: masterData[m][3] ? String(masterData[m][3]).trim() : 'XI DKV 2'
        });
      }
    }
    if (list.length > 0) return list;
  }

  var ignorePrefixes = ['jumlah', 'rata', 'rerata', 'nilai', 'total', 'keterangan', 'wali kelas'];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sName = sheets[i].getName();
    if (sName === SHEET_SISWA || sName === SHEET_ORTU || sName === SHEET_MASTER_SISWA || sName === SHEET_DATA_MAPEL || sName === SHEET_NILAI_LEGER || sName === SHEET_PENGATURAN) continue;
    var vals = sheets[i].getDataRange().getValues();
    var nameCol = -1;
    var nisCol = -1;
    var nisnCol = -1;
    var headerRow = -1;
    for (var r = 0; r < Math.min(15, vals.length); r++) {
      for (var c = 0; c < vals[r].length; c++) {
        var cell = String(vals[r][c] || '').trim().toLowerCase();
        if (cell === 'nama' || cell === 'nama siswa' || cell === 'nama peserta didik') {
          nameCol = c;
          headerRow = r;
        } else if (cell === 'nis') {
          nisCol = c;
        } else if (cell === 'nisn') {
          nisnCol = c;
        }
      }
      if (nameCol !== -1) break;
    }
    if (nameCol !== -1) {
      var results = [];
      for (var rowIdx = headerRow + 1; rowIdx < vals.length; rowIdx++) {
        var raw = String(vals[rowIdx][nameCol] || '').trim();
        var lowerRaw = raw.toLowerCase();
        var isIgnored = false;
        for (var k = 0; k < ignorePrefixes.length; k++) {
          if (lowerRaw.indexOf(ignorePrefixes[k]) === 0) {
            isIgnored = true;
            break;
          }
        }
        if (raw.length >= 3 && !isIgnored) {
          results.push({
            nis: nisCol !== -1 ? String(vals[rowIdx][nisCol] || '').trim() : '',
            nisn: nisnCol !== -1 ? String(vals[rowIdx][nisnCol] || '').trim() : '',
            name: toTitleCase(raw),
            kelas: sName
          });
        }
      }
      if (results.length > 0) return results;
    }
  }
  return [];
}

function toTitleCase(str) {
  var words = str.toLowerCase().split(' ');
  for (var i = 0; i < words.length; i++) {
    if (words[i].length > 0) {
      words[i] = words[i].charAt(0).toUpperCase() + words[i].slice(1);
    }
  }
  return words.join(' ');
}

function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
