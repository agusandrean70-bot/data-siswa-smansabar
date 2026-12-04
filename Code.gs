/**
 * ============================================================================
 * SERVER BACKEND API - SMAN 1 BANJAR WEB APP
 * ============================================================================
 */

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('Sistem Buku Induk & Kartu Pelajar Digital - SMAN 1 BANJAR')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createTemplateFromFile(filename).getRawContent();
}

function formatHeaderRow(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  sheet.getRange(1, 1, 1, lastCol)
    .setFontWeight("bold")
    .setBackground("#1e293b")
    .setFontColor("#00ffaa");
  sheet.setFrozenRows(1);
}

function ensureSheetWithHeaders(sheetName) {
  const targetSheet = sheetName || DEFAULT_SHEET_NAME;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(targetSheet);
  
  if (!sheet) {
    sheet = ss.insertSheet(targetSheet);
  }
  
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(DAPODIK_HEADERS);
    if (typeof formatHeaderRow === 'function') formatHeaderRow(sheet);
  } else {
    const firstRow = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getDisplayValues()[0];
    const hasHeader = firstRow.some(cell => {
      const c = cell.toString().toUpperCase().trim();
      return c.includes("NAMA") || c.includes("NISN") || c.includes("ID") || c.includes("ROMBEL") || c.includes("NIPD");
    });

    if (!hasHeader) {
      sheet.insertRowBefore(1);
      sheet.getRange(1, 1, 1, DAPODIK_HEADERS.length).setValues([DAPODIK_HEADERS]);
      if (typeof formatHeaderRow === 'function') formatHeaderRow(sheet);
    }
  }
  
  return sheet;
}

function getSpreadsheetUrl() {
  return SpreadsheetApp.getActiveSpreadsheet().getUrl();
}

function getDatabaseSchema(sheetName) {
  const sheet = ensureSheetWithHeaders(sheetName);
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return DAPODIK_HEADERS;
  
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  return headers.map(h => h.trim()).filter(h => h !== "");
}

function isJobValue(val) {
  if (!val) return false;
  const v = String(val).toUpperCase().trim();
  const jobKeywords = [
    "PETANI", "WIRASWASTA", "KARYAWAN", "SWASTA", "PNS", "TNI", "POLRI",
    "BURUH", "PEDAGANG", "PETERNAK", "PENSIUNAN", "TIDAK BEKERJA",
    "SUDAH MENINGGAL", "IBU RUMAH TANGGA", "NELAYAN", "WIRAUSAHA",
    "GURU", "DOKTER", "SOPIR", "LAINNYA", "SERABUTAN"
  ];
  return jobKeywords.some(job => v.includes(job));
}

function findRombelColumnIndex(headers, data) {
  if (!headers || headers.length === 0) return -1;
  const targetKeywords = ["ROMBEL", "ROMBONGAN_BELAJAR", "ROMBEL_SAAT_INI", "KELAS", "KLS", "NAMA_ROMBEL", "CLASS", "ROMBONGAN"];
  const forbiddenKeywords = ["PEKERJAAN", "PENDIDIKAN", "PENGHASILAN", "BANK", "NIK", "KK", "NO", "NOMOR", "REKENING"];
  const cleanHeaders = headers.map(h => h.toString().toUpperCase().replace(/[^A-Z0-9]/g, ""));
  
  for (let kw of targetKeywords) {
    const cleanKw = kw.replace(/[^A-Z0-9]/g, "");
    for (let i = 0; i < cleanHeaders.length; i++) {
      if (cleanHeaders[i] === cleanKw) return i;
    }
  }
  
  for (let kw of targetKeywords) {
    const cleanKw = kw.replace(/[^A-Z0-9]/g, "");
    for (let i = 0; i < cleanHeaders.length; i++) {
      const h = cleanHeaders[i];
      if (h.includes(cleanKw)) {
        let isForbidden = forbiddenKeywords.some(fkw => h.includes(fkw.replace(/[^A-Z0-9]/g, "")));
        if (!isForbidden) return i;
      }
    }
  }
  
  if (data && data.length > 0) {
    const classRegex = /^(X|XI|XII|VII|VIII|IX|[789]|1[012])[\s\.\-_]/i;
    const colScores = new Array(headers.length).fill(0);
    const sampleSize = Math.min(data.length, 50);
    for (let r = 0; r < sampleSize; r++) {
      for (let c = 0; c < headers.length; c++) {
        const val = data[r][c] ? String(data[r][c]).trim() : "";
        if (classRegex.test(val) && !isJobValue(val)) colScores[c]++;
      }
    }
    let maxScore = 0, bestCol = -1;
    for (let c = 0; c < colScores.length; c++) {
      if (colScores[c] > maxScore) { maxScore = colScores[c]; bestCol = c; }
    }
    if (bestCol !== -1 && maxScore > 0) return bestCol;
  }
  return -1;
}

function findStrictColumnIndex(headers, targetKeywords, forbiddenKeywords) {
  const cleanHeaders = headers.map(h => h.toString().toUpperCase().replace(/[^A-Z0-9]/g, ""));
  for (let kw of targetKeywords) {
    const cleanKw = kw.toUpperCase().replace(/[^A-Z0-9]/g, "");
    for (let i = 0; i < cleanHeaders.length; i++) { if (cleanHeaders[i] === cleanKw) return i; }
  }
  for (let kw of targetKeywords) {
    const cleanKw = kw.toUpperCase().replace(/[^A-Z0-9]/g, "");
    for (let i = 0; i < cleanHeaders.length; i++) {
      const h = cleanHeaders[i];
      if (h.includes(cleanKw)) {
        let isForbidden = forbiddenKeywords && forbiddenKeywords.some(fkw => h.includes(fkw.toUpperCase().replace(/[^A-Z0-9]/g, "")));
        if (!isForbidden) return i;
      }
    }
  }
  return -1;
}

function getKartuPelajarData(sheetName, filterRombel) {
  try {
    const sheet = ensureSheetWithHeaders(sheetName);
    const headers = getDatabaseSchema(sheetName);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, data: [] };

    const allData = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
    const idxRombel = findRombelColumnIndex(headers, allData);
    const idxNama = findStrictColumnIndex(headers, ["NAMA_LENGKAP", "NAMA_SISWA", "NAMA"], ["AYAH", "IBU", "WALI"]);
    const idxNisn = findStrictColumnIndex(headers, ["NISN"], []);
    const idxNipd = findStrictColumnIndex(headers, ["NIPD", "NIS", "NO_INDUK"], []);
    const idxId = findStrictColumnIndex(headers, ["ID_SISWA", "ID"], []);
    const targetClean = filterRombel && filterRombel !== "ALL"
      ? String(filterRombel).toUpperCase().replace(/[^A-Z0-9]/g, "") : "";
    const cell = (row, i) => i !== -1 ? String(row[i] || "").trim() : "";
    const tok = v => v ? qrToken_(v) : "";

    const formattedData = [];
    for (let i = 0; i < allData.length; i++) {
      const row = allData[i];
      const rombel = cell(row, idxRombel);
      if (targetClean && idxRombel !== -1 && rombel.toUpperCase().replace(/[^A-Z0-9]/g, "") !== targetClean) continue;
      const nisn = cell(row, idxNisn), nipd = cell(row, idxNipd), idSiswa = cell(row, idxId);
      formattedData.push({
        NAMA_LENGKAP: cell(row, idxNama),
        NISN: nisn,
        NIPD: nipd,
        ROMBEL: rombel,
        ID_SISWA: idSiswa,
        QRTA: tok(nipd),
        QRTB: tok(nisn),
        QRTC: tok(idSiswa)
      });
    }
    return { success: true, data: formattedData };
  } catch (err) {
    Logger.log("Error getKartuPelajarData: " + err.toString());
    throw new Error("Gagal memuat data kartu pelajar: " + err.message);
  }
}

function getDashboardStats(sheetName) {
  try {
    const sheet = ensureSheetWithHeaders(sheetName);
    if (sheet.getLastRow() <= 1) {
      return { totalSiswa: 0, totalLaki: 0, totalPerempuan: 0, totalRombel: 0, totalBantuan: 0, genderPerRombel: {}, bantuanStats: { KIP: 0, PIP: 0, TidakAda: 0 }, sekolahAsal: {} };
    }
    
    const headers = getDatabaseSchema(sheetName);
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getDisplayValues();
    
    const idxJk = findStrictColumnIndex(headers, ["JK", "JENIS_KELAMIN"], []);
    const idxRombel = findRombelColumnIndex(headers, data);
    const idxKip = findStrictColumnIndex(headers, ["PENERIMA_KIP", "KIP"], ["NOMOR"]);
    const idxPip = findStrictColumnIndex(headers, ["LAYAK_PIP", "PIP"], []);
    const idxSekolah = findStrictColumnIndex(headers, ["SEKOLAH_ASAL", "SMP_ASAL", "ASAL_SEKOLAH"], ["NIK", "KK", "NO", "NOMOR", "REKENING", "BANK", "AKTA", "REGISTRASI", "PENDIDIKAN", "PEKERJAAN", "PENGHASILAN", "TANGGAL", "LAHIR", "IJAZAH", "SKHUN", "HP", "TELEPON"]);
    
    let totalLaki = 0, totalPerempuan = 0, totalBantuan = 0;
    const rombelSet = new Set();
    const genderPerRombel = {}, bantuanStats = { KIP: 0, PIP: 0, kedua: 0, TidakAda: 0 }, sekolahAsalMap = {};
    
    data.forEach(row => {
      const jk = idxJk !== -1 ? row[idxJk].toUpperCase().trim() : "";
      let rombel = idxRombel !== -1 ? row[idxRombel].trim() : "";
      const isKip = idxKip !== -1 && row[idxKip].toLowerCase().includes("ya");
      const isPip = idxPip !== -1 && row[idxPip].toLowerCase().includes("ya");
      let sekolah = idxSekolah !== -1 && row[idxSekolah] ? row[idxSekolah].trim() : "";
      
      if (!rombel || isJobValue(rombel)) rombel = "(Tanpa Rombel)";
      if (!sekolah || /^\d{10,}$/.test(sekolah) || sekolah.toUpperCase().includes("BANK") || sekolah.toUpperCase().includes("TIDAK SEKOLAH") || sekolah.toUpperCase().includes("SEDERAJAT")) sekolah = "(Tidak diisi)";
      
      if (jk === "L" || jk.includes("LAKI")) totalLaki++;
      if (jk === "P" || jk.includes("PEREMPUAN")) totalPerempuan++;
      
      if (rombel) {
        rombelSet.add(rombel);
        if (!genderPerRombel[rombel]) genderPerRombel[rombel] = { L: 0, P: 0 };
        if (jk === "L" || jk.includes("LAKI")) genderPerRombel[rombel].L++;
        if (jk === "P" || jk.includes("PEREMPUAN")) genderPerRombel[rombel].P++;
      }
      
      if (isKip || isPip) totalBantuan++;
      if (isKip && isPip) bantuanStats.kedua++;
      else if (isKip) bantuanStats.KIP++;
      else if (isPip) bantuanStats.PIP++;
      else bantuanStats.TidakAda++;
      
      sekolahAsalMap[sekolah] = (sekolahAsalMap[sekolah] || 0) + 1;
    });
    
    return { totalSiswa: data.length, totalLaki: totalLaki, totalPerempuan: totalPerempuan, totalRombel: rombelSet.size, totalBantuan: totalBantuan, genderPerRombel: genderPerRombel, bantuanStats: bantuanStats, sekolahAsal: sekolahAsalMap };
  } catch (err) {
    throw new Error(err.message);
  }
}

function importBatchData(sheetName, rowsData) {
  const lock = LockService.getScriptLock();
  try {
    if (!rowsData || !Array.isArray(rowsData) || rowsData.length === 0) return { success: false, message: "Data import kosong." };
    if (rowsData.length > 5000) return { success: false, message: "Maksimal 5.000 baris per proses import. Pecah file menjadi beberapa batch." };
    lock.waitLock(20000);

    const sheet = ensureSheetWithHeaders(sheetName);
    const headers = getDatabaseSchema(sheetName);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH:mm:ss');
    const rowsToAppend = [];
    const idCol = headers.indexOf("ID_SISWA");
    const prefix = "SIS-" + Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyyMMdd') + "-";
    let maxSeq = 0;
    if (idCol >= 0 && sheet.getLastRow() > 1) {
      sheet.getRange(2, idCol + 1, sheet.getLastRow() - 1, 1).getDisplayValues().forEach(r => {
        const id = String(r[0] || "");
        if (id.indexOf(prefix) === 0) {
          const seq = parseInt(id.substring(prefix.length), 10);
          if (Number.isFinite(seq) && seq > maxSeq) maxSeq = seq;
        }
      });
    }

    rowsData.forEach(rowObj => {
      if (!rowObj || typeof rowObj !== "object" || Array.isArray(rowObj)) return;
      let currentId = rowObj["ID_SISWA"];
      if (!currentId) {
        currentId = prefix + String(++maxSeq).padStart(4, '0');
        rowObj["ID_SISWA"] = currentId;
      }
      rowObj["CREATED_AT"] = rowObj["CREATED_AT"] || nowStr;
      rowObj["UPDATED_AT"] = nowStr;
      rowsToAppend.push(headers.map(h => rowObj[h] !== undefined ? String(rowObj[h]) : ""));
    });

    if (rowsToAppend.length) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, headers.length).setNumberFormat("@").setValues(rowsToAppend);
    }
    return { success: true, count: rowsToAppend.length, message: "Berhasil mengimpor " + rowsToAppend.length + " data siswa!" };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    try { if (lock.hasLock()) lock.releaseLock(); } catch (e) {}
  }
}

function getAllDataForExport(sheetName, searchQuery, filterRombel, filterBantuan) {
  try {
    const res = getDataSiswa(sheetName, 1, 100000, searchQuery, filterRombel, filterBantuan);
    return { success: true, headers: res.headers, data: res.data };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/* ============================================================================
 * KONFIGURASI & INISIALISASI
 * ========================================================================== */
const DEFAULT_SHEET_NAME = "DATABASE_SISWA_2026_2027";
const SHEET_ALUMNI_HAPUS = "DATABASE_SISWA_2025_2026";
const SHEET_ABSENSI = "Absensi";
const DAPODIK_HEADERS = ["NO","ID_SISWA","NAMA_LENGKAP","NISN","ROMBEL","KELURAHAN","TEMPAT_LAHIR","TANGGAL_LAHIR","NIK","AGAMA","ALAMAT","RT_RW","DUSUN","KECAMATAN","KODE_POS","NIPD","ALAT_TRANSPORTASI","JK","Jenis_Tinggal","NAMA_AYAH","PEKERJAAN_AYAH","PENGHASILAN_AYAH","NAMA_IBU","PEKERJAAN_IBU","PENGHASILAN_IBU","NAMA_WALI","PENERIMA_KIP","NOMOR_KIP","REKENING_BANK","LAYAK_PIP","SEKOLAH_ASAL","NO_KK"];
const ABS_HEADERS = ["ID_Transaksi","Tanggal","Masuk","Keluar","ID_Siswa","Nama_Siswa","Kelas","Status","Keterangan"];

function initDatabase() {
  ensureSheetWithHeaders(DEFAULT_SHEET_NAME);
  ensureAbsensi_();
  const hapus = hapusSheetAlumni();
  SpreadsheetApp.flush();
  return { success: true, message: "Database siap. " + hapus.message };
}

function hapusSheetAlumni() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_ALUMNI_HAPUS);
  if (!sh) return { success: true, message: "Sheet alumni 2025/2026 sudah tidak ada." };
  if (ss.getSheets().length <= 1) return { success: false, message: "Tidak bisa hapus: itu satu-satunya sheet." };
  ss.deleteSheet(sh);
  return { success: true, message: "Sheet alumni 2025/2026 dihapus." };
}

function ensureAbsensi_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_ABSENSI);
  if (!sh) sh = ss.insertSheet(SHEET_ABSENSI);
  if (sh.getLastRow() === 0) {
    sh.appendRow(ABS_HEADERS);
    sh.getRange(1, 1, 1, ABS_HEADERS.length).setFontWeight("bold").setBackground("#4338ca").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.getRange(2, 2, sh.getMaxRows() - 1, 3).setNumberFormat("@");
  }
  return sh;
}

function getAvailableSheets() {
  const list = SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => s.getName()).filter(n => n.startsWith("DATABASE_SISWA") && n !== SHEET_ALUMNI_HAPUS);
  if (list.length === 0) { initDatabase(); return [DEFAULT_SHEET_NAME]; }
  return list;
}

/* ============================================================================
 * CRUD & SINKRONISASI DATA SISWA
 * ========================================================================== */
function generateNextId(sheet, extra) {
  const prefix = "SIS-" + Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyyMMdd') + "-";
  let col = getDatabaseSchema(sheet.getName()).indexOf("ID_SISWA");
  if (col < 0) col = 0;
  const lastRow = sheet.getLastRow();
  let maxSeq = 0;
  if (lastRow > 1) {
    sheet.getRange(2, col + 1, lastRow - 1, 1).getDisplayValues().forEach(r => {
      const id = r[0];
      if (id && id.startsWith(prefix)) {
        const seq = parseInt(id.split("-")[2], 10);
        if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
      }
    });
  }
  return prefix + String(maxSeq + 1 + (extra || 0)).padStart(4, '0');
}

function findRowById_(sheet, headers, idSiswa) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1 || !idSiswa) return -1;
  let col = headers.indexOf("ID_SISWA");
  if (col < 0) col = 0;
  const ids = sheet.getRange(2, col + 1, lastRow - 1, 1).getDisplayValues();
  for (let r = 0; r < ids.length; r++) if (String(ids[r][0]).trim() === String(idSiswa).trim()) return r + 2;
  return -1;
}

function saveSiswa(sheetName, recordData) {
  try {
    const sheet = ensureSheetWithHeaders(sheetName);
    const headers = getDatabaseSchema(sheetName);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH:mm:ss');
    let target = findRowById_(sheet, headers, recordData["ID_SISWA"]);
    const isEdit = target !== -1;
    if (!isEdit) {
      recordData["ID_SISWA"] = generateNextId(sheet);
      recordData["CREATED_AT"] = nowStr;
      recordData["NO"] = sheet.getLastRow();
    }
    recordData["UPDATED_AT"] = nowStr;
    const rowValues = headers.map(h => recordData[h] !== undefined ? recordData[h] : "");
    if (isEdit) sheet.getRange(target, 1, 1, headers.length).setValues([rowValues]);
    else sheet.appendRow(rowValues);

    if (isEdit && recordData["ID_SISWA"]) syncUpdatedStudentToAbsensi_(recordData["ID_SISWA"], recordData);
    SpreadsheetApp.flush();
    return { success: true, message: isEdit ? "Data siswa berhasil diperbarui!" : "Data siswa baru berhasil ditambahkan!", idSiswa: recordData["ID_SISWA"] };
  } catch (err) {
    return { success: false, message: "Gagal menyimpan: " + err.message };
  }
}

function syncUpdatedStudentToAbsensi_(idSiswa, recordData) {
  try {
    const sh = ensureAbsensi_();
    const last = sh.getLastRow();
    if (last <= 1) return;
    const rows = sh.getRange(2, 1, last - 1, 9).getDisplayValues();
    const newNama = recordData["NAMA_LENGKAP"] || recordData["NAMA"] || "";
    const newKelas = recordData["ROMBEL"] || recordData["ROMBONGAN_BELAJAR"] || recordData["KELAS"] || "";
    let changed = false;
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][4]).trim() === String(idSiswa).trim()) {
        if (newNama && rows[i][5] !== newNama) { rows[i][5] = newNama; changed = true; }
        if (newKelas && rows[i][6] !== newKelas) { rows[i][6] = newKelas; changed = true; }
      }
    }
    if (changed) sh.getRange(2, 1, rows.length, 9).setValues(rows);
  } catch (e) {}
}

function deleteSiswa(sheetName, idSiswa) {
  try {
    const sheet = ensureSheetWithHeaders(sheetName);
    const target = findRowById_(sheet, getDatabaseSchema(sheetName), idSiswa);
    if (target === -1) return { success: false, message: "ID Siswa tidak ditemukan." };
    sheet.deleteRow(target);
    SpreadsheetApp.flush();
    return { success: true, message: "Siswa dengan ID " + idSiswa + " berhasil dihapus." };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function norm_(s) {
  return String(s == null ? "" : s).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, " ").trim();
}

function editDist1_(a, b) {
  if (Math.abs(a.length - b.length) > 1) return false;
  let i = 0, j = 0, diff = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) { i++; j++; continue; }
    if (++diff > 1) return false;
    if (a.length > b.length) i++; else if (a.length < b.length) j++; else { i++; j++; }
  }
  return diff + (a.length - i) + (b.length - j) <= 1;
}

function scoreMatch_(q, tokens, nameN, idsN) {
  const words = nameN.split(" ");
  let score = 0;
  for (const t of tokens) {
    let best = -1;
    for (const id of idsN) {
      if (!id) continue;
      if (id === t) best = Math.max(best, 30);
      else if (id.startsWith(t)) best = Math.max(best, 20);
      else if (t.length >= 3 && id.includes(t)) best = Math.max(best, 8);
    }
    for (const w of words) {
      if (w === t) best = Math.max(best, 12);
      else if (w.startsWith(t)) best = Math.max(best, 9);
      else if (t.length >= 4 && w.length >= 4 && editDist1_(w, t)) best = Math.max(best, 4);
    }
    if (t.length >= 4 && nameN.includes(t)) best = Math.max(best, 5);
    if (best < 0) return -1;
    score += best;
  }
  if (nameN === q) score += 100;
  else if (nameN.startsWith(q)) score += 50;
  else if (nameN.includes(q)) score += 25;
  return score;
}

function getDataSiswa(sheetName, page, limit, searchQuery, filterRombel, filterBantuan) {
  try {
    const sheet = ensureSheetWithHeaders(sheetName);
    const headers = getDatabaseSchema(sheetName);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { data: [], totalRecords: 0, totalPages: 0, currentPage: 1, headers: headers, rombelList: [] };

    const allData = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
    const idxRombel = findRombelColumnIndex(headers, allData);
    const idxKip = findStrictColumnIndex(headers, ["PENERIMA_KIP", "KIP"], ["NOMOR"]);
    const idxPip = findStrictColumnIndex(headers, ["LAYAK_PIP", "PIP"], []);
    const idxNama = findStrictColumnIndex(headers, ["NAMA_LENGKAP", "NAMA_SISWA", "NAMA"], ["AYAH", "IBU", "WALI", "SEKOLAH", "BANK", "REKENING"]);
    const idIdx = ["NISN", "NIPD", "ID_SISWA", "NIK"].map(k => findStrictColumnIndex(headers, [k], [])).filter(i => i !== -1);

    const rombelSet = new Set();
    allData.forEach(row => {
      if (idxRombel !== -1 && row[idxRombel]) {
        const v = row[idxRombel].trim();
        if (v && !isJobValue(v)) rombelSet.add(v);
      }
    });
    const rombelList = Array.from(rombelSet).sort((a, b) => a.localeCompare(b, 'id', { numeric: true }));

    const q = norm_(searchQuery);
    const tokens = q ? q.split(" ") : [];
    const fRombel = filterRombel && filterRombel !== "ALL" ? String(filterRombel).toUpperCase().replace(/[^A-Z0-9]/g, "") : "";
    let scored = [];

    allData.forEach(row => {
      if (fRombel && idxRombel !== -1 && String(row[idxRombel]).toUpperCase().replace(/[^A-Z0-9]/g, "") !== fRombel) return;
      if (filterBantuan && filterBantuan !== "ALL") {
        const isKip = idxKip !== -1 && row[idxKip].toLowerCase().includes("ya");
        const isPip = idxPip !== -1 && row[idxPip].toLowerCase().includes("ya");
        if (filterBantuan === "KIP" && !isKip) return;
        if (filterBantuan === "PIP" && !isPip) return;
        if (filterBantuan === "ANY" && !isKip && !isPip) return;
        if (filterBantuan === "NONE" && (isKip || isPip)) return;
      }
      let score = 0;
      if (tokens.length) {
        const nameN = idxNama !== -1 ? norm_(row[idxNama]) : "";
        const ids = idIdx.map(i => norm_(row[i]));
        if (idxRombel !== -1) ids.push(norm_(row[idxRombel]));
        score = scoreMatch_(q, tokens, nameN, ids);
        if (score < 0) return;
      }
      scored.push({ row: row, score: score });
    });

    if (tokens.length) scored.sort((a, b) => b.score - a.score);
    const total = scored.length;
    const limitNum = parseInt(limit, 10) || 10;
    const pageNum = parseInt(page, 10) || 1;
    const slice = scored.slice((pageNum - 1) * limitNum, pageNum * limitNum).map(s => {
      const item = {};
      headers.forEach((h, i) => { item[h] = s.row[i] || ""; });
      return item;
    });
    return { data: slice, totalRecords: total, totalPages: Math.ceil(total / limitNum) || 1, currentPage: pageNum, headers: headers, rombelList: rombelList };
  } catch (err) {
    throw new Error("Gagal mengambil data: " + err.message);
  }
}

/* ============================================================================
 * PRESENSI BARCODE & SINKRONISASI MULTI-DEVICE (4 HP + LAPTOP)
 * ========================================================================== */
function getPengaturan() {
  const p = PropertiesService.getScriptProperties();
  return {
    jamBuka: p.getProperty('JAM_BUKA') || '06:30',
    modeDini: p.getProperty('MODE_DINI') || 'TANDAI',
    modeToken: p.getProperty('MODE_TOKEN') || 'LONGGAR',   // LONGGAR | TANDAI | KETAT
    jamMasuk: p.getProperty('JAM_MASUK') || '07:30',
    jamPulang: p.getProperty('JAM_PULANG') || '15:00',
    jedaMenit: parseInt(p.getProperty('JEDA_MENIT') || '10', 10)
  };
}

function simpanPengaturan(o) {
  const p = PropertiesService.getScriptProperties();
  const re = /^\d{2}:\d{2}$/;
  if (!re.test(o.jamMasuk) || !re.test(o.jamPulang)) return { success: false, message: "Format jam harus HH:mm" };
  const jamBuka = o.jamBuka || "00:00";
  if (!re.test(jamBuka)) return { success: false, message: "Format jam buka harus HH:mm" };
  if (jamBuka !== "00:00" && toMin_(jamBuka) >= toMin_(o.jamMasuk)) {
    return { success: false, message: "Jam buka presensi harus lebih awal dari batas jam masuk." };
  }
  const modeToken = ["LONGGAR", "TANDAI", "KETAT"].indexOf(o.modeToken) > -1 ? o.modeToken : "LONGGAR";
  p.setProperties({
    JAM_BUKA: jamBuka,
    MODE_DINI: o.modeDini === "TOLAK" ? "TOLAK" : "TANDAI",
    MODE_TOKEN: modeToken,
    JAM_MASUK: o.jamMasuk,
    JAM_PULANG: o.jamPulang,
    JEDA_MENIT: String(parseInt(o.jedaMenit, 10) || 10)
  });
  return { success: true, message: "Pengaturan presensi tersimpan." };
}

/* ============================================================================
 * PENCEGAHAN & DETEKSI SCAN DINI + QR BERTANDA TANGAN (HMAC)
 * ========================================================================== */
const SHEET_LOG_DITOLAK = "Log_Scan_Ditolak";

function isTerlaluDini_(jam, cfg) {
  if (!cfg || !cfg.jamBuka || cfg.jamBuka === "00:00") return false; // 00:00 = fitur dimatikan
  const m = toMin_(jam);
  return !isNaN(m) && m < toMin_(cfg.jamBuka);
}

function isDiniRow_(masuk, ket, cfg) {
  const m = String(masuk || "").trim();
  if (!m || m === "-") return false;
  if (String(ket || "").toLowerCase().indexOf("terlalu dini") > -1) return true;
  return isTerlaluDini_(m, cfg);
}

function catatLogDitolak_(s, tgl, jam, alasan) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_LOG_DITOLAK);
  if (!sh) {
    sh = ss.insertSheet(SHEET_LOG_DITOLAK);
    const hdr = ["Tanggal", "Jam", "ID_Siswa", "Nama_Siswa", "Kelas", "Alasan"];
    sh.appendRow(hdr);
    sh.getRange(1, 1, 1, hdr.length).setFontWeight("bold").setBackground("#b45309").setFontColor("#ffffff");
    sh.setFrozenRows(1);
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setNumberFormat("@")
    .setValues([[tgl, jam, s.id, s.nama, s.kelas, alasan]]);
}

function getQrSecret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('QR_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    p.setProperty('QR_SECRET', s);
    s = p.getProperty('QR_SECRET'); // baca ulang agar pasti memakai nilai yang tersimpan
  }
  return s;
}

function qrToken_(code) {
  const sig = Utilities.computeHmacSha256Signature(String(code), getQrSecret_());
  return sig.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('').substring(0, 10);
}

function parseScanCode_(raw) {
  const s = String(raw || '').trim();
  const i = s.lastIndexOf('.');
  if (i > 0) {
    const t = s.substring(i + 1).toLowerCase();
    if (/^[0-9a-f]{10}$/.test(t)) return { code: s.substring(0, i).trim(), token: t };
  }
  return { code: s, token: '' };
}

function tambahKet_(ket, tag) {
  return [ket, tag].filter(Boolean).join(' | ');
}

function toMin_(hhmm) { const p = String(hhmm).split(":"); return parseInt(p[0], 10) * 60 + parseInt(p[1], 10); }

function bacaSiswaAktif_() {
  const sheet = ensureSheetWithHeaders(DEFAULT_SHEET_NAME);
  const headers = getDatabaseSchema(DEFAULT_SHEET_NAME);
  if (sheet.getLastRow() <= 1) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getDisplayValues();
  const ix = k => findStrictColumnIndex(headers, k, []);
  const c = {
    id: ix(["ID_SISWA"]),
    nama: ix(["NAMA_LENGKAP", "NAMA_SISWA", "NAMA"]),
    nisn: ix(["NISN"]),
    nipd: ix(["NIPD", "NIS", "NO_INDUK"]),
    kelas: findRombelColumnIndex(headers, data)
  };
  return data.map((r, i) => {
    const rawId = c.id !== -1 ? String(r[c.id] || "").trim() : "";
    const nipd = c.nipd !== -1 ? String(r[c.nipd] || "").trim() : "";
    const nisn = c.nisn !== -1 ? String(r[c.nisn] || "").trim() : "";
    const nama = c.nama !== -1 ? String(r[c.nama] || "").trim() : "";
    const kelas = c.kelas !== -1 ? String(r[c.kelas] || "").trim() : "";
    // Fallback ID unik jika kolom ID_SISWA di Spreadsheet belum terisi
    const uniqueId = rawId || nipd || nisn || ("ROW-" + (i + 2));
    return { id: uniqueId, rawId: rawId, nama: nama, nisn: nisn, nipd: nipd, kelas: kelas };
  }).filter(s => s.nama);
}

function isSameStudentRecord_(absRow, s) {
  const rId = norm_(absRow[4]);
  const rNama = norm_(absRow[5]);
  if (rId && (rId === norm_(s.id) || (s.rawId && rId === norm_(s.rawId)) || (s.nipd && rId === norm_(s.nipd)) || (s.nisn && rId === norm_(s.nisn)))) {
    return true;
  }
  if (!rId && rNama && rNama === norm_(s.nama)) {
    return true;
  }
  return false;
}

/**
 * Klasifikasi presensi harian yang dipakai bersama oleh rekap kelas dan individu.
 * Scan pulang tanpa scan masuk = terlambat; scan masuk tanpa scan pulang
 * tetap hadir (atau terlambat jika keterangan masuk menyatakan terlambat).
 * Tanda * adalah penanda scan tidak lengkap dan tidak mengurangi persentase hadir.
 */
function classifyAttendanceCode_(r) {
  const status = String(r[7] || "").trim();
  const ket = String(r[8] || "").trim();
  const ketL = ket.toLowerCase();
  const noMasuk = !String(r[2] || "").trim() || String(r[2]).trim() === "-";
  const noPulang = !String(r[3] || "").trim() || String(r[3]).trim() === "-";
  const perluVerifikasi = ketL.indexOf("terlalu dini") > -1 || ketL.indexOf("tanpa token") > -1;

  if (status === "Masuk" || status === "Pulang" || status === "Hadir") {
    const terlambat = ketL.indexOf("terlambat") > -1 || noMasuk;
    let code = terlambat ? "T" : "H";
    if (noMasuk || noPulang || perluVerifikasi) code += "*";
    return code;
  }
  if (status === "Sakit") return "S";
  if (status === "Izin") return "I";
  if (status === "Alpa") return "A";
  return "";
}

function catatPresensi(code) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    code = String(code || "").trim();
    if (!code) return { success: false, type: "error", message: "Kode kosong." };
    const cleanedCode = code.replace(/^(NISN|NIPD|NIS)\s*[:\-]?\s*/i, "").trim();
    const parsed = parseScanCode_(cleanedCode);
    const key = norm_(parsed.code);
    const listSiswa = bacaSiswaAktif_();

    const s = listSiswa.find(x => norm_(x.nipd) === key) ||
              listSiswa.find(x => norm_(x.nisn) === key) ||
              listSiswa.find(x => norm_(x.id) === key);
    if (!s) return { success: false, type: "notfound", message: 'Kode NIS/NISN "' + parsed.code + '" tidak terdaftar.' };

    const cfg = getPengaturan(), tz = 'Asia/Makassar', now = new Date();
    const tgl = Utilities.formatDate(now, tz, 'dd/MM/yyyy'), jam = Utilities.formatDate(now, tz, 'HH:mm:ss');
    const info = { nama: s.nama, kelas: s.kelas, nisn: s.nisn, nipd: s.nipd, jam: jam };

    // === TAHAP 2: verifikasi tanda tangan QR ===
    let tanpaToken = false;
    if (parsed.token) {
      if (parsed.token !== qrToken_(parsed.code)) {
        catatLogDitolak_(s, tgl, jam, "Token QR TIDAK VALID (kemungkinan QR palsu / salah cetak)");
        return Object.assign({ success: false, type: "token",
          message: "QR TIDAK VALID — kemungkinan palsu / salah cetak. Periksa kartu siswa." }, info);
      }
    } else if (cfg.modeToken === "KETAT") {
      catatLogDitolak_(s, tgl, jam, "Kode tanpa token ditolak (mode KETAT)");
      return Object.assign({ success: false, type: "token",
        message: "DITOLAK — wajib scan QR kartu resmi (NIS ketikan manual tidak diterima)." }, info);
    } else if (cfg.modeToken === "TANDAI") {
      tanpaToken = true;
    }

    const sh = ensureAbsensi_();
    const last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];
    let idx = -1;
    rows.forEach((r, i) => { if (r[1] === tgl && isSameStudentRecord_(r, s)) idx = i; });
    const tagToken = ket => tanpaToken ? tambahKet_(ket, "Tanpa Token") : ket;

    if (idx === -1) {
      const isAfternoon = toMin_(jam) >= toMin_("12:00");
      const pref = "ABS-" + Utilities.formatDate(now, tz, 'yyyyMMdd') + "-";
      const seq = rows.filter(r => String(r[0]).startsWith(pref)).length + 1;

      let row;
      if (isAfternoon) {
        row = [pref + String(seq).padStart(4, '0'), tgl, "-", jam, s.id, s.nama, s.kelas, "Pulang", tagToken("Tidak Scan Masuk")];
        sh.getRange(last + 1, 1, 1, 9).setNumberFormat("@").setValues([row]);
        SpreadsheetApp.flush();
        return Object.assign({ success: true, type: "terlambat", message: "Pulang — LUPA SCAN MASUK" }, info);
      } else {
        const dini = isTerlaluDini_(jam, cfg);
        if (dini && cfg.modeDini === "TOLAK") {
          catatLogDitolak_(s, tgl, jam, "Scan sebelum jam buka presensi (" + cfg.jamBuka + ")");
          return Object.assign({ success: false, type: "dini",
            message: "DITOLAK — presensi baru dibuka pukul " + cfg.jamBuka + ". Scan ulang nanti." }, info);
        }
        const telat = toMin_(jam) > toMin_(cfg.jamMasuk);
        const ketMasuk = tagToken(dini ? "Scan Terlalu Dini" : (telat ? "Terlambat" : "Tepat Waktu"));
        row = [pref + String(seq).padStart(4, '0'), tgl, jam, "", s.id, s.nama, s.kelas, "Masuk", ketMasuk];
        sh.getRange(last + 1, 1, 1, 9).setNumberFormat("@").setValues([row]);
        SpreadsheetApp.flush();
        const msg = dini ? "Masuk — DITANDAI: scan terlalu dini (sebelum " + cfg.jamBuka + ")"
                         : (telat ? "Masuk — TERLAMBAT" : "Masuk — Tepat Waktu");
        return Object.assign({ success: true, type: dini ? "dini" : (telat ? "terlambat" : "masuk"), message: msg }, info);
      }
    }

    const r = rows[idx], rowNo = idx + 2;
    if (r[7] === "Sakit" || r[7] === "Izin") return Object.assign({ success: true, type: "duplikat", message: "Sudah dicatat " + r[7] + " hari ini" }, info);
    if (r[7] === "Alpa") {
      const tl = toMin_(jam) > toMin_(cfg.jamMasuk);
      sh.getRange(rowNo, 3).setNumberFormat("@").setValue(jam);
      sh.getRange(rowNo, 8, 1, 2).setValues([["Masuk", tagToken(tl ? "Terlambat" : "Tepat Waktu")]]);
      SpreadsheetApp.flush();
      return Object.assign({ success: true, type: tl ? "terlambat" : "masuk", message: tl ? "Masuk — TERLAMBAT (koreksi dari Alpa)" : "Masuk — Tepat Waktu (koreksi dari Alpa)" }, info);
    }
    if (r[3]) return Object.assign({ success: true, type: "selesai", message: "Sudah presensi masuk & pulang hari ini (pulang " + r[3] + ")" }, info);
    const selisih = toMin_(jam) - toMin_(r[2]);
    if (selisih < cfg.jedaMenit) return Object.assign({ success: true, type: "duplikat", message: "Sudah scan masuk " + selisih + " menit lalu (jeda min. " + cfg.jedaMenit + " menit)" }, info);
    const cepat = toMin_(jam) < toMin_(cfg.jamPulang);
    let ket = [r[8] || "", cepat ? "Pulang Cepat" : ""].filter(Boolean).join(" | ");
    if (tanpaToken && String(ket).toLowerCase().indexOf("tanpa token") === -1) ket = tambahKet_(ket, "Tanpa Token");
    sh.getRange(rowNo, 4).setNumberFormat("@").setValue(jam);
    sh.getRange(rowNo, 8, 1, 2).setValues([["Pulang", ket]]);
    SpreadsheetApp.flush();
    return Object.assign({ success: true, type: "pulang", message: cepat ? "Pulang — PULANG CEPAT" : "Pulang — OK" }, info);
  } catch (err) {
    return { success: false, type: "error", message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getRekapPresensi(tanggalISO, kelas) {
  try {
    const p = (tanggalISO || Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd')).split("-");
    const tgl = p[2] + "/" + p[1] + "/" + p[0];
    const cl = s => String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
    const filterAll = !kelas || kelas === "ALL";
    const sh = ensureAbsensi_();
    const last = sh.getLastRow();

    const allSiswa = bacaSiswaAktif_();
    const findSiswaForAbsRow = r => {
      return allSiswa.find(s => isSameStudentRecord_(r, s)) || null;
    };

    const sudahIds = new Set();
    const rows = (last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [])
      .filter(r => r[1] === tgl)
      .map(r => {
        const matched = findSiswaForAbsRow(r);
        if (matched) sudahIds.add(matched.id);
        const latestId = matched ? matched.id : r[4];
        const latestNama = matched ? matched.nama : r[5];
        const latestKelas = matched ? matched.kelas : r[6];
        return { id: latestId, masuk: r[2], keluar: r[3], nama: latestNama, kelas: latestKelas, status: r[7], ket: r[8] };
      })
      .filter(r => filterAll || cl(r.kelas) === cl(kelas));

    const siswa = allSiswa.filter(s => filterAll || cl(s.kelas) === cl(kelas));
    const belum = siswa.filter(s => !sudahIds.has(s.id)).map(s => ({ id: s.id, nama: s.nama, kelas: s.kelas }));
    return { success: true, rows: rows.sort((a, b) => b.masuk.localeCompare(a.masuk)), belum: belum,
      ringkas: { total: siswa.length, hadir: rows.filter(r => r.status === "Masuk" || r.status === "Pulang").length, terlambat: rows.filter(r => r.ket.indexOf("Terlambat") > -1).length, pulang: rows.filter(r => r.keluar).length, izin: rows.filter(r => ["Sakit","Izin","Alpa"].indexOf(r.status) > -1).length, belum: belum.length } };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Monitoring presensi harian: mengelompokkan keterlambatan, scan tidak lengkap,
 * serta ketidakhadiran S/I/A dalam satu pemanggilan.
 */
function getMonitoringPresensi(tanggalISO, kelas) {
  try {
    const iso = tanggalISO || Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd');
    const p = iso.split('-');
    if (p.length !== 3) return { success: false, message: 'Format tanggal tidak valid.' };
    const tgl = p[2] + '/' + p[1] + '/' + p[0];
    const normKelas = s => String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    const semuaKelas = !kelas || kelas === 'ALL';
    const cfg = getPengaturan();
    const siswaAktif = bacaSiswaAktif_();
    const sh = ensureAbsensi_();
    const last = sh.getLastRow();
    const raw = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];
    const data = raw.filter(r => String(r[1] || '').trim() === tgl).map(r => {
      const s = siswaAktif.find(x => isSameStudentRecord_(r, x));
      return {
        id: s ? s.id : r[4], nama: s ? s.nama : r[5], kelas: s ? s.kelas : r[6],
        masuk: r[2] || '-', keluar: r[3] || '-', status: String(r[7] || '').trim(),
        ket: String(r[8] || '').trim()
      };
    }).filter(x => semuaKelas || normKelas(x.kelas) === normKelas(kelas));

    const groups = { terlambat: [], terlaluDini: [], tidakMasuk: [], tidakPulang: [], pulangCepat: [], sakit: [], izin: [], alpa: [] };
    data.forEach(x => {
      if (x.status === 'Sakit') groups.sakit.push(x);
      else if (x.status === 'Izin') groups.izin.push(x);
      else if (x.status === 'Alpa') groups.alpa.push(x);
      else {
        const noMasuk = !x.masuk || x.masuk === '-';
        const noPulang = !x.keluar || x.keluar === '-';
        if (noMasuk && !noPulang) groups.tidakMasuk.push(x);
        else if (!noMasuk && noPulang) groups.tidakPulang.push(x);
        if (!noMasuk && x.ket.toLowerCase().indexOf('terlambat') !== -1) groups.terlambat.push(x);
        if (!noMasuk && isDiniRow_(x.masuk, x.ket, cfg)) groups.terlaluDini.push(x);
        if (!noMasuk && !noPulang && x.ket.toLowerCase().indexOf('pulang cepat') !== -1) groups.pulangCepat.push(x);
      }
    });
    const sortNama = a => a.sort((x, y) => String(x.nama).localeCompare(String(y.nama), 'id'));
    Object.keys(groups).forEach(k => sortNama(groups[k]));
    const counts = {};
    Object.keys(groups).forEach(k => counts[k] = groups[k].length);

    // Hitung siswa unik yang masuk minimal satu kategori pantauan.
    const flagged = new Set();
    Object.keys(groups).forEach(k => groups[k].forEach(x => flagged.add(String(x.id || (x.nama + '|' + x.kelas)))));

    return { success: true, tanggal: tgl, kelas: kelas || 'ALL', groups: groups, counts: counts,
      jamBuka: cfg.jamBuka, totalPerluPantau: flagged.size };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Laporan pemantauan presensi dalam rentang tanggal, untuk dicetak sebagai
 * bahan pembinaan awal. Data dikelompokkan per siswa dan per kategori.
 */
function getLaporanMonitoringRentang(tanggalMulaiISO, tanggalSampaiISO, kelas, kategori) {
  try {
    const validIso = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) && !isNaN(new Date(v + 'T00:00:00+08:00').getTime());
    if (!validIso(tanggalMulaiISO) || !validIso(tanggalSampaiISO)) return { success: false, message: 'Rentang tanggal laporan tidak valid.' };
    if (tanggalMulaiISO > tanggalSampaiISO) return { success: false, message: 'Tanggal awal tidak boleh melewati tanggal akhir.' };
    const kategoriValid = ['semua', 'terlambat', 'terlaluDini', 'tidakMasuk', 'tidakPulang', 'pulangCepat', 'sakit', 'izin', 'alpa'];
    if (kategoriValid.indexOf(kategori) === -1) return { success: false, message: 'Kategori laporan tidak valid.' };
    const awal = new Date(tanggalMulaiISO + 'T00:00:00+08:00');
    const akhir = new Date(tanggalSampaiISO + 'T00:00:00+08:00');
    if ((akhir - awal) / 86400000 > 366) return { success: false, message: 'Rentang laporan maksimal 367 hari.' };
    const fmt = d => Utilities.formatDate(d, 'Asia/Makassar', 'dd/MM/yyyy');
    const normKelas = s => String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    const semuaKelas = !kelas || kelas === 'ALL';
    const cfg = getPengaturan();
    const siswaAktif = bacaSiswaAktif_();
    const sh = ensureAbsensi_();
    const last = sh.getLastRow();
    const raw = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];
    const map = {};
    let totalKejadian = 0;
    raw.forEach(r => {
      const dateText = String(r[1] || '').trim();
      const parts = dateText.indexOf('/') > -1 ? dateText.split('/') : dateText.split('-').reverse();
      if (parts.length !== 3) return;
      const iso = parts[2] + '-' + String(parts[1]).padStart(2, '0') + '-' + String(parts[0]).padStart(2, '0');
      if (iso < tanggalMulaiISO || iso > tanggalSampaiISO) return;
      const s = siswaAktif.find(x => isSameStudentRecord_(r, x));
      const nama = s ? s.nama : String(r[5] || '');
      const kelasSiswa = s ? s.kelas : String(r[6] || '');
      if (!semuaKelas && normKelas(kelasSiswa) !== normKelas(kelas)) return;
      const masuk = String(r[2] || '-').trim() || '-';
      const keluar = String(r[3] || '-').trim() || '-';
      const status = String(r[7] || '').trim();
      const ket = String(r[8] || '').trim();
      const noMasuk = masuk === '-';
      const noPulang = keluar === '-';
      const flags = {
        terlambat: !noMasuk && ket.toLowerCase().indexOf('terlambat') !== -1,
        terlaluDini: !['Sakit','Izin','Alpa'].includes(status) && isDiniRow_(masuk, ket, cfg),
        tidakMasuk: !['Sakit','Izin','Alpa'].includes(status) && noMasuk && !noPulang,
        tidakPulang: !['Sakit','Izin','Alpa'].includes(status) && !noMasuk && noPulang,
        pulangCepat: !['Sakit','Izin','Alpa'].includes(status) && !noMasuk && !noPulang && ket.toLowerCase().indexOf('pulang cepat') !== -1,
        sakit: status === 'Sakit', izin: status === 'Izin', alpa: status === 'Alpa'
      };
      const kategoriCocok = kategori === 'semua' ? Object.keys(flags).filter(k => flags[k]) : (flags[kategori] ? [kategori] : []);
      if (!kategoriCocok.length) return;
      const key = String(s ? s.id : (r[4] || norm_(nama + '|' + kelasSiswa)));
      if (!map[key]) map[key] = { id: key, nama: nama, kelas: kelasSiswa, kejadian: [] };
      const labelMap = { terlambat: 'Terlambat', terlaluDini: 'Scan Terlalu Dini', tidakMasuk: 'Tidak Scan Masuk', tidakPulang: 'Tidak Scan Pulang', pulangCepat: 'Pulang Cepat', sakit: 'Sakit (S)', izin: 'Izin (I)', alpa: 'Alpa (A)' };
      kategoriCocok.forEach(k => {
        map[key].kejadian.push({ tanggal: dateText, masuk: masuk, keluar: keluar, status: status, keterangan: ket, kategoriLabel: labelMap[k] });
        totalKejadian++;
      });
    });
    const rows = Object.keys(map).map(k => {
      const x = map[k];
      x.kejadian.sort((a,b) => {
        const pa=a.tanggal.split('/'), pb=b.tanggal.split('/');
        return new Date(pa[2],pa[1]-1,pa[0]) - new Date(pb[2],pb[1]-1,pb[0]);
      });
      x.jumlah = x.kejadian.length;
      return x;
    }).sort((a,b) => b.jumlah - a.jumlah || String(a.nama).localeCompare(String(b.nama), 'id'));
    return { success: true, tanggalMulai: fmt(awal), tanggalSampai: fmt(akhir), kelas: kelas || 'ALL', kategori: kategori,
      totalSiswa: rows.length, totalKejadian: totalKejadian, rows: rows };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function absRowManual_(rows, tglISO, s, status, ket) {
  const p = tglISO.split("-");
  const pref = "ABS-" + p[0] + p[1] + p[2] + "-";
  const seq = rows.filter(r => String(r[0]).startsWith(pref)).length + 1;
  return [pref + String(seq).padStart(4, '0'), p[2] + "/" + p[1] + "/" + p[0], "", "", s.id, s.nama, s.kelas, status, ket || status];
}

function catatKetidakhadiran(tanggalISO, idSiswa, status, ket) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (["Sakit", "Izin", "Alpa"].indexOf(status) === -1) return { success: false, message: "Status tidak valid." };
    const key = norm_(idSiswa);
    const s = bacaSiswaAktif_().find(x => x.id === idSiswa || norm_(x.id) === key || norm_(x.nipd) === key || norm_(x.nisn) === key);
    if (!s) return { success: false, message: "Siswa tidak ditemukan." };
    const sh = ensureAbsensi_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];
    const row = absRowManual_(rows, tanggalISO, s, status, ket ? status + ": " + ket : status);
    const idx = rows.findIndex(r => r[1] === row[1] && isSameStudentRecord_(r, s));
    if (idx > -1) {
      if (rows[idx][7] === "Masuk" || rows[idx][7] === "Pulang") return { success: false, message: s.nama + " sudah presensi lewat scan." };
      sh.getRange(idx + 2, 5, 1, 5).setValues([[s.id, s.nama, s.kelas, status, row[8]]]);
    } else {
      sh.getRange(last + 1, 1, 1, 9).setNumberFormat("@").setValues([row]);
    }
    SpreadsheetApp.flush();
    return { success: true, message: s.nama + " dicatat " + status + "." };
  } catch (err) {
    return { success: false, message: err.message };
  } finally { lock.releaseLock(); }
}

function alpaSemuaBelum(tanggalISO, kelas) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const rk = getRekapPresensi(tanggalISO, kelas);
    if (!rk.success) return rk;
    if (!rk.belum.length) return { success: true, message: "Tidak ada siswa yang belum tercatat." };
    const sh = ensureAbsensi_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];
    const out = [];
    rk.belum.forEach(s => out.push(absRowManual_(rows.concat(out), tanggalISO, s, "Alpa", "Alpa")));
    sh.getRange(last + 1, 1, out.length, 9).setNumberFormat("@").setValues(out);
    SpreadsheetApp.flush();
    return { success: true, message: out.length + " siswa dicatat Alpa." };
  } catch (err) {
    return { success: false, message: err.message };
  } finally { lock.releaseLock(); }
}

/* ============================================================================
 * LAPORAN REKAP ABSENSI (BULANAN MATRIKS 1-31 & PER INDIVIDU SISWA)
 * ========================================================================== */

function getLaporanBulanan(ym, kelas) {
  try {
    const now = new Date();
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) {
      ym = Utilities.formatDate(now, 'Asia/Makassar', 'yyyy-MM');
    }
    const parts = ym.split("-");
    const year = parseInt(parts[0], 10);
    const month = parseInt(parts[1], 10);
    const daysInMonth = new Date(year, month, 0).getDate();

    const NAMA_BULAN = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
    const NAMA_HARI_3 = ["Min", "Sen", "Sel", "Rab", "Kam", "Jum", "Sab"];
    const bulanLabel = (NAMA_BULAN[month] || String(month)) + " " + year;

    const cl = s => String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
    const filterAll = !kelas || kelas === "ALL";

    const allSiswa = bacaSiswaAktif_();
    const siswaList = allSiswa
      .filter(s => filterAll || cl(s.kelas) === cl(kelas))
      .sort((a, b) => {
        const kCmp = String(a.kelas || "").localeCompare(String(b.kelas || ""), 'id', { numeric: true });
        if (kCmp !== 0) return kCmp;
        return String(a.nama || "").localeCompare(String(b.nama || ""), 'id');
      });

    const sh = ensureAbsensi_();
    const last = sh.getLastRow();
    const rawAbs = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];

    const absMap = {};
    const activeDaysSet = new Set();
    // Index siswa sekali; menghindari pencarian linear berulang untuk setiap baris absensi.
    const studentByKey = new Map();
    allSiswa.forEach(s => {
      [s.id, s.rawId, s.nipd, s.nisn].forEach(v => {
        const k = norm_(v);
        if (k && !studentByKey.has(k)) studentByKey.set(k, s);
      });
    });
    const mmStr = String(month).padStart(2, '0');
    const yyyyStr = String(year);

    rawAbs.forEach(r => {
      const tglStr = String(r[1] || "").trim(); // dd/MM/yyyy
      const tParts = tglStr.split("/");
      if (tParts.length !== 3) return;
      if (tParts[1] !== mmStr || tParts[2] !== yyyyStr) return;

      const dayNum = parseInt(tParts[0], 10);
      if (isNaN(dayNum) || dayNum < 1 || dayNum > 31) return;

      const rowIdKey = norm_(r[4]);
      let matchedSiswa = rowIdKey ? studentByKey.get(rowIdKey) : null;
      if (!matchedSiswa && r[5]) {
        const nameKey = norm_(r[5]);
        matchedSiswa = allSiswa.find(s => !r[4] && norm_(s.nama) === nameKey) || null;
      }
      const idSiswa = matchedSiswa ? matchedSiswa.id : String(r[4] || "").trim();
      const status = String(r[7] || "").trim();
      const ket = String(r[8] || "").trim();
      const code = classifyAttendanceCode_(r);

      if (code) {
        activeDaysSet.add(dayNum);
        if (!absMap[idSiswa]) absMap[idSiswa] = {};
        absMap[idSiswa][dayNum] = {
          code: code,
          masuk: r[2] || "",
          keluar: r[3] || "",
          status: status,
          ket: ket
        };
      }
    });

    const daysMeta = [];
    for (let d = 1; d <= daysInMonth; d++) {
      const dt = new Date(year, month - 1, d);
      const dow = dt.getDay();
      daysMeta.push({
        day: d,
        dayName: NAMA_HARI_3[dow],
        isSunday: dow === 0
      });
    }

    let totalH = 0, totalS = 0, totalI = 0, totalA = 0, totalT = 0, totalTS = 0;

    const matrixRows = siswaList.map((s, idx) => {
      const sAbs = absMap[s.id] || {};
      const days = {};
      let h = 0, sk = 0, iz = 0, al = 0, tl = 0, ts = 0;

      for (let d = 1; d <= daysInMonth; d++) {
        const rec = sAbs[d];
        if (rec) {
          days[d] = rec.code;
          const baseCode = rec.code.replace('*', '');
          if (baseCode === "H") h++;
          else if (baseCode === "T") tl++;
          else if (baseCode === "S") sk++;
          else if (baseCode === "I") iz++;
          else if (baseCode === "A") al++;

          if (rec.code.includes('*')) ts++;
        } else {
          days[d] = "";
        }
      }

      totalH += h; totalS += sk; totalI += iz; totalA += al; totalT += tl; totalTS += ts;
      const totalRecorded = h + sk + iz + al + tl;
      const persen = totalRecorded > 0 ? Math.round(((h + tl) / totalRecorded) * 100) : 0;

      return {
        no: idx + 1,
        id: s.id,
        nama: s.nama,
        nisn: s.nisn || "-",
        nipd: s.nipd || "-",
        kelas: s.kelas || "-",
        days: days,
        H: h,
        T: tl,
        S: sk,
        I: iz,
        A: al,
        TS: ts,
        totalHari: totalRecorded,
        persen: persen
      };
    });

    return {
      success: true,
      ym: ym,
      bulanLabel: bulanLabel,
      year: year,
      month: month,
      daysInMonth: daysInMonth,
      daysMeta: daysMeta,
      hariEfektif: activeDaysSet.size,
      summary: { totalSiswa: matrixRows.length, H: totalH, T: totalT, S: totalS, I: totalI, A: totalA, TS: totalTS },
      rows: matrixRows,
      allSiswaList: allSiswa.map(s => ({ id: s.id, nama: s.nama, kelas: s.kelas, nipd: s.nipd, nisn: s.nisn }))
    };
  } catch (err) {
    return { success: false, message: "Gagal memuat laporan bulanan: " + err.message };
  }
}

function getLaporanIndividu(idSiswa, filterYm) {
  try {
    const allSiswa = bacaSiswaAktif_();
    const key = norm_(idSiswa);
    const siswa = allSiswa.find(s => s.id === idSiswa || norm_(s.id) === key || norm_(s.nipd) === key || norm_(s.nisn) === key);
    if (!siswa) {
      return { success: false, message: "Data siswa tidak ditemukan." };
    }

    const sh = ensureAbsensi_();
    const last = sh.getLastRow();
    const rawAbs = last > 1 ? sh.getRange(2, 1, last - 1, 9).getDisplayValues() : [];

    const NAMA_BULAN = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
    const rekapBulanMap = {};
    const logs = [];
    let sumH = 0, sumT = 0, sumS = 0, sumI = 0, sumA = 0, sumTS = 0, sumPulangCepat = 0;

    function isPeriodMatch(rowYm, mmNum) {
      if (!filterYm || filterYm === "ALL" || filterYm === "TAHUN_AJAR") return true;
      if (filterYm === "GANJIL") return (mmNum >= 7 && mmNum <= 12);
      if (filterYm === "GENAP") return (mmNum >= 1 && mmNum <= 6);
      return rowYm === filterYm;
    }

    rawAbs.forEach(r => {
      if (!isSameStudentRecord_(r, siswa)) return;
      const tglStr = String(r[1] || "").trim(); // dd/MM/yyyy
      const tParts = tglStr.split("/");
      if (tParts.length !== 3) return;

      const dd = tParts[0];
      const mm = tParts[1];
      const yyyy = tParts[2];
      const dayNum = parseInt(dd, 10);
      const mIdx = parseInt(mm, 10);
      const yNum = parseInt(yyyy, 10);
      if (isNaN(dayNum) || isNaN(mIdx) || isNaN(yNum)) return;

      const rowYm = yyyy + "-" + mm;
      const isoDate = yyyy + "-" + mm + "-" + dd;

      // Filter berdasarkan periode yang dipilih (Semester Ganjil / Genap / 1 Tahun / Bulan tertentu)
      if (!isPeriodMatch(rowYm, mIdx)) return;

      const status = String(r[7] || "").trim();
      const ket = String(r[8] || "").trim();
      const code = classifyAttendanceCode_(r) || "-";

      // Akumulasi Rekap & Matriks Tanggal (1-31) Per Bulan
      if (!rekapBulanMap[rowYm]) {
        const daysInMonth = new Date(yNum, mIdx, 0).getDate();
        rekapBulanMap[rowYm] = {
          ym: rowYm,
          year: yNum,
          month: mIdx,
          daysInMonth: daysInMonth,
          label: (NAMA_BULAN[mIdx] || mm) + " " + yyyy,
          days: {},
          H: 0, T: 0, S: 0, I: 0, A: 0, TS: 0
        };
      }
      
      rekapBulanMap[rowYm].days[dayNum] = code;

      const baseCode = code.replace('*', '');
      if (baseCode === "H") rekapBulanMap[rowYm].H++;
      else if (baseCode === "T") rekapBulanMap[rowYm].T++;
      else if (baseCode === "S") rekapBulanMap[rowYm].S++;
      else if (baseCode === "I") rekapBulanMap[rowYm].I++;
      else if (baseCode === "A") rekapBulanMap[rowYm].A++;

      if (code.includes('*')) rekapBulanMap[rowYm].TS++;

      if (baseCode === "H") {
        sumH++;
        if (ket.indexOf("Pulang Cepat") > -1) sumPulangCepat++;
      } else if (baseCode === "T") {
        sumT++;
        if (ket.indexOf("Pulang Cepat") > -1) sumPulangCepat++;
      } else if (baseCode === "S") sumS++;
      else if (baseCode === "I") sumI++;
      else if (baseCode === "A") sumA++;

      if (code.includes('*')) sumTS++;

      logs.push({
        idTransaksi: r[0] || "",
        tanggal: tglStr,
        isoDate: isoDate,
        masuk: r[2] || "-",
        keluar: r[3] || "-",
        status: status,
        code: code,
        ket: ket || "-"
      });
    });

    logs.sort((a, b) => b.isoDate.localeCompare(a.isoDate));
    const rekapBulanList = Object.keys(rekapBulanMap).sort().map(k => {
      const item = rekapBulanMap[k];
      const tot = item.H + item.T + item.S + item.I + item.A;
      item.total = tot;
      item.persen = tot > 0 ? Math.round(((item.H + item.T) / tot) * 100) : 0;
      return item;
    });

    const totalAll = sumH + sumT + sumS + sumI + sumA;
    const persenHadir = totalAll > 0 ? Math.round(((sumH + sumT) / totalAll) * 100) : 0;

    return {
      success: true,
      filterYm: filterYm || "ALL",
      siswa: {
        id: siswa.id,
        nama: siswa.nama,
        kelas: siswa.kelas || "-",
        nipd: siswa.nipd || "-",
        nisn: siswa.nisn || "-"
      },
      summary: {
        H: sumH,
        T: sumT,
        S: sumS,
        I: sumI,
        A: sumA,
        TS: sumTS,
        pulangCepat: sumPulangCepat,
        totalHari: totalAll,
        persen: persenHadir
      },
      rekapBulan: rekapBulanList,
      logs: logs
    };
  } catch (err) {
    return { success: false, message: "Gagal memuat laporan individu: " + err.message };
  }
}


/** API JSON untuk frontend Vercel. Simpan API_SHARED_SECRET pada Script Properties. */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expected = PropertiesService.getScriptProperties().getProperty('API_SHARED_SECRET');
    if (!expected || body.token !== expected) return jsonApiOutput_({success:false,message:'Unauthorized'}, 401);
    const handlers = {getAvailableSheets:getAvailableSheets,getSpreadsheetUrl:getSpreadsheetUrl,initDatabase:initDatabase,getDataSiswa:getDataSiswa,saveSiswa:saveSiswa,deleteSiswa:deleteSiswa,importBatchData:importBatchData,getAllDataForExport:getAllDataForExport,getDashboardStats:getDashboardStats,getKartuPelajarData:getKartuPelajarData,getPengaturan:getPengaturan,simpanPengaturan:simpanPengaturan,catatPresensi:catatPresensi,getRekapPresensi:getRekapPresensi,catatKetidakhadiran:catatKetidakhadiran,alpaSemuaBelum:alpaSemuaBelum,getMonitoringPresensi:getMonitoringPresensi,getLaporanMonitoringRentang:getLaporanMonitoringRentang,getLaporanBulanan:getLaporanBulanan,getLaporanIndividu:getLaporanIndividu};
    const action = String(body.action || '');
    if (!Object.prototype.hasOwnProperty.call(handlers, action)) return jsonApiOutput_({success:false,message:'Aksi tidak diizinkan'});
    const args = Array.isArray(body.args) ? body.args : [];
    const result = handlers[action].apply(null, args);
    return jsonApiOutput_({success:true,data:result});
  } catch (err) {
    return jsonApiOutput_({success:false,message:err && err.message ? err.message : String(err)});
  }
}
function jsonApiOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
