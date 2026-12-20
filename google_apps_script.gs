/**
 * =========================================================================
 * GOOGLE APPS SCRIPT - SISTEM PENILAIAN SKALA KOMPETENSI MEKANIK ALAT BERAT
 * SPREADSHEET ID: 1Q9l9JaCe8yhgiewqkhIxXzd6y3sIP-8FPh-dFUqJlIU
 * =========================================================================
 * 
 * PETUNJUK PENERAPAN / DEPLOYMENT:
 * 1. Buka Google Spreadsheet Anda:
 *    https://docs.google.com/spreadsheets/d/1Q9l9JaCe8yhgiewqkhIxXzd6y3sIP-8FPh-dFUqJlIU/edit
 * 2. Klik menu atas: Ekstensi (Extensions) > Apps Script
 * 3. Hapus seluruh isi editor lama di Code.gs
 * 4. Salin (copy) dan tempel (paste) seluruh isi kode file ini ke editor Apps Script
 * 5. Klik icon 'Simpan' (Ctrl + S)
 * 6. Di dropdown fungsi (sebelah tombol Jalankan), pilih: setupSheetHeadersAndTrainers
 * 7. Klik 'Jalankan' (Run) sekali -> Berikan izin / autorisasi Google akun bila diminta
 * 8. Klik tombol biru 'Deploy' (Terapkan) di pojok kanan atas > 'Manage deployments' (Kelola Penerapan)
 *    - Edit deployment aktif atau buat 'New deployment'
 *    - Jenis: Web app (Aplikasi Web)
 *    - Execute as: Me (Email akun Google Anda)
 *    - Who has access: Anyone (Siapa saja, bahkan anonim - tanpa login Google)
 * 9. Klik 'Deploy'. URL Web App Anda:
 *    https://script.google.com/macros/s/AKfycbyYKWTI2xu6Y606YDcu7-fE6ZCA13AIfkIyfaAxAT_o5A19m242MqAj3E1hbhwYhmziiQ/exec
 * =========================================================================
 */

// Spreadsheet ID default (jika script dipasang terpisah (standalone) atau bound)
var SPREADSHEET_ID = "1Q9l9JaCe8yhgiewqkhIxXzd6y3sIP-8FPh-dFUqJlIU";

function getSpreadsheet() {
  try {
    return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
  } catch (err) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
}

/**
 * 1. SETUP AWAL OTOMATIS:
 * Jalankan fungsi ini sekali di Apps Script untuk memastikan struktur tab & header sudah sesuai.
 */
function setupSheetHeadersAndTrainers() {
  var ss = getSpreadsheet();

  // A. Tab Akses_Trainer (Role disederhanakan: "Instructor"; password di-hash SHA-256)
  var sTrainer = ss.getSheetByName("Akses_Trainer") || ss.insertSheet("Akses_Trainer");
  if (sTrainer.getLastRow() <= 1) {
    sTrainer.clear();
    sTrainer.appendRow(["ID_Trainer", "Nama", "Email", "Password", "Role", "Status"]);
    var initPass = Utilities.getUuid().slice(0, 12);
    var initHash = hashPassword_(initPass);
    sTrainer.appendRow(["TRN-01", "Dr. Hendra Asesor, M.T.", "hendra.asesor@komite.id", initHash, "Instructor", "Aktif"]);
    sTrainer.appendRow(["TRN-02", "Ir. Arisandi S., M.Eng.", "arisandi@komite.id", hashPassword_(Utilities.getUuid().slice(0, 12)), "Instructor", "Aktif"]);
    sTrainer.appendRow(["TRN-03", "Ahmad Fauzi, S.T.", "ahmad.fauzi@komite.id", hashPassword_(Utilities.getUuid().slice(0, 12)), "Instructor", "Aktif"]);
    sTrainer.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#dce9ff");
    Logger.log("Password awal TRN-01 (segera ubah): " + initPass);
  }

  // B. Tab List_Peserta (Tempat_Assesment, tanpa No_Antrean)
  var sPeserta = ss.getSheetByName("List_Peserta") || ss.insertSheet("List_Peserta");
  if (sPeserta.getLastRow() === 0) {
    sPeserta.appendRow(["No", "NIP", "Nama", "Posisi", "Departemen", "Waktu_Presensi", "Tempat_Assesment", "Status_Uji", "Timestamp"]);
    sPeserta.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#dce9ff");
  }

  // C. Tab Hasil (1 Baris per NIP)
  var sHasil = ss.getSheetByName("Hasil") || ss.insertSheet("Hasil");
  if (sHasil.getLastRow() === 0) {
    sHasil.appendRow(["ID_Asesmen", "Tanggal", "NIP_Peserta", "Nama_Peserta", "Posisi", "Departemen", "Trainer_ID", "Nama_Trainer", "Skor_Akhir", "Status_Kelulusan", "Rekomendasi", "Catatan_Eksekutif", "Timestamp", "Nama_Assesment"]);
    sHasil.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#dce9ff");
  }

  // D. Tab Draft_Asesmen (Penyimpanan parsial progres asesmen)
  var sDraft = ss.getSheetByName("Draft_Asesmen") || ss.insertSheet("Draft_Asesmen");
  if (sDraft.getLastRow() === 0) {
    sDraft.appendRow(["NIP", "Nama", "Assesment", "Progress_Pct", "Rated_Count", "Total_Count", "Scores_JSON", "Notes_JSON", "Trainer_ID", "Trainer_Nama", "Timestamp"]);
    sDraft.getRange(1, 1, 1, 11).setFontWeight("bold").setBackground("#dce9ff");
  }

  // E. Tab Log_Book (Log Book Harian Praktik Peserta per Unit & HM)
  var sLogBook = ss.getSheetByName("Log_Book") || ss.insertSheet("Log_Book");
  if (sLogBook.getLastRow() === 0) {
    sLogBook.appendRow([
      "Id_logbook",
      "Id_peserta",
      "Nama_Peserta",
      "Lokasi",
      "date",
      "model_unit",
      "nomer_unit",
      "hm_unit",
      "uraian_logbook",
      "mater_kompetensi",
      "keterangan",
      "nama_mentor",
      "nomer_mentor",
      "Timestamp"
    ]);
    sLogBook.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#dce9ff");
  }

  // F. Tab Evaluasi_Mentor (Penilaian & Catatan Supervisi Mentor/SPV)
  var sEvaluasi = ss.getSheetByName("Evaluasi_Mentor") || ss.insertSheet("Evaluasi_Mentor");
  if (sEvaluasi.getLastRow() === 0) {
    sEvaluasi.appendRow([
      "id_logbook",
      "id_mentor",
      "nama_mentor",
      "nilai_kedisiplinan",
      "nilai_inisiatif",
      "nilai_pemahaman",
      "nilai_safety",
      "catatan_mentor",
      "timestamp"
    ]);
    sEvaluasi.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#dce9ff");
  }

  // F2. Tab List_Mentor (Akun Mentor / SPV untuk Login Penilaian Log Book)
  var sMentor = ss.getSheetByName("List_Mentor") || ss.insertSheet("List_Mentor");
  if (sMentor.getLastRow() === 0) {
    sMentor.appendRow(["id_mentor", "nama_mentor", "password", "jabatan", "status"]);
    sMentor.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#dce9ff");
  }

  // G. Tab Presensi_Harian (Riwayat Presensi Harian Peserta per Tanggal)
  var sPresensiHarian = ss.getSheetByName("Presensi_Harian") || ss.insertSheet("Presensi_Harian");
  if (sPresensiHarian.getLastRow() === 0) {
    sPresensiHarian.appendRow([
      "ID_Presensi",
      "Tanggal",
      "NIP",
      "Nama",
      "Posisi",
      "Departemen",
      "Waktu_Presensi",
      "Tempat_Assesment",
      "Trainer",
      "Kode_Sesi",
      "Status",
      "Timestamp"
    ]);
    sPresensiHarian.getRange(1, 1, 1, 12).setFontWeight("bold").setBackground("#dce9ff");
  }

  // H. Tab Practical_Assesment (Kriteria Praktik Power Tools KIMPAK)
  var sPractical = ss.getSheetByName("Practical_Assesment") || ss.insertSheet("Practical_Assesment");
  if (sPractical.getLastRow() === 0) {
    sPractical.appendRow([
      "Id_Practical_Assesment_Criterria",
      "Document_Number",
      "Judul_Topik",
      "Alat_Peralatan",
      "Competency_Name",
      "Performance_Criteria ",
      "criteria_number",
      "criteria",
      "Petunjuk untuk Penguji"
    ]);
    sPractical.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#dce9ff");
  }

  // I. Tab Hasil_Practical_Assesment (Hasil Penilaian Uji Praktik per NIP & Topik)
  var sHasilPractical = ss.getSheetByName("Hasil_Practical_Assesment") || ss.insertSheet("Hasil_Practical_Assesment");
  if (sHasilPractical.getLastRow() === 0) {
    sHasilPractical.appendRow([
      "ID_Asesmen",
      "Tanggal",
      "NIP_Peserta",
      "Nama_Peserta",
      "Posisi",
      "Departemen",
      "Trainer_ID",
      "Nama_Trainer",
      "Skor_Akhir",
      "Status_Kelulusan",
      "Rekomendasi",
      "Catatan_Eksekutif",
      "Timestamp",
      "Judul_Topik"
    ]);
    sHasilPractical.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#dce9ff");
  }

  // J. Tab Grading_System (Pemetaan Grade & Mandatory Training per Kompetensi)
  var sGrading = ss.getSheetByName("Grading_System") || ss.insertSheet("Grading_System");
  if (sGrading.getLastRow() === 0) {
    sGrading.appendRow(["Grade", "No", "Cluster", "Kompetensi", "Mandatory Training"]);
    sGrading.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#dce9ff");
  }

  Logger.log("Setup Google Sheets selesai berhasil!");
}

/**
 * 2. ENDPOINT GET (Public Web App)
 * Mengambil data secara publik tanpa perlu login Google
 */
// Helper baca seluruh nilai sheet dengan normalisasi kolom tanggal (mencegah pergeseran UTC -1 hari)
function getSheetValuesSafe(sheet, dateColIndices, tz) {
  if (!sheet) return [];
  var vals = sheet.getDataRange().getValues();
  if (!dateColIndices || !dateColIndices.length || vals.length <= 1) return vals;
  var zone = tz || "Asia/Makassar";
  for (var r = 1; r < vals.length; r++) {
    for (var i = 0; i < dateColIndices.length; i++) {
      var colIdx = dateColIndices[i];
      if (colIdx < vals[r].length && vals[r][colIdx] instanceof Date) {
        vals[r][colIdx] = Utilities.formatDate(vals[r][colIdx], zone, "yyyy-MM-dd");
      }
    }
  }
  return vals;
}

function getSpreadsheetTimeZoneSafe(ss) {
  try {
    return ss.getSpreadsheetTimeZone() || "Asia/Makassar";
  } catch (e) {
    return "Asia/Makassar";
  }
}

function normalizeDateStringForSheet(rawDate, tz) {
  var zone = tz || "Asia/Makassar";
  if (!rawDate) return Utilities.formatDate(new Date(), zone, "yyyy-MM-dd");
  if (rawDate instanceof Date) return Utilities.formatDate(rawDate, zone, "yyyy-MM-dd");
  var s = String(rawDate).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  var m2 = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m2) {
    var dd = ("0" + m2[1]).slice(-2);
    var mm = ("0" + m2[2]).slice(-2);
    return m2[3] + "-" + mm + "-" + dd;
  }
  return s || Utilities.formatDate(new Date(), zone, "yyyy-MM-dd");
}

function toSheetDateObject_(isoDateStr, tz) {
  var zone = tz || "Asia/Makassar";
  var s = normalizeDateStringForSheet(isoDateStr, zone);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return null;
  // Simpan di jam 12:00 pada zona waktu spreadsheet agar tidak bergeser -1 hari saat konversi UTC
  return Utilities.parseDate(s + " 12:00:00", zone, "yyyy-MM-dd HH:mm:ss");
}

function ensureHeaderCol_(sheet, colName) {
  var lastCol = Math.max(1, sheet.getLastColumn());
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var target = String(colName || "").trim().toLowerCase();
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || "").trim().toLowerCase() === target) {
      return i + 1;
    }
  }
  var newCol = headers.length + 1;
  // Jika kolom terakhir kosong (mis. sheet baru), pakai kolom tersebut
  if (headers.length === 1 && !String(headers[0] || "").trim()) newCol = 1;
  sheet.getRange(1, newCol).setValue(colName).setFontWeight("bold").setBackground("#dce9ff");
  return newCol;
}

function getHeaderIndexMap_(sheet) {
  var map = {};
  if (!sheet || sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) return map;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  for (var i = 0; i < headers.length; i++) {
    var k = String(headers[i] || "").trim().toLowerCase();
    if (k && map[k] === undefined) map[k] = i + 1; // 1-indexed
  }
  return map;
}

function sha256Hex_(input) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(input), Utilities.Charset.UTF_8);
  var out = [];
  for (var i = 0; i < bytes.length; i++) {
    var v = (bytes[i] + 256) % 256;
    out.push(("0" + v.toString(16)).slice(-2));
  }
  return out.join("");
}

function hashPassword_(plainPassword, saltOpt) {
  var salt = saltOpt || Utilities.getUuid().replace(/-/g, "").slice(0, 16);
  var digest = sha256Hex_(salt + ":" + String(plainPassword));
  return "sha256$" + salt + "$" + digest;
}

function verifyPassword_(plainPassword, storedValue) {
  var s = String(storedValue || "").trim();
  var p = String(plainPassword || "").trim();
  if (!s || !p) return false;
  if (s.indexOf("sha256$") === 0) {
    var parts = s.split("$");
    if (parts.length !== 3) return false;
    var expected = sha256Hex_(parts[1] + ":" + p);
    return expected === parts[2];
  }
  // Kompatibilitas transisi sebelum migrateTrainerPasswordsToHash() dijalankan
  return s === p;
}

function parseSessionMeta_(labelStr, explicitSesiKe, explicitJenis) {
  var raw = String(labelStr || "").trim();
  var low = raw.toLowerCase();
  var sesiKe = Number(explicitSesiKe) || 0;
  var jenis = String(explicitJenis || "").trim();

  if (!jenis) {
    if (low.indexOf("ulang") >= 0 || low.indexOf("remed") >= 0 || low.indexOf("remidi") >= 0) {
      jenis = "Ulang";
    } else {
      jenis = "Utama";
    }
  }
  if (!sesiKe) {
    var m = raw.match(/(\d+)/);
    if (m) {
      sesiKe = parseInt(m[1], 10) || 1;
      if (jenis === "Ulang" && low.indexOf("ulang") >= 0) {
        sesiKe = sesiKe + 1;
      }
    } else {
      sesiKe = 1;
    }
  }
  return { sesiKe: sesiKe, jenis: jenis };
}

// Sembunyikan kolom Password (kolom D) dari respons publik agar kredensial trainer tidak bocor
function stripTrainerPasswords(rows) {
  if (!rows || !rows.length) return rows || [];
  return rows.map(function (r, i) {
    if (i === 0) return r; // header tetap
    var c = r.slice();
    if (c.length > 3) c[3] = "";
    return c;
  });
}

// =========================================================================
// HELPER AUTENTIKASI MENTOR (TAB: List_Mentor)
// Header dideteksi fleksibel (tidak bergantung urutan kolom):
//   id_mentor / id / nip / nik, nama_mentor / nama, password / sandi / pin,
//   jabatan / posisi / role, status
// =========================================================================
function getMentorSheet_(ss) {
  var exact = ss.getSheetByName("List_Mentor");
  if (exact) return exact;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (String(sheets[i].getName() || "").trim().toLowerCase() === "list_mentor") {
      return sheets[i];
    }
  }
  return null;
}

function getMentorColumnMap_(sheet) {
  var map = { id: 0, nama: 1, pass: 2, jabatan: -1, status: -1 };
  if (!sheet || sheet.getLastColumn() === 0) return map;
  var hdrs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var foundId = false, foundNama = false, foundPass = false;
  for (var i = 0; i < hdrs.length; i++) {
    var k = String(hdrs[i] || "").trim().toLowerCase().replace(/\s+/g, "_");
    if (!foundId && (k === "id_mentor" || k === "mentor_id" || k === "id" || k === "nip" || k === "nik" || k === "kode_mentor")) {
      map.id = i; foundId = true;
    } else if (!foundNama && (k === "nama_mentor" || k === "nama" || k === "name" || k === "mentor_name" || k === "nama_lengkap")) {
      map.nama = i; foundNama = true;
    } else if (!foundPass && (k === "password" || k === "pass" || k === "sandi" || k === "kata_sandi" || k === "pin")) {
      map.pass = i; foundPass = true;
    } else if (map.jabatan < 0 && (k === "jabatan" || k === "posisi" || k === "role" || k === "divisi" || k === "section")) {
      map.jabatan = i;
    } else if (map.status < 0 && (k === "status" || k === "aktif")) {
      map.status = i;
    }
  }
  return map;
}

function isValidMentorIdTemplate_(rawId) {
  var id = String(rawId || "").trim().toUpperCase();
  // Format resmi: MMI12312, EL-CV21093434, PGP2601221
  return /^[A-Z]{2,6}(?:-[A-Z]{1,6})?\d{4,12}$/.test(id);
}

function isValidBirthDatePassword_(rawPass) {
  var p = String(rawPass || "").trim();
  if (!/^\d{8}$/.test(p)) return false;
  var dd = parseInt(p.slice(0, 2), 10);
  var mm = parseInt(p.slice(2, 4), 10);
  var yyyy = parseInt(p.slice(4, 8), 10);
  if (yyyy < 1940 || yyyy > 2012 || mm < 1 || mm > 12 || dd < 1 || dd > 31) return false;
  var dt = new Date(yyyy, mm - 1, dd);
  return dt.getFullYear() === yyyy && dt.getMonth() === (mm - 1) && dt.getDate() === dd;
}

function ensureListMentorSheet_(ss) {
  var sMentor = getMentorSheet_(ss);
  if (!sMentor) {
    sMentor = ss.insertSheet("List_Mentor");
    sMentor.appendRow(["id_mentor", "nama_mentor", "password", "jabatan", "status"]);
    sMentor.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#dce9ff");
  } else if (sMentor.getLastRow() === 0) {
    sMentor.appendRow(["id_mentor", "nama_mentor", "password", "jabatan", "status"]);
    sMentor.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#dce9ff");
  }
  return sMentor;
}

function registerMentorToSheet_(ss, idClean, namaClean, passStr, jabatanOpt) {
  var sMentor = ensureListMentorSheet_(ss);
  var col = getMentorColumnMap_(sMentor);
  var maxIdx = Math.max(col.id, col.nama, col.pass, col.jabatan >= 0 ? col.jabatan : 0, col.status >= 0 ? col.status : 0, 4);
  var newRow = [];
  for (var i = 0; i <= maxIdx; i++) newRow.push("");

  newRow[col.id] = idClean;
  newRow[col.nama] = namaClean;
  newRow[col.pass] = hashPassword_(passStr);
  if (col.jabatan >= 0) newRow[col.jabatan] = jabatanOpt || "Mentor";
  if (col.status >= 0) newRow[col.status] = "Aktif";

  var nextRow = sMentor.getLastRow() + 1;
  sMentor.getRange(nextRow, col.id + 1).setNumberFormat("@");
  sMentor.getRange(nextRow, col.pass + 1).setNumberFormat("@");
  sMentor.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);
  SpreadsheetApp.flush();

  return {
    id: idClean,
    nama: namaClean,
    jabatan: jabatanOpt || "Mentor",
    status: "Aktif"
  };
}

function authenticateMentor_(ss, idInput, passInput, options) {
  var opts = options || {};
  var idClean = String(idInput || "").trim().toUpperCase();
  var idNorm = idClean.toLowerCase();
  var passStr = String(passInput || "").trim();
  if (!idNorm || !passStr) {
    return { ok: false, message: "ID Mentor dan password wajib diisi." };
  }

  var sMentor = getMentorSheet_(ss);
  if (sMentor && sMentor.getLastRow() > 1) {
    var col = getMentorColumnMap_(sMentor);
    var rows = sMentor.getDataRange().getValues();
    for (var r = 1; r < rows.length; r++) {
      var row = rows[r];
      var rowId = String(row[col.id] || "").trim();
      if (!rowId || rowId.toLowerCase() !== idNorm) continue;

      var rowStatus = col.status >= 0 ? String(row[col.status] || "").trim().toLowerCase() : "";
      if (rowStatus && (rowStatus.indexOf("non") >= 0 || rowStatus.indexOf("tidak") >= 0 || rowStatus === "inactive")) {
        return { ok: false, message: "Akun mentor " + rowId + " sedang nonaktif." };
      }

      var storedPass = String(row[col.pass] || "").trim();
      if (!storedPass) {
        return { ok: false, message: "Password untuk mentor " + rowId + " belum diatur di List_Mentor." };
      }
      if (!verifyPassword_(passStr, storedPass)) {
        return { ok: false, message: "Password tidak cocok untuk ID Mentor " + rowId + ". Gunakan tanggal lahir DDMMYYYY (contoh: 20051999)." };
      }

      return {
        ok: true,
        mentor: {
          id: rowId,
          nama: String(row[col.nama] || rowId).trim(),
          jabatan: col.jabatan >= 0 ? String(row[col.jabatan] || "").trim() : "Mentor",
          status: col.status >= 0 ? (String(row[col.status] || "Aktif").trim() || "Aktif") : "Aktif"
        }
      };
    }
  }

  // Belum ada di List_Mentor -> validasi template ID & password tanggal lahir (DDMMYYYY)
  if (!isValidMentorIdTemplate_(idClean)) {
    return {
      ok: false,
      code: "INVALID_TEMPLATE",
      message: "ID Mentor '" + idClean + "' belum terdaftar dan format tidak sesuai. Gunakan ID lengkap seperti MMI12312, EL-CV21093434, atau PGP2601221."
    };
  }
  if (!isValidBirthDatePassword_(passStr)) {
    return {
      ok: false,
      code: "INVALID_TEMPLATE",
      message: "Password harus berupa tanggal lahir valid format DDMMYYYY (8 digit angka: tanggal, bulan, tahun). Contoh: 20051999."
    };
  }

  if (opts.registerIfMissing) {
    var namaClean = String(opts.namaMentor || "").trim();
    if (!namaClean || namaClean.length < 3) {
      return {
        ok: false,
        code: "MENTOR_NOT_FOUND",
        message: "Nama lengkap mentor wajib diisi (minimal 3 karakter) untuk mendaftar ke List_Mentor."
      };
    }
    var newMentor = registerMentorToSheet_(ss, idClean, namaClean, passStr, opts.jabatan);
    return {
      ok: true,
      registered: true,
      mentor: newMentor
    };
  }

  return {
    ok: false,
    code: "MENTOR_NOT_FOUND",
    message: "ID Mentor '" + idClean + "' belum terdaftar di List_Mentor. Pastikan ID & tanggal lahir sudah benar, isi Nama Lengkap, lalu klik Daftar & Nilai."
  };
}

function createMentorSession_(mentorObj) {
  var token = "MNT-" + Utilities.getUuid();
  try {
    CacheService.getScriptCache().put("mentor_sess_" + token, JSON.stringify(mentorObj), 21600); // 6 jam
  } catch (eCache) {}
  return token;
}

function getMentorSession_(token) {
  var t = String(token || "").trim();
  if (!t || t.indexOf("MNT-") !== 0) return null;
  try {
    var raw = CacheService.getScriptCache().get("mentor_sess_" + t);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (eCache) {
    return null;
  }
}

function removeMentorSession_(token) {
  var t = String(token || "").trim();
  if (!t) return;
  try {
    CacheService.getScriptCache().remove("mentor_sess_" + t);
  } catch (eCache) {}
}

function getPublicMentorList_(ss) {
  var sMentor = getMentorSheet_(ss);
  if (!sMentor || sMentor.getLastRow() <= 1) return [];
  var col = getMentorColumnMap_(sMentor);
  var rows = sMentor.getDataRange().getValues();
  var out = [];
  for (var r = 1; r < rows.length; r++) {
    var rowId = String(rows[r][col.id] || "").trim();
    if (!rowId) continue;
    out.push({
      id: rowId,
      nama: String(rows[r][col.nama] || rowId).trim(),
      jabatan: col.jabatan >= 0 ? String(rows[r][col.jabatan] || "").trim() : "Mentor",
      status: col.status >= 0 ? (String(rows[r][col.status] || "Aktif").trim() || "Aktif") : "Aktif"
    });
  }
  return out;
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : "";
    var page = (e && e.parameter && e.parameter.page) ? String(e.parameter.page).trim().toLowerCase() : "";

    // Mode Hybrid: bila URL dibuka langsung tanpa ?action=..., tampilkan halaman web (index.html / admin.html)
    if (!action) {
      try {
        var htmlName = (page === "admin") ? "admin" : "index";
        var htmlTitle = (page === "admin") ? "Admin Panel - MECAS" : "MECAS - Sistem Asesmen Mekanik";
        var outHtml = HtmlService.createHtmlOutputFromFile(htmlName).getContent();
        if (htmlName === "index" && e && e.parameter) {
          var gasParams = {
            id_logbook: String(e.parameter.id_logbook || "").trim(),
            idLogbook: String(e.parameter.idLogbook || "").trim(),
            id: String(e.parameter.id || "").trim(),
            kode: String(e.parameter.kode || "").trim()
          };
          var injectTag = "<script>window.__GAS_PARAMS__=" + JSON.stringify(gasParams).replace(/</g, "\\u003c") + ";</script>";
          outHtml = /<head[^>]*>/i.test(outHtml)
            ? outHtml.replace(/<head[^>]*>/i, function (m) { return m + injectTag; })
            : (injectTag + outHtml);
        }
        return HtmlService.createHtmlOutput(outHtml)
          .setTitle(htmlTitle)
          .addMetaTag("viewport", "width=device-width, initial-scale=1")
          .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
      } catch (htmlErr) {
        // Jika file HTML belum diunggah ke Apps Script, lanjut sebagai respons ping API
        action = "ping";
      }
    }

    var ss = getSpreadsheet();
    var tz = getSpreadsheetTimeZoneSafe(ss);

    if (action === "ping") {
      return createJsonResponse({
        status: "ok",
        message: "API MECAS Mekanik Aktif & Siap Menerima Data",
        timezone: tz,
        timestamp: new Date().toISOString()
      });
    }

    if (action === "getAll") {
      var sTrainer = ss.getSheetByName("Akses_Trainer");
      var sPeserta = ss.getSheetByName("List_Peserta");
      var sComp = ss.getSheetByName("Competency_Details");
      var sHasil = ss.getSheetByName("Hasil");
      var sDraft = ss.getSheetByName("Draft_Asesmen");
      var sLog = ss.getSheetByName("Log_Book");
      var sEval = ss.getSheetByName("Evaluasi_Mentor");
      var sPres = ss.getSheetByName("Presensi_Harian");
      var sPrac = ss.getSheetByName("Practical_Assesment");
      var sHPrac = ss.getSheetByName("Hasil_Practical_Assesment");
      var sGrading = ss.getSheetByName("Grading_System");

      return createJsonResponse({
        status: "success",
        authorized: true,
        timezone: tz,
        data: {
          trainers: sTrainer ? stripTrainerPasswords(sTrainer.getDataRange().getValues()) : [],
          peserta: sPeserta ? sPeserta.getDataRange().getValues() : [],
          competencies: sComp ? sComp.getDataRange().getValues() : [],
          hasil: getSheetValuesSafe(sHasil, [1], tz),
          drafts: sDraft ? sDraft.getDataRange().getValues() : [],
          logbook: getSheetValuesSafe(sLog, [4], tz),
          evaluasiMentor: sEval ? sEval.getDataRange().getValues() : [],
          presensiHarian: getSheetValuesSafe(sPres, [1], tz),
          practicalAssesment: sPrac ? sPrac.getDataRange().getValues() : [],
          hasilPractical: getSheetValuesSafe(sHPrac, [1], tz),
          gradingSystem: sGrading ? sGrading.getDataRange().getValues() : []
        }
      });
    }

    if (action === "getTrainers") {
      var s = ss.getSheetByName("Akses_Trainer");
      return createJsonResponse({ status: "success", data: s ? stripTrainerPasswords(s.getDataRange().getValues()) : [] });
    }

    if (action === "getPeserta") {
      var s = ss.getSheetByName("List_Peserta");
      return createJsonResponse({ status: "success", data: s ? s.getDataRange().getValues() : [] });
    }

    if (action === "getHasil") {
      var s = ss.getSheetByName("Hasil");
      return createJsonResponse({ status: "success", data: getSheetValuesSafe(s, [1], tz) });
    }

    if (action === "getDrafts") {
      var s = ss.getSheetByName("Draft_Asesmen");
      return createJsonResponse({ status: "success", data: s ? s.getDataRange().getValues() : [] });
    }

    if (action === "getDraftById") {
      var targetDraftId = String((e && e.parameter && (e.parameter.idAsesmen || e.parameter.id_asesmen || e.parameter.id)) || "").trim().toLowerCase();
      var targetDraftNip = String((e && e.parameter && e.parameter.nip) || "").trim().toLowerCase();
      if (!targetDraftId && !targetDraftNip) {
        return createJsonResponse({ status: "error", message: "Parameter idAsesmen wajib diisi." });
      }
      var sDr = ss.getSheetByName("Draft_Asesmen");
      if (!sDr || sDr.getLastRow() <= 1) {
        return createJsonResponse({ status: "notfound", message: "Tab Draft_Asesmen kosong." });
      }
      var dHdr = getHeaderIndexMap_(sDr);
      var idColIdx = dHdr["id_asesmen"] ? dHdr["id_asesmen"] - 1 : -1;
      var dRows = sDr.getDataRange().getValues();
      var foundDraft = null;
      for (var dr = dRows.length - 1; dr >= 1; dr--) {
        var rDr = dRows[dr];
        var rIdAses = idColIdx >= 0 ? String(rDr[idColIdx] || "").trim().toLowerCase() : "";
        var rNipDr = String(rDr[0] || "").trim().toLowerCase();
        if (targetDraftId && rIdAses && rIdAses === targetDraftId) {
          foundDraft = {
            idAsesmen: String(rDr[idColIdx] || "").trim(),
            nip: String(rDr[0] || "").trim(),
            nama: String(rDr[1] || "").trim(),
            assesment: String(rDr[2] || "").trim(),
            progressPct: Number(rDr[3]) || 0,
            ratedCount: Number(rDr[4]) || 0,
            totalCount: Number(rDr[5]) || 0,
            scoresJson: String(rDr[6] || "{}"),
            notesJson: String(rDr[7] || "{}"),
            trainerId: String(rDr[8] || "").trim(),
            trainerNama: String(rDr[9] || "").trim(),
            timestamp: rDr[10] instanceof Date ? rDr[10].toISOString() : String(rDr[10] || ""),
            sesiAsesmen: String(rDr[11] || "").trim()
          };
          break;
        }
        if (!foundDraft && !targetDraftId && targetDraftNip && rNipDr === targetDraftNip) {
          foundDraft = {
            idAsesmen: rIdAses ? String(rDr[idColIdx] || "").trim() : "",
            nip: String(rDr[0] || "").trim(),
            nama: String(rDr[1] || "").trim(),
            assesment: String(rDr[2] || "").trim(),
            progressPct: Number(rDr[3]) || 0,
            ratedCount: Number(rDr[4]) || 0,
            totalCount: Number(rDr[5]) || 0,
            scoresJson: String(rDr[6] || "{}"),
            notesJson: String(rDr[7] || "{}"),
            trainerId: String(rDr[8] || "").trim(),
            trainerNama: String(rDr[9] || "").trim(),
            timestamp: rDr[10] instanceof Date ? rDr[10].toISOString() : String(rDr[10] || ""),
            sesiAsesmen: String(rDr[11] || "").trim()
          };
        }
      }
      if (!foundDraft) {
        return createJsonResponse({ status: "notfound", message: "Draf untuk ID tersebut belum ditemukan." });
      }
      return createJsonResponse({ status: "success", data: foundDraft });
    }

    if (action === "getCompetencies") {
      var s = ss.getSheetByName("Competency_Details");
      return createJsonResponse({ status: "success", data: s ? s.getDataRange().getValues() : [] });
    }

    if (action === "getLogBook") {
      var s = ss.getSheetByName("Log_Book");
      return createJsonResponse({ status: "success", data: getSheetValuesSafe(s, [4], tz) });
    }

    if (action === "getEvaluasiMentor") {
      var s = ss.getSheetByName("Evaluasi_Mentor");
      return createJsonResponse({ status: "success", data: s ? s.getDataRange().getValues() : [] });
    }

    if (action === "getListMentor") {
      return createJsonResponse({ status: "success", data: getPublicMentorList_(ss) });
    }

    // Ambil 1 entri Log Book spesifik beserta evaluasi mentor (jika sudah dinilai) — cepat & akurat untuk link WA mentor
    if (action === "getLogBookDetail") {
      var rawId = String((e && e.parameter && (e.parameter.id || e.parameter.id_logbook || e.parameter.idLogbook)) || "").trim();
      var targetIdLow = rawId.toLowerCase();
      if (!targetIdLow) {
        return createJsonResponse({ status: "error", message: "Parameter id (id_logbook) wajib diisi." });
      }

      var sLogD = ss.getSheetByName("Log_Book");
      var logEntry = null;
      if (sLogD && sLogD.getLastRow() > 1) {
        var lVals = getSheetValuesSafe(sLogD, [4], tz);
        var lHdr = getHeaderIndexMap_(sLogD);
        var spIdx = (lHdr["status_penilaian"] ? lHdr["status_penilaian"] - 1 : -1);
        for (var li = 1; li < lVals.length; li++) {
          var rowL = lVals[li];
          var rId = String(rowL[0] || "").trim();
          if (rId && rId.toLowerCase() === targetIdLow) {
            logEntry = {
              idLogbook: rId,
              idPeserta: String(rowL[1] || "").trim(),
              namaPeserta: String(rowL[2] || "").trim(),
              lokasi: String(rowL[3] || "").trim(),
              date: normalizeDateStringForSheet(rowL[4], tz),
              modelUnit: String(rowL[5] || "").trim(),
              nomerUnit: String(rowL[6] || "").trim(),
              hmUnit: String(rowL[7] || "").trim(),
              uraianLogbook: String(rowL[8] || "").trim(),
              materKompetensi: String(rowL[9] || "").trim(),
              keterangan: String(rowL[10] || "").trim(),
              namaMentor: String(rowL[11] || "").trim(),
              nomerMentor: String(rowL[12] || "").trim(),
              timestamp: rowL[13] instanceof Date ? Utilities.formatDate(rowL[13], tz, "yyyy-MM-dd HH:mm:ss") : String(rowL[13] || "").trim(),
              statusPenilaian: spIdx >= 0 ? String(rowL[spIdx] || "").trim() : ""
            };
            break;
          }
        }
      }

      if (!logEntry) {
        return createJsonResponse({ status: "notfound", message: "Log Book dengan ID '" + rawId + "' tidak ditemukan." });
      }

      // Lengkapi nama/posisi dari List_Peserta bila tersedia
      var sPesertaD = ss.getSheetByName("List_Peserta");
      var pesertaInfo = null;
      if (sPesertaD && sPesertaD.getLastRow() > 1 && logEntry.idPeserta) {
        var pVals = sPesertaD.getRange(2, 2, sPesertaD.getLastRow() - 1, 4).getValues();
        var pidLow = logEntry.idPeserta.toLowerCase();
        for (var pi = 0; pi < pVals.length; pi++) {
          if (String(pVals[pi][0] || "").trim().toLowerCase() === pidLow) {
            pesertaInfo = {
              nip: String(pVals[pi][0] || "").trim(),
              nama: String(pVals[pi][1] || "").trim(),
              posisi: String(pVals[pi][2] || "").trim(),
              departemen: String(pVals[pi][3] || "").trim()
            };
            break;
          }
        }
      }

      // Cek apakah sudah pernah dinilai di Evaluasi_Mentor
      var sEvalD = ss.getSheetByName("Evaluasi_Mentor");
      var existingEval = null;
      if (sEvalD && sEvalD.getLastRow() > 1) {
        var eVals = sEvalD.getDataRange().getValues();
        for (var ei = 1; ei < eVals.length; ei++) {
          var eRow = eVals[ei];
          if (String(eRow[0] || "").trim().toLowerCase() === targetIdLow) {
            existingEval = {
              idLogbook: String(eRow[0] || "").trim(),
              idMentor: String(eRow[1] || "").trim(),
              namaMentor: String(eRow[2] || "").trim(),
              nilaiKedisiplinan: String(eRow[3] || "Baik").trim(),
              nilaiInisiatif: String(eRow[4] || "Baik").trim(),
              nilaiPemahaman: String(eRow[5] || "Baik").trim(),
              nilaiSafety: String(eRow[6] || "Baik").trim(),
              catatanMentor: String(eRow[7] || "").trim(),
              timestamp: eRow[8] instanceof Date ? Utilities.formatDate(eRow[8], tz, "yyyy-MM-dd HH:mm:ss") : String(eRow[8] || "").trim()
            };
            break;
          }
        }
      }

      return createJsonResponse({
        status: "success",
        data: {
          logbook: logEntry,
          peserta: pesertaInfo,
          evaluasi: existingEval
        }
      });
    }

    if (action === "getPresensiHarian") {
      var s = ss.getSheetByName("Presensi_Harian");
      return createJsonResponse({ status: "success", data: getSheetValuesSafe(s, [1], tz) });
    }

    if (action === "getPracticalAssesment" || action === "getPracticalAssessment") {
      var s = ss.getSheetByName("Practical_Assesment");
      return createJsonResponse({ status: "success", data: s ? s.getDataRange().getValues() : [] });
    }

    if (action === "getHasilPractical" || action === "getHasilPracticalAssesment" || action === "getHasilPracticalAssessment") {
      var s = ss.getSheetByName("Hasil_Practical_Assesment");
      return createJsonResponse({ status: "success", data: getSheetValuesSafe(s, [1], tz) });
    }

    if (action === "getGradingSystem") {
      var s = ss.getSheetByName("Grading_System");
      return createJsonResponse({ status: "success", data: s ? s.getDataRange().getValues() : [] });
    }

    // Endpoint Laporan per NIP / ID Peserta
    if (action === "getReport") {
      var targetId = String((e && e.parameter && e.parameter.id) || "").trim().toLowerCase();
      if (!targetId) {
        return createJsonResponse({ status: "error", message: "Parameter id (NIP) wajib diisi." });
      }

      var sPeserta = ss.getSheetByName("List_Peserta");
      var pValues = sPeserta ? sPeserta.getDataRange().getValues() : [];
      var matchedPeserta = null;
      for (var i = 1; i < pValues.length; i++) {
        var row = pValues[i];
        var nip = String(row[1] || "").trim().toLowerCase();
        var nama = String(row[2] || "").trim().toLowerCase();
        if (nip === targetId || nama === targetId) {
          matchedPeserta = row;
          break;
        }
      }

      if (!matchedPeserta) {
        return createJsonResponse({ status: "notfound", message: "Peserta dengan NIP " + targetId + " belum terdaftar." });
      }

      // Ambil data Hasil per NIP
      var sHasil = ss.getSheetByName("Hasil");
      var hValues = getSheetValuesSafe(sHasil, [1], tz);
      var hasilList = [];
      for (var j = 1; j < hValues.length; j++) {
        var hRow = hValues[j];
        if (String(hRow[2] || "").trim().toLowerCase() === String(matchedPeserta[1]).toLowerCase()) {
          hasilList.push(hRow);
        }
      }

      // Ambil data Draft_Asesmen per NIP
      var sDraft = ss.getSheetByName("Draft_Asesmen");
      var dValues = sDraft ? sDraft.getDataRange().getValues() : [];
      var draftsList = [];
      for (var k = 1; k < dValues.length; k++) {
        var dRow = dValues[k];
        if (String(dRow[0] || "").trim().toLowerCase() === String(matchedPeserta[1]).toLowerCase()) {
          draftsList.push(dRow);
        }
      }

      // Ambil data Riwayat Presensi_Harian per NIP
      var sPresensiHarian = ss.getSheetByName("Presensi_Harian");
      var phValues = getSheetValuesSafe(sPresensiHarian, [1], tz);
      var presensiHarianList = [];
      for (var m = 1; m < phValues.length; m++) {
        var phRow = phValues[m];
        if (String(phRow[2] || "").trim().toLowerCase() === String(matchedPeserta[1]).toLowerCase()) {
          presensiHarianList.push(phRow);
        }
      }

      // Ambil data Hasil_Practical_Assesment per NIP
      var sHasilP = ss.getSheetByName("Hasil_Practical_Assesment");
      var hpValues = getSheetValuesSafe(sHasilP, [1], tz);
      var hasilPracticalList = [];
      for (var hp = 1; hp < hpValues.length; hp++) {
        var hpRow = hpValues[hp];
        if (String(hpRow[2] || "").trim().toLowerCase() === String(matchedPeserta[1]).toLowerCase()) {
          hasilPracticalList.push(hpRow);
        }
      }

      // Ambil data Grading_System (opsional untuk rekomendasi grade di laporan)
      var sGradingR = ss.getSheetByName("Grading_System");
      var gradingRows = sGradingR ? sGradingR.getDataRange().getValues() : [];

      return createJsonResponse({
        status: "success",
        data: {
          peserta: matchedPeserta,
          hasil: hasilList,
          drafts: draftsList,
          presensiHarian: presensiHarianList,
          hasilPractical: hasilPracticalList,
          gradingSystem: gradingRows
        }
      });
    }

    return createJsonResponse({ status: "ok", message: "Endpoint MECAS Aktif", timestamp: new Date() });
  } catch (err) {
    return createJsonResponse({ status: "error", error: err.toString() });
  }
}

/**
 * 3. ENDPOINT POST - TULIS DATA TANPA AUTENTIKASI
 * Menerima request tulis (Presensi, Hasil Asesmen per NIP, Draf) secara langsung
 * tanpa mewajibkan session token atau Google login.
 */
function doPost(e) {
  var lock = null;
  var hasLock = false;
  try {
    var contents = {};
    if (e && e.postData && e.postData.contents) {
      try {
        contents = JSON.parse(e.postData.contents);
      } catch (ex) {
        contents = e.parameter || {};
      }
    } else if (e && e.parameter) {
      contents = e.parameter;
    }

    var action = contents.action || (contents.data && contents.data.action);
    var data = contents.data || contents;

    // Kunci konkurensi untuk seluruh aksi tulis agar request bersamaan tidak saling timpa / gagal
    if (action && action !== "login") {
      lock = LockService.getScriptLock();
      hasLock = lock.tryLock(20000);
      if (!hasLock) {
        return createJsonResponse({
          status: "error",
          retryable: true,
          message: "Server sedang sibuk memproses kiriman lain. Sistem akan mencoba ulang otomatis."
        });
      }
    }

    var ss = getSpreadsheet();
    var tz = getSpreadsheetTimeZoneSafe(ss);

    // =========================================================================
    // A. SUBMIT PRESENSI PESERTA (Master List_Peserta & Log Presensi_Harian)
    // =========================================================================
    if (action === "submitPeserta") {
      var nipStr = String(data.nip || "").trim();
      var namaStr = String(data.nama || "").trim();
      var posisiStr = String(data.posisi || data.jabatan || "").trim();
      var sectionStr = String(data.section || "").trim();
      var deptStr = "Engineering"; // static Engineering
      var rawTempat = data.tempatAssesment || data.tempat || data.ruang || "Workshop Pioneer";
      var tempat = (rawTempat === "Workshop Bay A") ? "Workshop Pioneer" : rawTempat;
      var waktu = data.waktu || Utilities.formatDate(new Date(), "Asia/Jakarta", "HH:mm:ss");
      var tanggalStr = String(data.tanggal || Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd")).trim();
      var trainerStr = String(data.trainer || data.namaTrainer || data.trainerNama || "Instructor").trim();
      var kodeSesi = String(data.kodeSesi || data.kodeAbsensi || "").trim();
      var status = data.status || "Siap Uji";

      // 1. UPDATE / APPEND KE TAB MASTER "List_Peserta" (1 Baris per NIP untuk daftar antrean asesmen)
      var s = ss.getSheetByName("List_Peserta") || ss.insertSheet("List_Peserta");
      if (s.getLastRow() === 0) {
        s.appendRow(["No", "NIP", "Nama", "Posisi", "Departemen", "Waktu_Presensi", "Tempat_Assesment", "Status_Uji", "Timestamp", "Sesi_Ujian", "Section"]);
        s.getRange(1, 1, 1, 11).setFontWeight("bold").setBackground("#dce9ff");
      } else if (s.getLastColumn() < 11 || !s.getRange(1, 11).getValue()) {
        s.getRange(1, 11).setValue("Section").setFontWeight("bold").setBackground("#dce9ff");
      }

      var existingRowIndex = -1;
      var lastRow = s.getLastRow();
      if (lastRow > 1) {
        var pData = s.getRange(2, 2, lastRow - 1, 2).getValues(); // Kolom B (NIP) & C (Nama)
        for (var p = 0; p < pData.length; p++) {
          var rowNip = String(pData[p][0] || "").trim();
          var rowNama = String(pData[p][1] || "").trim().toLowerCase();
          
          // Match jika NIP sama ATAU Nama sama (update profil/status terakhir peserta)
          // Prioritas NIP; cocokkan nama HANYA bila NIP kosong (mencegah dua peserta se-nama tertimpa)
          if ((nipStr && rowNip === nipStr) || (!nipStr && namaStr && rowNama === namaStr.toLowerCase())) {
            existingRowIndex = p + 2;
            break;
          }
        }
      }

      if (existingRowIndex > 0) {
        // Update baris presensi peserta yang sudah ada di master (status terkini)
        if (data.nama) s.getRange(existingRowIndex, 3).setValue(data.nama);
        if (posisiStr) s.getRange(existingRowIndex, 4).setValue(posisiStr);
        s.getRange(existingRowIndex, 5).setValue(deptStr);
        s.getRange(existingRowIndex, 6).setValue(waktu); // Catat jam presensi hari ini
        s.getRange(existingRowIndex, 7).setValue(tempat);
        if (data.status) s.getRange(existingRowIndex, 8).setValue(status);
        s.getRange(existingRowIndex, 9).setValue(new Date());
        if (sectionStr) s.getRange(existingRowIndex, 11).setValue(sectionStr);
      } else {
        // Tambahkan baris baru jika belum terdaftar di master
        var noUrut = Math.max(1, s.getLastRow());
        s.appendRow([noUrut, nipStr, data.nama, posisiStr, deptStr, waktu, tempat, status, new Date(), "", sectionStr]);
      }

      // 2. CATAT KE TAB LOG RIWAYAT HARIAN "Presensi_Harian" (1 Baris per Tanggal per Peserta)
      var sHarian = ss.getSheetByName("Presensi_Harian") || ss.insertSheet("Presensi_Harian");
      if (sHarian.getLastRow() === 0) {
        sHarian.appendRow(["ID_Presensi", "Tanggal", "NIP", "Nama", "Posisi", "Departemen", "Waktu_Presensi", "Tempat_Assesment", "Trainer", "Kode_Sesi", "Status", "Timestamp", "Section"]);
        sHarian.getRange(1, 1, 1, 13).setFontWeight("bold").setBackground("#dce9ff");
      } else if (sHarian.getLastColumn() < 13 || !sHarian.getRange(1, 13).getValue()) {
        sHarian.getRange(1, 13).setValue("Section").setFontWeight("bold").setBackground("#dce9ff");
      }

      var idPresensi = "PRS-" + tanggalStr.replace(/-/g, "") + "-" + nipStr;
      var existingHarianIndex = -1;
      var lastHarianRow = sHarian.getLastRow();
      if (lastHarianRow > 1) {
        // Cek baris Kolom B (Tanggal) & Kolom C (NIP)
        var hData = sHarian.getRange(2, 2, lastHarianRow - 1, 2).getValues();
        for (var h = 0; h < hData.length; h++) {
          var tglVal = hData[h][0];
          var hTgl = "";
          if (tglVal instanceof Date) {
            hTgl = Utilities.formatDate(tglVal, "Asia/Jakarta", "yyyy-MM-dd");
          } else {
            hTgl = String(tglVal || "").trim().slice(0, 10);
          }
          var hNip = String(hData[h][1] || "").trim();
          if (hNip === nipStr && hTgl === tanggalStr) {
            existingHarianIndex = h + 2;
            break;
          }
        }
      }

      var rowHarian = [
        idPresensi,
        tanggalStr,
        nipStr,
        data.nama,
        posisiStr,
        deptStr,
        waktu,
        tempat,
        trainerStr,
        kodeSesi,
        "Hadir",
        new Date(),
        sectionStr
      ];

      if (existingHarianIndex > 0) {
        // Jika sudah absen di tanggal yang sama hari ini, perbarui baris hari ini
        sHarian.getRange(existingHarianIndex, 1, 1, 13).setValues([rowHarian]);
      } else {
        // Jika absen di hari baru (Day 2, Day 3, dst.), TAMBAHKAN baris baru
        sHarian.appendRow(rowHarian);
      }

      return createJsonResponse({
        status: "success",
        message: "Presensi harian berhasil dicatat untuk " + data.nama + " (Tanggal: " + tanggalStr + ")",
        nip: nipStr,
        idPresensi: idPresensi,
        tanggal: tanggalStr
      });
    }

    // =========================================================================
    // B. SUBMIT HASIL ASESMEN (SETIAP ASSESMENT BARU TERSIMPAN SEBAGAI RIWAYAT BARU)
    // =========================================================================
    if (action === "submitHasil") {
      var sHasil = ss.getSheetByName("Hasil") || ss.insertSheet("Hasil");
      if (sHasil.getLastRow() === 0) {
        sHasil.appendRow(["ID_Asesmen", "Tanggal", "NIP_Peserta", "Nama_Peserta", "Posisi", "Departemen", "Trainer_ID", "Nama_Trainer", "Skor_Akhir", "Status_Kelulusan", "Rekomendasi", "Catatan_Eksekutif", "Timestamp", "Nama_Assesment", "Section", "Keterangan_Sesi"]);
        sHasil.getRange(1, 1, 1, 16).setFontWeight("bold").setBackground("#dce9ff");
      }

      var nipPeserta = String(data.nip || "").trim();
      var remidiStr = String(data.sesiAsesmen || data.remidiKe || data.keteranganRemidi || "").trim();
      var idAsesmen = String(data.idAsesmen || ("ASM-" + nipPeserta + "-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd-HHmmss"))).trim();
      var tanggal = data.tanggal || Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd");
      var namaAssesment = data.assesment || "Assesment - 1";
      var sectionStr = String(data.section || "").trim();

      // Hanya update jika ID_Asesmen persis sama; assesment baru dengan ID baru selalu di-append agar histori lama tetap tersimpan
      var hRowIndex = -1;
      var hLastRow = sHasil.getLastRow();
      if (hLastRow > 1) {
        var hIds = sHasil.getRange(2, 1, hLastRow - 1, 1).getValues();
        for (var h = 0; h < hIds.length; h++) {
          var rowId = String(hIds[h][0] || "").trim();
          if (rowId && rowId === idAsesmen) {
            hRowIndex = h + 2;
            break;
          }
        }
      }

      var rowValues = [
        idAsesmen,
        tanggal,
        nipPeserta,
        data.nama,
        data.posisi || data.jabatan || "",
        "Engineering",
        data.trainerId || "TRN-01",
        data.trainerNama || "Instructor",
        data.skorAkhir,
        data.statusKelulusan,
        data.rekomendasi,
        data.catatan || "",
        new Date(),
        namaAssesment,
        sectionStr,
        remidiStr
      ];

      if (sHasil.getLastColumn() < 16 || !sHasil.getRange(1, 16).getValue()) {
        sHasil.getRange(1, 16).setValue("Keterangan_Sesi").setFontWeight("bold").setBackground("#dce9ff");
      }

      if (hRowIndex > 0) {
        // UPDATE baris hasil untuk ID_Asesmen ini saja
        sHasil.getRange(hRowIndex, 1, 1, 16).setValues([rowValues]);
      } else {
        // APPEND baris hasil baru (histori assesment sebelumnya tetap tersimpan utuh)
        sHasil.appendRow(rowValues);
      }

      // Sinkronkan status peserta di List_Peserta (Status bersih + kolom Progres terpisah)
      var isDraftFlag = (data.isDraft === true || data.isDraft === "true");
      var cakupanPct = (data.cakupanPct !== undefined) ? Number(data.cakupanPct) : ((data.progressPct !== undefined) ? Number(data.progressPct) : null);
      var isFinalFlag = !isDraftFlag && (data.statusFinal === true || data.statusFinal === "true" || data.isFinal === true || data.isFinal === "true" || (cakupanPct !== null && cakupanPct >= 100));
      var ratedN = (data.ratedCount !== undefined) ? Number(data.ratedCount) : null;
      var totalN = (data.totalCount !== undefined) ? Number(data.totalCount) : null;
      var progresStr = "";
      if (ratedN !== null && totalN !== null && totalN > 0) {
        progresStr = ratedN + "/" + totalN + " (" + Math.round((ratedN / totalN) * 100) + "%)";
      } else if (cakupanPct !== null && !isNaN(cakupanPct)) {
        progresStr = Math.round(cakupanPct) + "%";
      }

      var sFinalCol = ensureHeaderCol_(sHasil, "Status_Final");
      var sCakupanCol = ensureHeaderCol_(sHasil, "Cakupan_Pct");
      var sSesiKeCol = ensureHeaderCol_(sHasil, "Sesi_Ke");
      var sJenisCol = ensureHeaderCol_(sHasil, "Jenis_Sesi");
      var sessMeta = parseSessionMeta_(remidiStr, data.sesiKe, data.jenisSesi);
      var targetHasilRow = (hRowIndex > 0) ? hRowIndex : sHasil.getLastRow();
      sHasil.getRange(targetHasilRow, sFinalCol).setValue(isFinalFlag ? true : false);
      if (cakupanPct !== null && !isNaN(cakupanPct)) {
        sHasil.getRange(targetHasilRow, sCakupanCol).setValue(Math.round(cakupanPct * 10) / 10);
      }
      sHasil.getRange(targetHasilRow, sSesiKeCol).setValue(sessMeta.sesiKe);
      sHasil.getRange(targetHasilRow, sJenisCol).setValue(sessMeta.jenis);

      var sPesertaList = ss.getSheetByName("List_Peserta");
      if (sPesertaList && sPesertaList.getLastRow() > 1) {
        var progresCol = ensureHeaderCol_(sPesertaList, "Progres");
        var stLow = String(data.statusKelulusan || "").toLowerCase();
        var nextStatus = "Sedang Diases";
        if (isFinalFlag) {
          nextStatus = (stLow.indexOf("pembinaan") >= 0 || stLow.indexOf("belum") >= 0) ? "Perlu Pembinaan" : "Selesai";
        } else if (stLow.indexOf("pembinaan") >= 0) {
          nextStatus = "Perlu Pembinaan";
        }
        var pData2 = sPesertaList.getRange(2, 2, sPesertaList.getLastRow() - 1, 1).getValues();
        for (var p2 = 0; p2 < pData2.length; p2++) {
          if (String(pData2[p2][0]).trim() === nipPeserta) {
            sPesertaList.getRange(p2 + 2, 8).setValue(nextStatus); // Kolom H (Status_Uji bersih)
            if (progresStr) sPesertaList.getRange(p2 + 2, progresCol).setValue(progresStr);
            break;
          }
        }
      }

      return createJsonResponse({
        status: "success",
        message: "Hasil assesment berhasil disimpan: " + idAsesmen,
        nip: nipPeserta,
        idAsesmen: idAsesmen
      });
    }

    // =========================================================================
    // C. SAVE DRAFT ASESMEN (SIMPAN DRAF PROGRES SEBAGIAN)
    // =========================================================================
    if (action === "saveDraft") {
      var sDraft = ss.getSheetByName("Draft_Asesmen") || ss.insertSheet("Draft_Asesmen");
      if (sDraft.getLastRow() === 0) {
        sDraft.appendRow(["NIP", "Nama", "Assesment", "Progress_Pct", "Rated_Count", "Total_Count", "Scores_JSON", "Notes_JSON", "Trainer_ID", "Trainer_Nama", "Timestamp"]);
        sDraft.getRange(1, 1, 1, 11).setFontWeight("bold").setBackground("#dce9ff");
      }

      var dNip = String(data.nip || "").trim();
      var dAss = String(data.assesment || "Assesment - 1").trim();
      var dIdAsesmen = String(data.idAsesmen || data.id_asesmen || "").trim();
      var remidiStr = String(data.sesiAsesmen || data.remidiKe || data.keteranganRemidi || "").trim();

      var idAsesCol = ensureHeaderCol_(sDraft, "ID_Asesmen");

      // Cek baris berdasarkan ID_Asesmen terlebih dahulu (supaya tiap sesi punya Scores_JSON sendiri & tidak saling timpa).
      // Fallback ke NIP + Assesment HANYA untuk baris lama yang belum memiliki ID_Asesmen.
      var dRowIndex = -1;
      var dLastRow = sDraft.getLastRow();
      if (dLastRow > 1) {
        var dReadCols = Math.max(12, idAsesCol);
        var dKeys = sDraft.getRange(2, 1, dLastRow - 1, dReadCols).getValues();
        if (dIdAsesmen) {
          var targetIdLow = dIdAsesmen.toLowerCase();
          for (var d1 = 0; d1 < dKeys.length; d1++) {
            var rId = String(dKeys[d1][idAsesCol - 1] || "").trim().toLowerCase();
            if (rId && rId === targetIdLow) {
              dRowIndex = d1 + 2;
              break;
            }
          }
        }
        if (dRowIndex < 0) {
          for (var d2 = 0; d2 < dKeys.length; d2++) {
            var rowNip = String(dKeys[d2][0] || "").trim();
            var rowAss = String(dKeys[d2][2] || "").trim();
            var rowIdExisting = String(dKeys[d2][idAsesCol - 1] || "").trim();
            if (rowNip === dNip && rowAss === dAss && (!dIdAsesmen || !rowIdExisting)) {
              dRowIndex = d2 + 2;
              break;
            }
          }
        }
      }

      var incomingScoresStr = String(data.scoresJson || "{}").trim();
      var incomingRated = Number(data.ratedCount) || 0;
      var preservedExistingScores = false;
      var emptyScoresWarning = false;

      // Cegah bug overwrite: jangan timpa Scores_JSON yang sudah berisi dengan "{}" bila ratedCount > 0
      var isIncomingEmpty = (!incomingScoresStr || incomingScoresStr === "{}" || incomingScoresStr === "null");
      if (dRowIndex > 0 && isIncomingEmpty) {
        var existingScoresRaw = String(sDraft.getRange(dRowIndex, 7).getValue() || "{}").trim();
        if (existingScoresRaw && existingScoresRaw !== "{}" && existingScoresRaw !== "null") {
          incomingScoresStr = existingScoresRaw;
          preservedExistingScores = true;
        }
      }
      if (isIncomingEmpty && incomingRated > 0 && !preservedExistingScores) {
        emptyScoresWarning = true;
        Logger.log("WARNING saveDraft: NIP=" + dNip + " Assesment=" + dAss + " ratedCount=" + incomingRated + " tetapi scoresJson kosong!");
      }

      var draftValues = [
        dNip,
        data.nama,
        dAss,
        data.progressPct || 0,
        data.ratedCount || 0,
        data.totalCount || 0,
        incomingScoresStr || "{}",
        data.notesJson || "{}",
        data.trainerId || "",
        data.trainerNama || "",
        new Date(),
        remidiStr
      ];

      if (sDraft.getLastColumn() < 12 || !sDraft.getRange(1, 12).getValue()) {
        sDraft.getRange(1, 12).setValue("Keterangan_Sesi").setFontWeight("bold").setBackground("#dce9ff");
      }

      if (dRowIndex > 0) {
        sDraft.getRange(dRowIndex, 1, 1, 12).setValues([draftValues]);
        if (dIdAsesmen) sDraft.getRange(dRowIndex, idAsesCol).setValue(dIdAsesmen);
      } else {
        sDraft.appendRow(draftValues);
        if (dIdAsesmen) sDraft.getRange(sDraft.getLastRow(), idAsesCol).setValue(dIdAsesmen);
      }

      // Update status bersih & progres terpisah di List_Peserta
      if (data.status) {
        var sP = ss.getSheetByName("List_Peserta");
        if (sP && sP.getLastRow() > 1) {
          var pProgresCol = ensureHeaderCol_(sP, "Progres");
          var rawSt = String(data.status || "").trim();
          var cleanSt = rawSt.replace(/\s*\([^)]*\)\s*/g, "").trim() || rawSt;
          var dTot = Number(data.totalCount) || 0;
          var dProgTxt = (dTot > 0) ? (incomingRated + "/" + dTot + " (" + Math.round((incomingRated / dTot) * 100) + "%)") : (Math.round(Number(data.progressPct) || 0) + "%");
          var pNips = sP.getRange(2, 2, sP.getLastRow() - 1, 1).getValues();
          for (var pi = 0; pi < pNips.length; pi++) {
            if (String(pNips[pi][0]).trim() === dNip) {
              sP.getRange(pi + 2, 8).setValue(cleanSt);
              sP.getRange(pi + 2, pProgresCol).setValue(dProgTxt);
              break;
            }
          }
        }
      }

      return createJsonResponse({
        status: emptyScoresWarning ? "warning" : "success",
        message: emptyScoresWarning
          ? ("Draf tersimpan dengan peringatan: scoresJson kosong padahal ratedCount=" + incomingRated + " untuk NIP: " + dNip)
          : ("Draf asesmen berhasil disimpan untuk NIP: " + dNip),
        nip: dNip,
        idAsesmen: dIdAsesmen,
        preservedExistingScores: preservedExistingScores,
        emptyScoresWarning: emptyScoresWarning
      });
    }

    // =========================================================================
    // D. LOGIN TRAINER (Verifikasi Kredensial Instruktur - ID / Email / Nama)
    // =========================================================================
    if (action === "login") {
      var sT = ss.getSheetByName("Akses_Trainer");
      var tRows = sT ? sT.getDataRange().getValues() : [];
      var inId = String(data.id || "").trim().toLowerCase();
      var inEmail = String(data.email || "").trim().toLowerCase();
      var inUser = String(data.username || "").trim().toLowerCase();
      var passIn = String(data.password || "").trim();
      if (!passIn) {
        return createJsonResponse({ status: "error", message: "Password wajib diisi." });
      }

      for (var t = 1; t < tRows.length; t++) {
        var rowT = tRows[t];
        var rowId = String(rowT[0] || "").trim().toLowerCase();
        var rowNama = String(rowT[1] || "").trim().toLowerCase();
        var rowEmail = String(rowT[2] || "").trim().toLowerCase();
        var rowPass = String(rowT[3] || "").trim();

        // Cocokkan apakah salah satu input cocok dengan ID (TRN-01), Email, atau Nama di baris ini
        var matchUser = (inId && inId === rowId) ||
                        (inEmail && (inEmail === rowEmail || inEmail === rowId)) ||
                        (inUser && (inUser === rowId || inUser === rowEmail || inUser === rowNama));

        if (matchUser && verifyPassword_(passIn, rowPass)) {
          var token = "TKN-" + Utilities.getUuid();
          return createJsonResponse({
            status: "success",
            token: token,
            trainer: {
              id: rowT[0],
              nama: rowT[1],
              email: rowT[2],
              role: rowT[4] || "Instructor",
              status: rowT[5] || "Aktif"
            }
          });
        }
      }

      return createJsonResponse({ status: "error", message: "ID Trainer, Email, atau password instructor tidak cocok." });
    }

    // =========================================================================
    // E. UPDATE DATA PESERTA OLEH TRAINER (NAMA, NIP, POSISI, DEPARTEMEN)
    // =========================================================================
    if (action === "updatePeserta") {
      var sPeserta = ss.getSheetByName("List_Peserta") || ss.insertSheet("List_Peserta");
      var oldNip = String(data.oldNip || data.nip || "").trim();
      var newNip = String(data.nip || "").trim();
      var newNama = String(data.nama || "").trim();
      var newPosisi = String(data.posisi || data.jabatan || "").trim();
      var newSection = String(data.section || "").trim();
      var newDept = "Engineering";
      var rawTempat = data.tempatAssesment || data.tempat || "Workshop Pioneer";
      var newTempat = (rawTempat === "Workshop Bay A") ? "Workshop Pioneer" : rawTempat;

      var pLastRow = sPeserta.getLastRow();
      var updated = false;

      if (pLastRow > 1) {
        var rows = sPeserta.getRange(2, 2, pLastRow - 1, 2).getValues(); // Kolom B (NIP) & C (Nama)
        for (var r = 0; r < rows.length; r++) {
          var rNip = String(rows[r][0] || "").trim();
          var rNama = String(rows[r][1] || "").trim();
          if ((oldNip && rNip === oldNip) || (!oldNip && newNama && rNama.toLowerCase() === newNama.toLowerCase())) {
            var rowIdx = r + 2;
            if (newNip) sPeserta.getRange(rowIdx, 2).setValue(newNip);
            if (newNama) sPeserta.getRange(rowIdx, 3).setValue(newNama);
            if (newPosisi) sPeserta.getRange(rowIdx, 4).setValue(newPosisi);
            if (newDept) sPeserta.getRange(rowIdx, 5).setValue(newDept);
            if (newTempat) sPeserta.getRange(rowIdx, 7).setValue(newTempat);
            sPeserta.getRange(rowIdx, 9).setValue(new Date());
            if (newSection) {
              if (sPeserta.getLastColumn() < 11 || !sPeserta.getRange(1, 11).getValue()) {
                sPeserta.getRange(1, 11).setValue("Section").setFontWeight("bold").setBackground("#dce9ff");
              }
              sPeserta.getRange(rowIdx, 11).setValue(newSection);
            }
            updated = true;
            break;
          }
        }
      }

      // Jika ada di sheet Hasil, sinkronkan juga identitas peserta
      var sHasilSync = ss.getSheetByName("Hasil");
      if (sHasilSync && sHasilSync.getLastRow() > 1) {
        var hRows = sHasilSync.getRange(2, 3, sHasilSync.getLastRow() - 1, 1).getValues(); // Kolom C (NIP_Peserta)
        for (var hr = 0; hr < hRows.length; hr++) {
          if (String(hRows[hr][0]).trim() === oldNip || String(hRows[hr][0]).trim() === newNip) {
            var hIdx = hr + 2;
            if (newNip) sHasilSync.getRange(hIdx, 3).setValue(newNip);
            if (newNama) sHasilSync.getRange(hIdx, 4).setValue(newNama);
            if (newPosisi) sHasilSync.getRange(hIdx, 5).setValue(newPosisi);
            if (newDept) sHasilSync.getRange(hIdx, 6).setValue(newDept);
            if (newSection) {
              if (sHasilSync.getLastColumn() < 15 || !sHasilSync.getRange(1, 15).getValue()) {
                sHasilSync.getRange(1, 15).setValue("Section").setFontWeight("bold").setBackground("#dce9ff");
              }
              sHasilSync.getRange(hIdx, 15).setValue(newSection);
            }
            break;
          }
        }
      }

      // Jika ada di sheet Draft_Asesmen, sinkronkan juga
      var sDraftSync = ss.getSheetByName("Draft_Asesmen");
      if (sDraftSync && sDraftSync.getLastRow() > 1) {
        var dRows = sDraftSync.getRange(2, 1, sDraftSync.getLastRow() - 1, 1).getValues(); // Kolom A (NIP)
        for (var dr = 0; dr < dRows.length; dr++) {
          if (String(dRows[dr][0]).trim() === oldNip || String(dRows[dr][0]).trim() === newNip) {
            var dIdx = dr + 2;
            if (newNip) sDraftSync.getRange(dIdx, 1).setValue(newNip);
            if (newNama) sDraftSync.getRange(dIdx, 2).setValue(newNama);
            break;
          }
        }
      }

      // Jika ada di sheet Presensi_Harian, sinkronkan juga identitas peserta
      var sPhSync = ss.getSheetByName("Presensi_Harian");
      if (sPhSync && sPhSync.getLastRow() > 1) {
        var phRows = sPhSync.getRange(2, 3, sPhSync.getLastRow() - 1, 1).getValues(); // Kolom C (NIP)
        for (var phr = 0; phr < phRows.length; phr++) {
          if (String(phRows[phr][0]).trim() === oldNip || String(phRows[phr][0]).trim() === newNip) {
            var phIdx = phr + 2;
            if (newNip) sPhSync.getRange(phIdx, 3).setValue(newNip);
            if (newNama) sPhSync.getRange(phIdx, 4).setValue(newNama);
            if (newPosisi) sPhSync.getRange(phIdx, 5).setValue(newPosisi);
            if (newDept) sPhSync.getRange(phIdx, 6).setValue(newDept);
          }
        }
      }

      return createJsonResponse({
        status: "success",
        message: "Data peserta " + newNama + " (" + newNip + ") berhasil diperbarui oleh trainer.",
        updated: updated
      });
    }

    // =========================================================================
    // F. SUBMIT LOG BOOK HARIAN PESERTA (Per Unit, HM & Uraian)
    // =========================================================================
    if (action === "submitLogBook") {
      var sLog = ss.getSheetByName("Log_Book") || ss.insertSheet("Log_Book");
      if (sLog.getLastRow() === 0) {
        sLog.appendRow([
          "Id_logbook",
          "Id_peserta",
          "Nama_Peserta",
          "Lokasi",
          "date",
          "model_unit",
          "nomer_unit",
          "hm_unit",
          "uraian_logbook",
          "mater_kompetensi",
          "keterangan",
          "nama_mentor",
          "nomer_mentor",
          "Timestamp"
        ]);
        sLog.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#dce9ff");
      }

      // Kumpulkan Id_logbook yang sudah ada agar retry (outbox) bersifat idempoten & tidak menduplikasi baris
      var existingIds = {};
      var lastLogRow = sLog.getLastRow();
      if (lastLogRow > 1) {
        var existingCol = sLog.getRange(2, 1, lastLogRow - 1, 1).getValues();
        for (var exi = 0; exi < existingCol.length; exi++) {
          var exId = String(existingCol[exi][0] || "").trim();
          if (exId) existingIds[exId] = true;
        }
      }

      var commonObj = (data && data.common && typeof data.common === "object") ? data.common : data;
      var items = Array.isArray(data.units) ? data.units : [data];
      var commonIdPeserta = String(data.idPeserta || data.id_peserta || data.nip || commonObj.idPeserta || commonObj.id_peserta || commonObj.nip || "").trim();
      var commonNama = String(data.namaPeserta || data.nama_peserta || data.nama || commonObj.namaPeserta || commonObj.nama_peserta || commonObj.nama || "").trim();
      var rawLokasi = String(data.lokasi || commonObj.lokasi || "Workshop Pioneer").trim();
      var commonLokasi = (rawLokasi === "Workshop Bay A" || !rawLokasi) ? "Workshop Pioneer" : rawLokasi;
      var commonDate = normalizeDateStringForSheet(data.date || commonObj.date, tz);
      var commonMentorNama = String(data.namaMentor || data.nama_mentor || commonObj.namaMentor || commonObj.nama_mentor || "").trim();
      var commonMentorNo = String(data.nomerMentor || data.nomer_mentor || commonObj.nomerMentor || commonObj.nomer_mentor || "").trim();

      var rowsToAppend = [];
      var savedIds = [];
      var skippedIds = [];
      var rejectedFutureDates = [];
      var unregisteredPesertaIds = [];
      var nowDate = new Date();
      var todayKey = Utilities.formatDate(nowDate, tz, "yyyy-MM-dd");

      // Cek ID peserta terdaftar di List_Peserta (peringatan saja, tidak memblokir kiriman lapangan)
      var registeredNips = {};
      var sPesertaRef = ss.getSheetByName("List_Peserta");
      if (sPesertaRef && sPesertaRef.getLastRow() > 1) {
        var refNips = sPesertaRef.getRange(2, 2, sPesertaRef.getLastRow() - 1, 1).getValues();
        for (var ri = 0; ri < refNips.length; ri++) {
          var rNip = String(refNips[ri][0] || "").trim().toLowerCase();
          if (rNip) registeredNips[rNip] = true;
        }
      }

      var statusPenilaianCol = ensureHeaderCol_(sLog, "Status_Penilaian");

      for (var u = 0; u < items.length; u++) {
        var it = items[u];
        var idLogbook = String(it.idLogbook || it.Id_logbook || ("LB-" + Utilities.formatDate(nowDate, tz, "yyyyMMdd") + "-" + Utilities.getUuid().slice(0, 8).toUpperCase())).trim();
        if (existingIds[idLogbook]) {
          skippedIds.push(idLogbook);
          continue;
        }
        var idPeserta = String(it.idPeserta || it.id_peserta || commonIdPeserta).trim();
        var namaPeserta = String(it.namaPeserta || it.nama_peserta || commonNama).trim();
        var lokasi = String(it.lokasi || commonLokasi).trim();
        var dateIso = normalizeDateStringForSheet(it.date || commonDate, tz);
        if (/^\d{4}-\d{2}-\d{2}$/.test(dateIso) && dateIso > todayKey) {
          rejectedFutureDates.push(dateIso);
          continue;
        }
        if (idPeserta && Object.keys(registeredNips).length > 0 && !registeredNips[idPeserta.toLowerCase()]) {
          unregisteredPesertaIds.push(idPeserta);
        }
        var dateObj = toSheetDateObject_(dateIso, tz) || dateIso;
        var modelUnit = String(it.modelUnit || it.model_unit || "").trim();
        var nomerUnit = String(it.nomerUnit || it.nomer_unit || "").trim();
        var hmUnit = String(it.hmUnit || it.hm_unit || "").trim();
        var uraian = String(it.uraianLogbook || it.uraian_logbook || "").trim();
        var materi = String(it.materKompetensi || it.mater_kompetensi || it.materiKompetensi || "").trim();
        var keterangan = String(it.keterangan || "").trim();
        var mentorNama = String(it.namaMentor || it.nama_mentor || commonMentorNama).trim();
        var mentorNo = String(it.nomerMentor || it.nomer_mentor || commonMentorNo).trim();

        var safePhone = mentorNo ? (/^[=+\-@]/.test(mentorNo) ? "'" + mentorNo : mentorNo) : "";

        if (modelUnit || nomerUnit || uraian) {
          existingIds[idLogbook] = true;
          savedIds.push(idLogbook);
          rowsToAppend.push([
            idLogbook,
            idPeserta,
            namaPeserta,
            lokasi,
            dateObj,
            modelUnit,
            nomerUnit,
            hmUnit,
            uraian,
            materi,
            keterangan,
            mentorNama,
            safePhone,
            nowDate
          ]);
        }
      }

      if (rejectedFutureDates.length > 0 && rowsToAppend.length === 0) {
        return createJsonResponse({
          status: "error",
          message: "Tanggal log book (" + rejectedFutureDates.join(", ") + ") berada di masa depan. Batas maksimum adalah " + todayKey + "."
        });
      }

      if (rowsToAppend.length > 0) {
        var startRow = sLog.getLastRow() + 1;
        // Format kolom ID, NIP, nomor unit, dan nomor WA mentor sebagai plain text (@)
        // Kolom 5 (date) disimpan sebagai objek Date seragam dengan format yyyy-MM-dd (jam 12:00 WITA, bebas geser UTC)
        sLog.getRange(startRow, 1, rowsToAppend.length, 2).setNumberFormat("@");
        sLog.getRange(startRow, 5, rowsToAppend.length, 1).setNumberFormat("yyyy-mm-dd");
        sLog.getRange(startRow, 7, rowsToAppend.length, 1).setNumberFormat("@");
        sLog.getRange(startRow, 13, rowsToAppend.length, 1).setNumberFormat("@");
        sLog.getRange(startRow, 1, rowsToAppend.length, 14).setValues(rowsToAppend);
        var defaultStatusVals = rowsToAppend.map(function () { return ["Menunggu Penilaian"]; });
        sLog.getRange(startRow, statusPenilaianCol, rowsToAppend.length, 1).setValues(defaultStatusVals);
        SpreadsheetApp.flush();
      }

      return createJsonResponse({
        status: "success",
        message: rowsToAppend.length + " entri log book harian berhasil disimpan ke sheet Log_Book" +
          (skippedIds.length ? " (" + skippedIds.length + " sudah ada)." : ".") +
          (rejectedFutureDates.length ? " " + rejectedFutureDates.length + " entri bertanggal masa depan ditolak." : "") +
          (unregisteredPesertaIds.length ? " Peringatan: ID peserta belum terdaftar di List_Peserta (" + unregisteredPesertaIds.join(", ") + ")." : ""),
        count: rowsToAppend.length,
        savedIds: savedIds,
        skippedIds: skippedIds,
        rejectedFutureDates: rejectedFutureDates,
        unregisteredPesertaIds: unregisteredPesertaIds
      });
    }

    // =========================================================================
    // F3. LOGIN / LOGOUT MENTOR (Verifikasi ID Mentor & Password dari List_Mentor)
    // =========================================================================
    if (action === "loginMentor") {
      var inMentorId = String(data.id_mentor || data.idMentor || data.id || "").trim();
      var inMentorPass = String(data.password || "").trim();
      var regIfMissing = (data.registerIfMissing === true || data.registerIfMissing === "true");
      var inMentorNama = String(data.nama_mentor || data.namaMentor || data.nama || "").trim();
      var authRes = authenticateMentor_(ss, inMentorId, inMentorPass, {
        registerIfMissing: regIfMissing,
        namaMentor: inMentorNama,
        jabatan: String(data.jabatan || "Mentor").trim()
      });
      if (!authRes.ok) {
        return createJsonResponse({
          status: authRes.code === "MENTOR_NOT_FOUND" ? "mentor_not_found" : "error",
          code: authRes.code || "AUTH_FAILED",
          message: authRes.message
        });
      }
      var mToken = createMentorSession_(authRes.mentor);
      return createJsonResponse({
        status: "success",
        token: mToken,
        registered: Boolean(authRes.registered),
        mentor: authRes.mentor,
        message: authRes.registered
          ? ("Akun mentor baru tersimpan di List_Mentor. Selamat datang, " + authRes.mentor.nama + ".")
          : ("Login mentor berhasil. Selamat datang, " + authRes.mentor.nama + ".")
      });
    }

    if (action === "logoutMentor") {
      var tokOut = String(data.mentorToken || data.token || contents.token || "").trim();
      removeMentorSession_(tokOut);
      return createJsonResponse({ status: "success", message: "Sesi mentor berhasil ditutup." });
    }

    // =========================================================================
    // G. SUBMIT EVALUASI MENTOR (Wajib Login List_Mentor!)
    // =========================================================================
    if (action === "submitEvaluasiMentor") {
      var sEval = ss.getSheetByName("Evaluasi_Mentor") || ss.insertSheet("Evaluasi_Mentor");
      if (sEval.getLastRow() === 0) {
        sEval.appendRow([
          "id_logbook",
          "id_mentor",
          "nama_mentor",
          "nilai_kedisiplinan",
          "nilai_inisiatif",
          "nilai_pemahaman",
          "nilai_safety",
          "catatan_mentor",
          "timestamp"
        ]);
        sEval.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#dce9ff");
      }

      // 1. Verifikasi autentikasi mentor dari List_Mentor (via token sesi atau id_mentor + password)
      var mentorTokenIn = String(data.mentorToken || contents.mentorToken || contents.token || "").trim();
      var verifiedMentor = getMentorSession_(mentorTokenIn);
      if (!verifiedMentor) {
        var fbId = String(data.id_mentor || data.idMentor || "").trim();
        var fbPass = String(data.mentorPassword || data.password || "").trim();
        if (fbId && fbPass) {
          var fbAuth = authenticateMentor_(ss, fbId, fbPass);
          if (fbAuth.ok) {
            verifiedMentor = fbAuth.mentor;
          } else {
            return createJsonResponse({ status: "unauthorized_mentor", message: fbAuth.message });
          }
        }
      }
      if (!verifiedMentor) {
        return createJsonResponse({
          status: "unauthorized_mentor",
          message: "Sesi login mentor belum aktif atau telah berakhir. Silakan masuk kembali dengan ID Mentor dan password dari List_Mentor."
        });
      }

      var idLogbook = String(data.id_logbook || data.idLogbook || "").trim();
      var idMentor = verifiedMentor.id;
      var namaMentor = verifiedMentor.nama;
      var validScales = { "kurang": "Kurang", "cukup": "Cukup", "baik": "Baik", "sangat baik": "Sangat Baik" };
      var normScale = function (v) {
        var k = String(v || "Baik").trim().toLowerCase();
        return validScales[k] || "Baik";
      };
      var nilaiKedisiplinan = normScale(data.nilai_kedisiplinan || data.nilaiKedisiplinan);
      var nilaiInisiatif = normScale(data.nilai_inisiatif || data.nilaiInisiatif);
      var nilaiPemahaman = normScale(data.nilai_pemahaman || data.nilaiPemahaman);
      var nilaiSafety = normScale(data.nilai_safety || data.nilaiSafety);
      var catatanMentor = String(data.catatan_mentor || data.catatanMentor || "").trim();
      var nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");

      if (!idLogbook) {
        return createJsonResponse({ status: "error", message: "id_logbook wajib disertakan untuk evaluasi." });
      }
      var allBaik = (nilaiKedisiplinan === "Baik" && nilaiInisiatif === "Baik" && nilaiPemahaman === "Baik" && nilaiSafety === "Baik");
      if (allBaik && !catatanMentor) {
        return createJsonResponse({ status: "error", message: "Catatan mentor wajib diisi apabila seluruh aspek dinilai 'Baik'." });
      }

      // 2. Cek keberadaan id_logbook di Log_Book (tolak jika tidak ada untuk mencegah evaluasi yatim)
      var sLog = ss.getSheetByName("Log_Book");
      var logbookRowIdx = -1;
      var canonicalLogbookId = idLogbook;
      if (sLog && sLog.getLastRow() > 1) {
        var logIds = sLog.getRange(2, 1, sLog.getLastRow() - 1, 1).getValues();
        for (var lr = 0; lr < logIds.length; lr++) {
          var rowLogId = String(logIds[lr][0] || "").trim();
          if (rowLogId && rowLogId.toLowerCase() === idLogbook.toLowerCase()) {
            logbookRowIdx = lr + 2;
            canonicalLogbookId = rowLogId;
            break;
          }
        }
      }
      if (logbookRowIdx < 0) {
        return createJsonResponse({
          status: "error",
          message: "ID Log Book '" + idLogbook + "' tidak ditemukan di tab Log_Book."
        });
      }

      // 3. Cek apakah id_logbook sudah pernah dinilai (Update jika ada, hindari duplikasi)
      var rows = sEval.getDataRange().getValues();
      var updated = false;
      for (var r = 1; r < rows.length; r++) {
        if (String(rows[r][0] || "").trim().toLowerCase() === canonicalLogbookId.toLowerCase()) {
          sEval.getRange(r + 1, 1, 1, 9).setValues([[
            canonicalLogbookId,
            idMentor,
            namaMentor,
            nilaiKedisiplinan,
            nilaiInisiatif,
            nilaiPemahaman,
            nilaiSafety,
            catatanMentor,
            nowStr
          ]]);
          updated = true;
          break;
        }
      }

      if (!updated) {
        sEval.appendRow([
          canonicalLogbookId,
          idMentor,
          namaMentor,
          nilaiKedisiplinan,
          nilaiInisiatif,
          nilaiPemahaman,
          nilaiSafety,
          catatanMentor,
          nowStr
        ]);
      }

      // 4. Tulis status penilaian ke kolom Status_Penilaian TERPISAH agar kolom keterangan asli TIDAK tertimpa
      if (logbookRowIdx > 0 && sLog) {
        var spCol = ensureHeaderCol_(sLog, "Status_Penilaian");
        sLog.getRange(logbookRowIdx, spCol).setValue("Sudah Dinilai Mentor");
      }

      return createJsonResponse({
        status: "success",
        message: "Evaluasi mentor untuk Log Book " + canonicalLogbookId + " berhasil disimpan.",
        id_logbook: canonicalLogbookId,
        id_mentor: idMentor,
        nama_mentor: namaMentor,
        timestamp: nowStr,
        logbookFound: true,
        action_type: updated ? "updated" : "created"
      });
    }

    // =========================================================================
    // H. SUBMIT HASIL PRACTICAL ASSESSMENT (1 Baris per NIP & Topik Praktik)
    // =========================================================================
    if (action === "submitHasilPractical" || action === "submitHasilPracticalAssesment") {
      var sHasilP = ss.getSheetByName("Hasil_Practical_Assesment") || ss.insertSheet("Hasil_Practical_Assesment");
      if (sHasilP.getLastRow() === 0) {
        sHasilP.appendRow([
          "ID_Asesmen",
          "Tanggal",
          "NIP_Peserta",
          "Nama_Peserta",
          "Posisi",
          "Departemen",
          "Trainer_ID",
          "Nama_Trainer",
          "Skor_Akhir",
          "Status_Kelulusan",
          "Rekomendasi",
          "Catatan_Eksekutif",
          "Timestamp",
          "Judul_Topik"
        ]);
        sHasilP.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#dce9ff");
      }

      var nipPeserta = String(data.nip || "").trim();
      var judulTopik = String(data.judulTopik || data.topik || data.assesment || "Practical Assessment KIMPAK").trim();
      var idAsesmen = data.idAsesmen || ("PRC-" + nipPeserta + "-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd-HHmm"));
      var tanggal = data.tanggal || Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd");

      // Cek apakah ada record yang cocok per NIP dan Judul Topik (update jika ada)
      var hRowIndex = -1;
      var hLastRow = sHasilP.getLastRow();
      if (hLastRow > 1) {
        var hData = sHasilP.getRange(2, 1, hLastRow - 1, 14).getValues();
        for (var h = 0; h < hData.length; h++) {
          var rowNip = String(hData[h][2] || "").trim();
          var rowTopik = String(hData[h][13] || hData[h][0] || "").trim();
          if (rowNip.toLowerCase() === nipPeserta.toLowerCase() && (!judulTopik || rowTopik.toLowerCase() === judulTopik.toLowerCase())) {
            hRowIndex = h + 2;
            break;
          }
        }
      }

      var rowValues = [
        idAsesmen,
        tanggal,
        nipPeserta,
        data.nama,
        data.posisi || data.jabatan || "",
        "Engineering",
        data.trainerId || "TRN-01",
        data.trainerNama || "Instructor",
        data.skorAkhir,
        data.statusKelulusan,
        data.rekomendasi,
        data.catatan || "",
        new Date(),
        judulTopik
      ];

      if (hRowIndex > 0) {
        sHasilP.getRange(hRowIndex, 1, 1, 14).setValues([rowValues]);
      } else {
        sHasilP.appendRow(rowValues);
      }

      return createJsonResponse({
        status: "success",
        message: "Hasil practical assessment berhasil disimpan untuk " + nipPeserta + " (" + judulTopik + ")",
        nip: nipPeserta,
        idAsesmen: idAsesmen
      });
    }

    // =========================================================================
    // J. ADMIN: SIMPAN / PERBARUI TRAINER (Akses_Trainer)
    // =========================================================================
    if (action === "saveTrainer") {
      var sTrn = ss.getSheetByName("Akses_Trainer") || ss.insertSheet("Akses_Trainer");
      if (sTrn.getLastRow() === 0) {
        sTrn.appendRow(["ID_Trainer", "Nama", "Email", "Password", "Role", "Status"]);
        sTrn.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#dce9ff");
      }
      var trnId = String(data.id || data.idTrainer || data.ID_Trainer || "").trim();
      var trnNama = String(data.nama || "").trim();
      var trnEmail = String(data.email || "").trim();
      var trnPass = String(data.password || "").trim(); // kosong = pertahankan password lama (atau default untuk trainer baru)
      var trnRole = String(data.role || "Instructor").trim();
      var trnStatus = String(data.status || "Aktif").trim();

      var tLast = sTrn.getLastRow();
      var tFoundIndex = -1;
      if (tLast > 1) {
        var tRows = sTrn.getRange(2, 1, tLast - 1, 3).getValues(); // ID, Nama, Email
        for (var tr = 0; tr < tRows.length; tr++) {
          var rId = String(tRows[tr][0] || "").trim();
          var rEmail = String(tRows[tr][2] || "").trim();
          if ((trnId && rId.toLowerCase() === trnId.toLowerCase()) || (trnEmail && rEmail.toLowerCase() === trnEmail.toLowerCase())) {
            tFoundIndex = tr + 2;
            break;
          }
        }
      }

      if (!trnId) {
        trnId = "TRN-" + Utilities.formatString("%02d", Math.max(1, sTrn.getLastRow()));
      }

      if (!trnPass) {
        if (tFoundIndex > 0) {
          trnPass = String(sTrn.getRange(tFoundIndex, 4).getValue() || "");
        } else {
          return createJsonResponse({ status: "error", message: "Password wajib diisi untuk membuat trainer baru (minimal 6 karakter)." });
        }
      } else {
        if (trnPass.length < 6) {
          return createJsonResponse({ status: "error", message: "Password trainer minimal 6 karakter." });
        }
        trnPass = (trnPass.indexOf("sha256$") === 0) ? trnPass : hashPassword_(trnPass);
      }
      var rowData = [trnId, trnNama, trnEmail, trnPass, trnRole, trnStatus];
      if (tFoundIndex > 0) {
        sTrn.getRange(tFoundIndex, 1, 1, 6).setValues([rowData]);
      } else {
        sTrn.appendRow(rowData);
      }

      return createJsonResponse({
        status: "success",
        message: "Data trainer " + trnNama + " (" + trnId + ") berhasil disimpan.",
        data: { id: trnId, nama: trnNama, email: trnEmail, role: trnRole, status: trnStatus }
      });
    }

    // =========================================================================
    // K. ADMIN: HAPUS TRAINER (Akses_Trainer)
    // =========================================================================
    if (action === "deleteTrainer") {
      var sTrn = ss.getSheetByName("Akses_Trainer");
      var trnId = String(data.id || data.idTrainer || "").trim().toLowerCase();
      var trnEmail = String(data.email || "").trim().toLowerCase();
      if (!sTrn || (!trnId && !trnEmail)) {
        return createJsonResponse({ status: "error", message: "ID atau Email Trainer wajib diisi." });
      }
      var tLast = sTrn.getLastRow();
      var deleted = false;
      if (tLast > 1) {
        var tRows = sTrn.getRange(2, 1, tLast - 1, 3).getValues();
        for (var tr = tRows.length - 1; tr >= 0; tr--) {
          var rId = String(tRows[tr][0] || "").trim().toLowerCase();
          var rEmail = String(tRows[tr][2] || "").trim().toLowerCase();
          if ((trnId && rId === trnId) || (trnEmail && rEmail === trnEmail)) {
            sTrn.deleteRow(tr + 2);
            deleted = true;
            break;
          }
        }
      }
      return createJsonResponse({
        status: deleted ? "success" : "notfound",
        message: deleted ? "Trainer berhasil dihapus dari Akses_Trainer." : "Trainer tidak ditemukan."
      });
    }

    // =========================================================================
    // L. ADMIN: HAPUS PESERTA (List_Peserta & Presensi_Harian)
    // =========================================================================
    if (action === "deletePeserta") {
      var sPeserta = ss.getSheetByName("List_Peserta");
      var targetNip = String(data.nip || "").trim().toLowerCase();
      if (!sPeserta || !targetNip) {
        return createJsonResponse({ status: "error", message: "NIP Peserta wajib diisi." });
      }
      var pLast = sPeserta.getLastRow();
      var deleted = false;
      if (pLast > 1) {
        var pRows = sPeserta.getRange(2, 2, pLast - 1, 1).getValues(); // Kolom B (NIP)
        for (var pr = pRows.length - 1; pr >= 0; pr--) {
          var rNip = String(pRows[pr][0] || "").trim().toLowerCase();
          if (rNip === targetNip) {
            sPeserta.deleteRow(pr + 2);
            deleted = true;
            break;
          }
        }
      }
      return createJsonResponse({
        status: deleted ? "success" : "notfound",
        message: deleted ? "Peserta dengan NIP " + targetNip + " berhasil dihapus." : "Peserta tidak ditemukan."
      });
    }

    // =========================================================================
    // M. ADMIN: HAPUS HASIL ASESMEN (Hasil / Hasil_Practical_Assesment)
    // =========================================================================
    if (action === "deleteHasil") {
      var idAsesmen = String(data.idAsesmen || data.id || "").trim().toLowerCase();
      var targetNip = String(data.nip || data.nipPeserta || "").trim().toLowerCase();
      var jenis = String(data.jenis || "").trim().toLowerCase(); // "teori" atau "practical"

      var deletedCount = 0;

      // Hapus dari sheet Hasil (Teori)
      if (jenis !== "practical") {
        var sHasil = ss.getSheetByName("Hasil");
        if (sHasil && sHasil.getLastRow() > 1) {
          var hData = sHasil.getRange(2, 1, sHasil.getLastRow() - 1, 3).getValues(); // ID_Asesmen (col 1), NIP (col 3)
          for (var hi = hData.length - 1; hi >= 0; hi--) {
            var hId = String(hData[hi][0] || "").trim().toLowerCase();
            var hNip = String(hData[hi][2] || "").trim().toLowerCase();
            if (idAsesmen ? (hId === idAsesmen) : (targetNip && hNip === targetNip)) {
              sHasil.deleteRow(hi + 2);
              deletedCount++;
              break;
            }
          }
        }

        // Hapus juga dari sheet Draft_Asesmen bila ada
        var sDraft = ss.getSheetByName("Draft_Asesmen");
        if (sDraft && sDraft.getLastRow() > 1) {
          var dData = sDraft.getRange(2, 1, sDraft.getLastRow() - 1, 1).getValues(); // NIP (col 1)
          for (var di = dData.length - 1; di >= 0; di--) {
            var dNip = String(dData[di][0] || "").trim().toLowerCase();
            if (targetNip && dNip === targetNip) {
              sDraft.deleteRow(di + 2);
              deletedCount++;
            }
          }
        }
      }

      // Hapus dari sheet Hasil_Practical_Assesment
      if (jenis !== "teori") {
        var sHP = ss.getSheetByName("Hasil_Practical_Assesment");
        if (sHP && sHP.getLastRow() > 1) {
          var hpData = sHP.getRange(2, 1, sHP.getLastRow() - 1, 3).getValues();
          for (var hpi = hpData.length - 1; hpi >= 0; hpi--) {
            var hpId = String(hpData[hpi][0] || "").trim().toLowerCase();
            var hpNip = String(hpData[hpi][2] || "").trim().toLowerCase();
            if (idAsesmen ? (hpId === idAsesmen) : (targetNip && hpNip === targetNip)) {
              sHP.deleteRow(hpi + 2);
              deletedCount++;
              break;
            }
          }
        }
      }

      return createJsonResponse({
        status: deletedCount > 0 ? "success" : "notfound",
        message: deletedCount > 0 ? "Hasil asesmen berhasil dihapus (" + deletedCount + " baris)." : "Hasil asesmen tidak ditemukan."
      });
    }

    // =========================================================================
    // N. ADMIN: UPDATE HASIL ASESMEN (REVISI SKOR / STATUS / REKOMENDASI)
    // =========================================================================
    if (action === "updateHasil") {
      var idAsesmen = String(data.idAsesmen || data.id || "").trim();
      var targetNip = String(data.nip || data.nipPeserta || "").trim();
      var newSkor = (data.skorAkhir !== undefined) ? Number(data.skorAkhir) : null;
      var newStatus = data.statusKelulusan || data.status;
      var newRekomendasi = data.rekomendasi;
      var newCatatan = data.catatan || data.catatanEksekutif;
      var newSection = data.section;

      var updated = false;
      var sHasil = ss.getSheetByName("Hasil");
      if (sHasil && sHasil.getLastRow() > 1) {
        var hData = sHasil.getRange(2, 1, sHasil.getLastRow() - 1, 3).getValues();
        for (var h = 0; h < hData.length; h++) {
          var rowId = String(hData[h][0] || "").trim();
          var rowNip = String(hData[h][2] || "").trim();
          if ((idAsesmen && rowId === idAsesmen) || (!idAsesmen && targetNip && rowNip === targetNip)) {
            var rowIdx = h + 2;
            if (newSkor !== null && !isNaN(newSkor)) sHasil.getRange(rowIdx, 9).setValue(newSkor);
            if (newStatus) sHasil.getRange(rowIdx, 10).setValue(newStatus);
            if (newRekomendasi !== undefined) sHasil.getRange(rowIdx, 11).setValue(newRekomendasi);
            if (newCatatan !== undefined) sHasil.getRange(rowIdx, 12).setValue(newCatatan);
            if (newSection) {
              if (sHasil.getLastColumn() < 15 || !sHasil.getRange(1, 15).getValue()) {
                sHasil.getRange(1, 15).setValue("Section").setFontWeight("bold").setBackground("#dce9ff");
              }
              sHasil.getRange(rowIdx, 15).setValue(newSection);
            }
            if (data.remidiKe || data.keteranganRemidi || data.sesiAsesmen) {
              var ketCol = ensureHeaderCol_(sHasil, "Keterangan_Sesi");
              sHasil.getRange(rowIdx, ketCol).setValue(data.remidiKe || data.keteranganRemidi || data.sesiAsesmen);
            }
            if (data.statusFinal !== undefined || data.isFinal !== undefined) {
              var sfCol = ensureHeaderCol_(sHasil, "Status_Final");
              var sfVal = (data.statusFinal === true || data.statusFinal === "true" || data.isFinal === true || data.isFinal === "true");
              sHasil.getRange(rowIdx, sfCol).setValue(sfVal);
            }
            if (data.cakupanPct !== undefined) {
              var cpCol = ensureHeaderCol_(sHasil, "Cakupan_Pct");
              sHasil.getRange(rowIdx, cpCol).setValue(Number(data.cakupanPct) || 0);
            }
            if (data.sesiKe !== undefined || data.jenisSesi !== undefined) {
              var sm = parseSessionMeta_(data.sesiAsesmen || data.remidiKe || "", data.sesiKe, data.jenisSesi);
              sHasil.getRange(rowIdx, ensureHeaderCol_(sHasil, "Sesi_Ke")).setValue(sm.sesiKe);
              sHasil.getRange(rowIdx, ensureHeaderCol_(sHasil, "Jenis_Sesi")).setValue(sm.jenis);
            }
            sHasil.getRange(rowIdx, 13).setValue(new Date());
            updated = true;
            break;
          }
        }
      }

      return createJsonResponse({
        status: updated ? "success" : "notfound",
        message: updated ? "Hasil asesmen berhasil diperbarui." : "Hasil asesmen tidak ditemukan untuk diperbarui."
      });
    }

    // Aksi tidak dikenal
    return createJsonResponse({ status: "error", message: "Aksi tidak dikenali: " + action });

  } catch (err) {
    return createJsonResponse({ status: "error", message: err.toString() });
  } finally {
    if (hasLock && lock) {
      try { lock.releaseLock(); } catch (eLock) {}
    }
  }
}

/**
 * Helper JSON Response Format dengan MimeType JSON
 */
function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * =========================================================================
 * FUNGSI PEMELIHARAAN & MIGRASI (Jalankan manual sekali dari dropdown Apps Script)
 * =========================================================================
 */

/**
 * 1. Hash semua password plaintext di tab Akses_Trainer menggunakan SHA-256 + salt acak.
 *    Jalankan sekali setelah memastikan setiap mentor memiliki password unik.
 */
function migrateTrainerPasswordsToHash() {
  var ss = getSpreadsheet();
  var sTrn = ss.getSheetByName("Akses_Trainer");
  if (!sTrn || sTrn.getLastRow() <= 1) {
    Logger.log("Tab Akses_Trainer kosong / tidak ditemukan.");
    return;
  }
  var range = sTrn.getRange(2, 4, sTrn.getLastRow() - 1, 1);
  var vals = range.getValues();
  var migrated = 0;
  for (var i = 0; i < vals.length; i++) {
    var cur = String(vals[i][0] || "").trim();
    if (cur && cur.indexOf("sha256$") !== 0) {
      vals[i][0] = hashPassword_(cur);
      migrated++;
    }
  }
  range.setValues(vals);
  Logger.log("Migrasi selesai: " + migrated + " password di-hash (SHA-256 salted).");
}

/**
 * 2. Rapikan header, struktur kolom, tipe tanggal Log_Book, Status_Uji/Progres, Status_Final,
 *    serta laporkan anomali data (duplikat Grading_System, ID tidak cocok, Scores_JSON kosong).
 */
function rapikanHeaderDanStruktur() {
  var ss = getSpreadsheet();
  var tz = getSpreadsheetTimeZoneSafe(ss);
  var report = [];

  // A. Trim spasi di header semua tab utama
  var tabNames = ["Hasil", "List_Peserta", "Draft_Asesmen", "Log_Book", "Evaluasi_Mentor", "Grading_System"];
  tabNames.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastColumn() === 0) return;
    var hdrRange = sh.getRange(1, 1, 1, sh.getLastColumn());
    var hdrs = hdrRange.getValues()[0];
    var changed = 0;
    for (var c = 0; c < hdrs.length; c++) {
      var orig = String(hdrs[c] || "");
      var trimmed = orig.trim();
      if (orig !== trimmed) {
        hdrs[c] = trimmed;
        changed++;
      }
    }
    if (changed > 0) {
      hdrRange.setValues([hdrs]);
      report.push(name + ": " + changed + " header dirapikan (spasi dihapus).");
    }
  });

  // B. Tambah kolom Status_Final, Cakupan_Pct, Sesi_Ke, Jenis_Sesi di Hasil & backfill Status_Final
  var sHasil = ss.getSheetByName("Hasil");
  if (sHasil && sHasil.getLastRow() > 0) {
    var colFinal = ensureHeaderCol_(sHasil, "Status_Final");
    var colCakupan = ensureHeaderCol_(sHasil, "Cakupan_Pct");
    var colSesiKe = ensureHeaderCol_(sHasil, "Sesi_Ke");
    var colJenis = ensureHeaderCol_(sHasil, "Jenis_Sesi");
    if (sHasil.getLastRow() > 1) {
      var hMap = getHeaderIndexMap_(sHasil);
      var rowsH = sHasil.getRange(2, 1, sHasil.getLastRow() - 1, sHasil.getLastColumn()).getValues();
      var ketIdx = (hMap["keterangan_sesi"] || 16) - 1;
      var stIdx = (hMap["status_kelulusan"] || 10) - 1;
      var finalOut = [], cakOut = [], sesiOut = [], jenisOut = [];
      for (var r = 0; r < rowsH.length; r++) {
        var st = String(rowsH[r][stIdx] || "").trim();
        var mPct = st.match(/(\d+)\s*%/);
        var pctVal = rowsH[r][colCakupan - 1] !== "" ? Number(rowsH[r][colCakupan - 1]) : (mPct ? Number(mPct[1]) : "");
        var isDraftLike = st.toLowerCase().indexOf("sedang diases") >= 0 || st.indexOf("(") >= 0 && st.indexOf("butir") >= 0;
        var existingFinal = rowsH[r][colFinal - 1];
        var isFinalVal = (existingFinal === true || existingFinal === false)
          ? existingFinal
          : (!isDraftLike && (pctVal === "" || pctVal >= 100));
        var sm = parseSessionMeta_(rowsH[r][ketIdx] || "", rowsH[r][colSesiKe - 1], rowsH[r][colJenis - 1]);
        finalOut.push([isFinalVal]);
        cakOut.push([pctVal]);
        sesiOut.push([sm.sesiKe]);
        jenisOut.push([sm.jenis]);
      }
      sHasil.getRange(2, colFinal, finalOut.length, 1).setValues(finalOut);
      sHasil.getRange(2, colCakupan, cakOut.length, 1).setValues(cakOut);
      sHasil.getRange(2, colSesiKe, sesiOut.length, 1).setValues(sesiOut);
      sHasil.getRange(2, colJenis, jenisOut.length, 1).setValues(jenisOut);
      report.push("Hasil: backfill Status_Final/Cakupan_Pct/Sesi_Ke/Jenis_Sesi untuk " + rowsH.length + " baris.");
    }
  }

  // C. Pecah Status_Uji teks bebas di List_Peserta menjadi Status_Uji bersih + kolom Progres
  var sP = ss.getSheetByName("List_Peserta");
  if (sP && sP.getLastRow() > 1) {
    var colProg = ensureHeaderCol_(sP, "Progres");
    var nRows = sP.getLastRow() - 1;
    var stVals = sP.getRange(2, 8, nRows, 1).getValues();
    var prVals = sP.getRange(2, colProg, nRows, 1).getValues();
    var cleaned = 0;
    for (var pi = 0; pi < nRows; pi++) {
      var raw = String(stVals[pi][0] || "").trim();
      var mParen = raw.match(/^([^(]+)\(([^)]+)\)\s*$/);
      if (mParen) {
        stVals[pi][0] = mParen[1].trim();
        if (!String(prVals[pi][0] || "").trim()) prVals[pi][0] = mParen[2].trim();
        cleaned++;
      }
    }
    if (cleaned > 0) {
      sP.getRange(2, 8, nRows, 1).setValues(stVals);
      sP.getRange(2, colProg, nRows, 1).setValues(prVals);
      report.push("List_Peserta: " + cleaned + " baris Status_Uji dipisah ke kolom Progres.");
    }
  }

  // D. Normalisasi kolom date Log_Book ke Date seragam (yyyy-MM-dd) & pisah Status_Penilaian
  var sLog = ss.getSheetByName("Log_Book");
  if (sLog && sLog.getLastRow() > 1) {
    var spCol = ensureHeaderCol_(sLog, "Status_Penilaian");
    var lRows = sLog.getLastRow() - 1;
    var dateVals = sLog.getRange(2, 5, lRows, 1).getValues();
    var ketVals = sLog.getRange(2, 11, lRows, 1).getValues();
    var spVals = sLog.getRange(2, spCol, lRows, 1).getValues();
    var fixedDates = 0, copiedStatus = 0;
    for (var li = 0; li < lRows; li++) {
      var dv = dateVals[li][0];
      if (!(dv instanceof Date) && String(dv || "").trim()) {
        var parsed = toSheetDateObject_(dv, tz);
        if (parsed) {
          dateVals[li][0] = parsed;
          fixedDates++;
        }
      }
      var kv = String(ketVals[li][0] || "").trim();
      if (!String(spVals[li][0] || "").trim()) {
        if (kv.toLowerCase() === "sudah dinilai mentor") {
          spVals[li][0] = "Sudah Dinilai Mentor";
          copiedStatus++;
        } else {
          spVals[li][0] = "Menunggu Penilaian";
        }
      }
    }
    sLog.getRange(2, 5, lRows, 1).setValues(dateVals).setNumberFormat("yyyy-mm-dd");
    sLog.getRange(2, spCol, lRows, 1).setValues(spVals);
    report.push("Log_Book: " + fixedDates + " sel tanggal dikonversi ke Date seragam; " + copiedStatus + " status dipindah ke Status_Penilaian.");
  }

  // E. Deteksi baris ganda di Grading_System (mis. 8C No 43 & 44)
  var sGrad = ss.getSheetByName("Grading_System");
  if (sGrad && sGrad.getLastRow() > 1) {
    var gVals = sGrad.getRange(2, 1, sGrad.getLastRow() - 1, 5).getValues();
    var seenG = {};
    var dupRows = [];
    for (var gi = 0; gi < gVals.length; gi++) {
      var key = String(gVals[gi][0] || "").trim().toUpperCase() + "|" + String(gVals[gi][3] || "").trim().toLowerCase();
      if (key !== "|") {
        if (seenG[key]) dupRows.push("Baris " + (gi + 2) + " (" + gVals[gi][0] + " - " + gVals[gi][3] + ")");
        else seenG[key] = true;
      }
    }
    if (dupRows.length > 0) {
      report.push("Grading_System DUPLIKAT (hapus manual setelah dicek): " + dupRows.join("; "));
    }
  }

  // F. Pastikan Draft_Asesmen punya kolom ID_Asesmen & deteksi Scores_JSON kosong
  var sDraft = ss.getSheetByName("Draft_Asesmen");
  if (sDraft && sDraft.getLastRow() > 0) {
    ensureHeaderCol_(sDraft, "ID_Asesmen");
  }
  if (sDraft && sDraft.getLastRow() > 1) {
    var dVals = sDraft.getRange(2, 1, sDraft.getLastRow() - 1, 7).getValues();
    var broken = [];
    for (var di = 0; di < dVals.length; di++) {
      var rCnt = Number(dVals[di][4]) || 0;
      var sJson = String(dVals[di][6] || "{}").trim();
      if (rCnt > 0 && (!sJson || sJson === "{}" || sJson === "null")) {
        broken.push(String(dVals[di][0]) + " (" + dVals[di][1] + ", rated=" + rCnt + ")");
      }
    }
    if (broken.length > 0) {
      report.push("Draft_Asesmen Scores_JSON kosong (" + broken.length + "): " + broken.join("; "));
    }
  }

  Logger.log(report.join("\n"));
  return report;
}

/**
 * 3. Buat/perbarui tab Nilai_SubGrade secara otomatis (peserta x sub-grade)
 *    Menampilkan: Cakupan %, Skor rata-rata (yang dinilai), Unit Lulus (100% & semua >= 75).
 */
function buildNilaiSubGradeSheet() {
  var ss = getSpreadsheet();
  var sComp = ss.getSheetByName("Competency_Details");
  var sDraft = ss.getSheetByName("Draft_Asesmen");
  var sGrad = ss.getSheetByName("Grading_System");
  var sPeserta = ss.getSheetByName("List_Peserta");
  if (!sComp || !sDraft) {
    Logger.log("Tab Competency_Details atau Draft_Asesmen tidak ditemukan.");
    return;
  }

  var normTxt = function (v) { return String(v || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim(); };

  // Peta kompetensi (id 'c1'..'cN' sesuai urutan loader web app)
  var compRows = sComp.getDataRange().getValues();
  var comps = [];
  var curAss = "Assesment - 1", curCat = "";
  for (var i = 1; i < compRows.length; i++) {
    var row = compRows[i];
    var kode = String(row[1] || "").trim();
    var assVal = String(row[2] || "").trim();
    var catVal = String(row[3] || "").trim();
    var nama = String(row[4] || "").trim();
    if (kode.toLowerCase() === "kode" || nama.toLowerCase() === "nama_kompetensi") continue;
    if (assVal) curAss = assVal;
    if (catVal) curCat = catVal;
    if (kode || nama) {
      comps.push({ id: "c" + (comps.length + 1), modul: curAss, unit: curCat, nama: nama });
    }
  }

  // Peta unit -> sub-grade dari Grading_System (opsional)
  var unitToGrade = {};
  if (sGrad && sGrad.getLastRow() > 1) {
    var gRows = sGrad.getRange(2, 1, sGrad.getLastRow() - 1, 4).getValues();
    for (var gi = 0; gi < gRows.length; gi++) {
      var grade = String(gRows[gi][0] || "").trim().toUpperCase();
      var komp = normTxt(gRows[gi][3]);
      if (grade && komp) unitToGrade[komp] = grade;
    }
  }

  // Peta nama/posisi peserta
  var pesertaMap = {};
  if (sPeserta && sPeserta.getLastRow() > 1) {
    var pRows = sPeserta.getRange(2, 2, sPeserta.getLastRow() - 1, 3).getValues();
    for (var pi = 0; pi < pRows.length; pi++) {
      var pNip = String(pRows[pi][0] || "").trim();
      if (pNip) pesertaMap[pNip] = { nama: String(pRows[pi][1] || ""), posisi: String(pRows[pi][2] || "") };
    }
  }

  // Kelompokkan modul -> sub-grade -> unit -> items
  var byModGrade = {};
  comps.forEach(function (c) {
    var g = unitToGrade[normTxt(c.unit)] || (c.modul.toLowerCase().indexOf("trainee") >= 0 ? "7A-7F" : "8A-LAIN");
    var key = c.modul + "||" + g;
    if (!byModGrade[key]) byModGrade[key] = { modul: c.modul, subGrade: g, units: {} };
    if (!byModGrade[key].units[c.unit]) byModGrade[key].units[c.unit] = [];
    byModGrade[key].units[c.unit].push(c);
  });

  // Gabung Scores_JSON per NIP & modul dari Draft_Asesmen
  var dRows = sDraft.getDataRange().getValues();
  var byNip = {};
  for (var di = 1; di < dRows.length; di++) {
    var dNip = String(dRows[di][0] || "").trim();
    if (!dNip || dNip.toLowerCase() === "nip") continue;
    if (!byNip[dNip]) byNip[dNip] = { nama: String(dRows[di][1] || ""), modul: String(dRows[di][2] || ""), ratedCount: 0, scores: {} };
    byNip[dNip].ratedCount = Math.max(byNip[dNip].ratedCount, Number(dRows[di][4]) || 0);
    if (dRows[di][2]) byNip[dNip].modul = String(dRows[di][2] || "");
    try {
      var obj = JSON.parse(String(dRows[di][6] || "{}"));
      Object.keys(obj || {}).forEach(function (k) { byNip[dNip].scores[k] = obj[k]; });
    } catch (eJson) {}
  }

  var output = [["NIP", "Nama", "Posisi", "Modul", "Sub_Grade", "Butir_Dinilai", "Total_Butir", "Cakupan_%", "Skor_Rata_Dinilai", "Unit_Lulus", "Total_Unit", "Status_SubGrade"]];
  Object.keys(byNip).sort().forEach(function (nip) {
    var rec = byNip[nip];
    var pInfo = pesertaMap[nip] || { nama: rec.nama, posisi: "" };
    var hasScoreKeys = Object.keys(rec.scores).length > 0;
    if (!hasScoreKeys && rec.ratedCount > 0) {
      output.push([nip, pInfo.nama || rec.nama, pInfo.posisi, rec.modul, "(Scores_JSON kosong)", rec.ratedCount, "", "", "", "", "", "Data JSON Kosong"]);
      return;
    }
    Object.keys(byModGrade).sort().forEach(function (k) {
      var mg = byModGrade[k];
      if (rec.modul && normTxt(mg.modul) !== normTxt(rec.modul)) return;
      var unitNames = Object.keys(mg.units);
      var totItems = 0, ratedItems = 0, sumPts = 0, passedUnits = 0;
      unitNames.forEach(function (uName) {
        var items = mg.units[uName];
        var uRated = 0, uBelow = 0;
        items.forEach(function (it) {
          totItems++;
          var raw = rec.scores[it.id];
          if (raw !== undefined && raw !== null && raw !== "" && !isNaN(Number(raw)) && Number(raw) > 0) {
            var num = Number(raw);
            var pts = num <= 4 ? num * 25 : num;
            ratedItems++;
            uRated++;
            sumPts += pts;
            if (pts < 75) uBelow++;
          }
        });
        if (items.length > 0 && uRated === items.length && uBelow === 0) passedUnits++;
      });
      var cakPct = totItems > 0 ? Math.round((ratedItems / totItems) * 1000) / 10 : 0;
      var avgRated = ratedItems > 0 ? Math.round((sumPts / ratedItems) * 10) / 10 : "";
      var st = (ratedItems === 0) ? "Belum Dinilai"
        : (ratedItems === totItems && passedUnits === unitNames.length) ? "Lulus"
        : (ratedItems === totItems) ? "Perlu Pembinaan"
        : "Belum Lengkap";
      output.push([nip, pInfo.nama || rec.nama, pInfo.posisi, mg.modul, mg.subGrade, ratedItems, totItems, cakPct, avgRated, passedUnits, unitNames.length, st]);
    });
  });

  var sOut = ss.getSheetByName("Nilai_SubGrade") || ss.insertSheet("Nilai_SubGrade");
  sOut.clear();
  sOut.getRange(1, 1, output.length, output[0].length).setValues(output);
  sOut.getRange(1, 1, 1, output[0].length).setFontWeight("bold").setBackground("#dce9ff");
  sOut.setFrozenRows(1);
  Logger.log("Tab Nilai_SubGrade selesai diperbarui (" + (output.length - 1) + " baris).");
}

/**
 * 4. Hash semua password plaintext di tab List_Mentor menggunakan SHA-256 + salt acak.
 *    Jalankan sekali setelah seluruh mentor memiliki password unik di tab List_Mentor.
 */
function migrateMentorPasswordsToHash() {
  var ss = getSpreadsheet();
  var sMentor = getMentorSheet_(ss);
  if (!sMentor || sMentor.getLastRow() <= 1) {
    Logger.log("Tab List_Mentor kosong / tidak ditemukan.");
    return;
  }
  var col = getMentorColumnMap_(sMentor);
  var range = sMentor.getRange(2, col.pass + 1, sMentor.getLastRow() - 1, 1);
  var vals = range.getValues();
  var migrated = 0;
  for (var i = 0; i < vals.length; i++) {
    var cur = String(vals[i][0] || "").trim();
    if (cur && cur.indexOf("sha256$") !== 0) {
      vals[i][0] = hashPassword_(cur);
      migrated++;
    }
  }
  range.setValues(vals);
  Logger.log("Migrasi selesai: " + migrated + " password mentor di-hash (SHA-256 salted).");
}

/**
 * 5. Perbaiki kunci Scores_JSON lama pada baris Draft_Asesmen "Technician Trainee"
 *    yang tersimpan saat modul Technician Trainee masih di urutan c1..c182 (sebelum bergeser +157
 *    ke c158..c339 karena modul Junior Technician berada di atasnya).
 *    Aman & idempoten:
 *    - Hanya menyentuh baris Assesment = "Technician Trainee"
 *    - Hanya jika SEMUA kunci numerik berada di rentang 1..157 (tidak menyentuh Aril/Ruzali c158..c323)
 *    - Menyimpan cadangan asli ke kolom Scores_JSON_Backup sebelum menggeser kunci (+157)
 */
function fixLegacyTraineeScoreKeys() {
  var ss = getSpreadsheet();
  var sComp = ss.getSheetByName("Competency_Details");
  var sDraft = ss.getSheetByName("Draft_Asesmen");
  if (!sComp || !sDraft || sDraft.getLastRow() <= 1) {
    Logger.log("Tab Competency_Details atau Draft_Asesmen kosong / tidak ditemukan.");
    return;
  }

  // Hitung offset aktual Technician Trainee di Competency_Details saat ini
  var compRows = sComp.getDataRange().getValues();
  var curAss = "", idx = 0, traineeOffset = -1, traineeCount = 0;
  for (var i = 1; i < compRows.length; i++) {
    var kode = String(compRows[i][1] || "").trim();
    var assVal = String(compRows[i][2] || "").trim();
    var nama = String(compRows[i][4] || "").trim();
    if (kode.toLowerCase() === "kode" || nama.toLowerCase() === "nama_kompetensi") continue;
    if (assVal) curAss = assVal;
    if (kode || nama) {
      if (curAss.toLowerCase().indexOf("trainee") >= 0) {
        if (traineeOffset < 0) traineeOffset = idx;
        traineeCount++;
      }
      idx++;
    }
  }
  if (traineeOffset <= 0 || traineeCount === 0) {
    Logger.log("Offset Technician Trainee tidak valid: offset=" + traineeOffset + ", count=" + traineeCount);
    return;
  }

  var backupCol = ensureHeaderCol_(sDraft, "Scores_JSON_Backup");
  var nRows = sDraft.getLastRow() - 1;
  var data = sDraft.getRange(2, 1, nRows, Math.max(12, backupCol)).getValues();
  var fixed = [];

  for (var r = 0; r < data.length; r++) {
    var nip = String(data[r][0] || "").trim();
    var namaP = String(data[r][1] || "").trim();
    var modul = String(data[r][2] || "").trim();
    if (modul.toLowerCase().indexOf("trainee") < 0) continue;

    var rawScores = String(data[r][6] || "{}").trim();
    var rawNotes = String(data[r][7] || "{}").trim();
    var scoresObj = {}, notesObj = {};
    try { scoresObj = JSON.parse(rawScores || "{}") || {}; } catch (eS) { continue; }
    try { notesObj = JSON.parse(rawNotes || "{}") || {}; } catch (eN) { notesObj = {}; }

    var sKeys = Object.keys(scoresObj);
    if (sKeys.length === 0) continue;

    var maxNum = 0, minNum = 999999, allValidLegacy = true;
    for (var k = 0; k < sKeys.length; k++) {
      var m = sKeys[k].match(/^c(\d+)$/i);
      if (!m) { allValidLegacy = false; break; }
      var num = parseInt(m[1], 10);
      if (num < minNum) minNum = num;
      if (num > maxNum) maxNum = num;
      if (num > traineeOffset) { allValidLegacy = false; break; }
    }
    if (!allValidLegacy) continue;

    // Cadangkan nilai asli sebelum digeser (jangan timpa backup jika sudah ada)
    var existingBackup = String(data[r][backupCol - 1] || "").trim();
    if (!existingBackup) {
      sDraft.getRange(r + 2, backupCol).setValue(rawScores);
    }

    var newScores = {}, newNotes = {};
    sKeys.forEach(function (key) {
      var n = parseInt(key.replace(/\D/g, ""), 10);
      newScores["c" + (n + traineeOffset)] = scoresObj[key];
    });
    Object.keys(notesObj).forEach(function (key) {
      var mk = key.match(/^c(\d+)$/i);
      if (mk) {
        var n = parseInt(mk[1], 10);
        newNotes["c" + (n <= traineeOffset ? n + traineeOffset : n)] = notesObj[key];
      } else {
        newNotes[key] = notesObj[key];
      }
    });

    var rated = Object.keys(newScores).length;
    var pct = Math.round((rated / traineeCount) * 100);
    sDraft.getRange(r + 2, 4, 1, 5).setValues([[
      pct,
      rated,
      traineeCount,
      JSON.stringify(newScores),
      JSON.stringify(newNotes)
    ]]);
    fixed.push(nip + " " + namaP + " (c" + minNum + "..c" + maxNum + " -> c" + (minNum + traineeOffset) + "..c" + (maxNum + traineeOffset) + ", " + rated + "/" + traineeCount + ")");
  }

  Logger.log("fixLegacyTraineeScoreKeys selesai (offset +" + traineeOffset + "): " + fixed.length + " baris diperbaiki.\n" + fixed.join("\n"));
  return fixed;
}