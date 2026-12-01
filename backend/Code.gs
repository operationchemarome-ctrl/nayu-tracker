/**
 * =========================================================================
 * NAYU TRACKER — BACKEND API (Google Apps Script + Google Sheets + Drive)
 * =========================================================================
 * Cara Pakai:
 * 1. Buat Google Sheet baru di Google Drive (misal: "DB_Nayu_Tracker").
 * 2. Klik menu: Ekstensi (Extensions) -> Apps Script.
 * 3. Hapus semua kode bawaan, lalu paste seluruh kode ini dan klik Simpan.
 * 4. Ubah PIN_KELUARGA di bawah sesuai keinginan Bapak & Bunda.
 * 5. Pilih fungsi "setupDatabase" di toolbar atas -> klik Jalankan (Run).
 * 6. Klik Terapkan (Deploy) -> Deployment baru -> Aplikasi web:
 *    - Jalankan sebagai: Saya (Me)
 *    - Yang memiliki akses: Siapa saja (Anyone) -> aman karena dilindungi PIN!
 * 7. Salin URL Aplikasi Web-nya, lalu tempel di menu Pengaturan di aplikasi HP.
 */

const PIN_KELUARGA = "041125"; // Default: tanggal lahir Nayu (04-11-25). Silakan ganti!
const FOLDER_FOTO_NAME = "Nayu_Tracker_Photos";

/**
 * Jalankan fungsi ini SEKALI saja dari editor Apps Script untuk membuat
 * semua tab sheet & mengisi data awal Nayu secara otomatis.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet CONFIG
  const shConfig = getOrCreateSheet(ss, "CONFIG", ["key", "value"]);
  if (shConfig.getLastRow() <= 1) {
    shConfig.getRange(2, 1, 8, 2).setValues([
      ["child_name", "Anaku Halmahera Pangayu"],
      ["nickname", "Nayu"],
      ["dob", "2025-11-04"],
      ["gender", "P"],
      ["father", "Bapak Hasbih"],
      ["mother", "Bunda Merinda Ayu Aisyah"],
      ["profile_pic_url", ""],
      ["rm_list", JSON.stringify([
        { rs: "RSIA Puri Bunda Malang", rm: "153917", dsa: "dr. Mohammad Muchlis, Sp.A" },
        { rs: "RSIA Melati Husada Malang", rm: "198765", dsa: "dr. Centaura Nailla A.C., Sp.A" },
        { rs: "RSU Permata Bunda Malang", rm: "SKL 0009/11/2025", dsa: "dr. Agus Suhartono, Sp.OG" }
      ])]
    ]);
  }

  // 2. Sheet MEASUREMENTS
  const shMeas = getOrCreateSheet(ss, "MEASUREMENTS", ["id", "date", "age_months", "weight", "height", "head", "location", "note"]);
  if (shMeas.getLastRow() <= 1) {
    shMeas.getRange(2, 1, 2, 8).setValues([
      ["M-000", "2025-11-04", 0, 2.62, 47.0, 33.7, "Klinik", "Baseline Lahir (NCB, RSU Permata Bunda)"],
      ["M-001", "2026-11-28", 12.8, 9.1, 75.2, 45.4, "Posyandu", "Pengukuran rutin bulanan"]
    ]);
  }

  // 3. Sheet DAILY_LOGS
  getOrCreateSheet(ss, "DAILY_LOGS", ["date", "eat_status", "vit_d3", "sleep_hours", "stim_done", "calories", "notes"]);

  // 4. Sheet MEDICAL_RECORDS
  const shMed = getOrCreateSheet(ss, "MEDICAL_RECORDS", ["id", "date", "category", "title", "facility", "doctor", "summary", "detail_json"]);
  if (shMed.getLastRow() <= 1) {
    const initialMed = [
      ["MED-1", "2025-11-04", "Kelahiran", "Kelahiran Nayu (NCB Normal)", "RSU Permata Bunda", "dr. Agus Suhartono, Sp.OG", "Lahir pukul 12:05 WIB, BB 2.620 g, PB 47 cm, LK 33,7 cm, IMD (+), Vit K1 (+), HB0 (+).", JSON.stringify({
        noDoc: "0009/RM-SKL/11/2025",
        rows: [
          ["Proses Kelahiran", "Persalinan Normal (NP), Anak ke-2"],
          ["Diagnosa", "NCB (Neonatus Cukup Bulan)"],
          ["BB / PB / LK Lahir", "2.620 gram / 47 cm / 33,7 cm"],
          ["Asuhan BBL", "Segera menangis, IMD (+), Vit K1 (+), Salep Mata (+), HB0 (+)"]
        ]
      })],
      ["MED-2", "2025-12-09", "Lab", "Lab Darah Lengkap & GDS (IGD 11)", "RSIA Puri Bunda", "dr. Mohammad Muchlis, Sp.A", "Leukosit 23.530 (tinggi), Hb 11,7 g/dL, Trombosit 471.000, GDS 60 mg/dL.", JSON.stringify({
        noDoc: "PK202512090004 (02:04 WIB)",
        rows: [
          ["Haemoglobin (Hb)", "11,7 g/dL (Rujukan: 11-16)"],
          ["Leukosit (WBC)", "23.530 /mm3 (Tinggi - Leukositosis)"],
          ["Hematokrit (HCT)", "33% (Rujukan: 37-47%)"],
          ["Trombosit (PLT)", "471.000 /mm3"],
          ["Hitung Jenis", "Eo 3 / Bas 0 / Neut 40 / Lymp 48 / Mo 9"],
          ["Gula Darah Sewaktu", "60 mg/dL"]
        ]
      })],
      ["MED-3", "2025-12-09", "Radiologi", "X-Ray Thorax AP (NICU 4)", "RSIA Puri Bunda", "dr. Siswidiyati, Sp.Rad", "Tampak infiltrat kedua lapang paru, corakan bronchovaskular kasar. Kesimpulan: Pneumonia.", JSON.stringify({
        noDoc: "2025/12/09/000124 (07:51 WIB)",
        rows: [
          ["Cor", "Bentuk & ukuran normal"],
          ["Pulmo", "Infiltrat pada kedua lapang paru, corakan bronchovaskular kasar"],
          ["Sinus / Diafragma / Skeletal", "Normal"],
          ["Kesimpulan", "Pneumonia"]
        ]
      })],
      ["MED-4", "2025-12-15", "Lab", "Lab Evaluasi NICU 4", "RSIA Puri Bunda", "dr. Mohammad Muchlis, Sp.A", "Leukosit turun ke 15.180, Hb 12,2 g/dL, Trombosit 336.000, GDS 89 mg/dL.", JSON.stringify({
        noDoc: "PK202512150060 (22:45 WIB)",
        rows: [
          ["Haemoglobin (Hb)", "12,2 g/dL"],
          ["Leukosit (WBC)", "15.180 /mm3 (Membaik dari 23.530)"],
          ["Trombosit (PLT)", "336.000 /mm3"],
          ["Hitung Jenis", "Eo 12 / Bas 0 / Neut 19 / Lymp 53 / Mo 16"],
          ["Gula Darah Sewaktu", "89 mg/dL"]
        ]
      })],
      ["MED-5", "2025-12-16", "Radiologi", "X-Ray Thorax AP Evaluasi (NICU 4)", "RSIA Puri Bunda", "dr. Siswidiyati, Sp.Rad", "Pneumonia — infiltrat sedikit bertambah dibanding foto 09 Des 2025.", JSON.stringify({
        noDoc: "2025/12/09/000124 (12:15 WIB)",
        rows: [
          ["Cor / Sinus / Diafragma", "Normal"],
          ["Pulmo", "Infiltrat kedua lapang paru, corakan bronchovaskular kasar"],
          ["Kesimpulan", "Pneumonia - infiltrat sedikit bertambah"]
        ]
      })],
      ["MED-6", "2025-12-21", "Lab", "Lab Evaluasi ICU 4 (Membaik)", "RSIA Puri Bunda", "dr. Mohammad Muchlis, Sp.A", "Leukosit turun lagi ke 13.190, Hb 12,0 g/dL, Trombosit 386.000.", JSON.stringify({
        noDoc: "PK202512210029 (22:03 WIB)",
        rows: [
          ["Haemoglobin (Hb)", "12,0 g/dL"],
          ["Leukosit (WBC)", "13.190 /mm3 (Terus membaik mendekati normal)"],
          ["Hematokrit", "36%"],
          ["Trombosit", "386.000 /mm3"],
          ["Hitung Jenis", "Eo 11 / Bas 0 / Neut 31 / Lymp 41 / Mo 17"]
        ]
      })],
      ["MED-7", "2026-01-10", "Vaksin/Poli", "Vaksin Hexaxim + Rotarix (Usia 2 Bln)", "RSIA Puri Bunda", "dr. Mohammad Muchlis, Sp.A", "Poli Anak — Hexaxim + Rotarix. Total Rp 1.670.000.", JSON.stringify({
        noDoc: "2026/01/10/RJ0131",
        rows: [
          ["Hexaxim", "Rp 1.000.000"],
          ["Rotarix", "Rp 500.000"],
          ["Konsultasi + Jasa + Admin", "Rp 170.000"],
          ["Total", "Rp 1.670.000"]
        ]
      })],
      ["MED-8", "2026-02-13", "Vaksin/Poli", "Vaksin Prevenar 20 + Vitamin (Usia 3 Bln)", "RSIA Puri Bunda", "dr. Mohammad Muchlis, Sp.A", "Prevenar 20 (PCV20) + Teorol Drop (Vit D3) + Zamel Drop. Total Rp 1.465.800.", JSON.stringify({
        noDoc: "2026/02/13/RJ0101",
        rows: [
          ["Prevenar 20", "Rp 1.100.000"],
          ["Teorol Drop (Vit D3)", "Rp 140.500"],
          ["Zamel Drop", "Rp 55.300"],
          ["Konsultasi + Jasa + Admin", "Rp 170.000"],
          ["Total", "Rp 1.465.800"]
        ]
      })],
      ["MED-9", "2026-03-12", "Vaksin/Poli", "Vaksin Hexaxim Dosis 2 (Usia 4 Bln)", "RSIA Melati Husada", "dr. Centaura Nailla A.C., Sp.A", "Poliklinik Anak Pagi — Hexaxim. Total Rp 1.103.000.", JSON.stringify({
        noDoc: "2026/03/12/RJ0023",
        rows: [
          ["Hexaxim", "Rp 953.000"],
          ["Jasa Periksa + Admin", "Rp 150.000"],
          ["Total", "Rp 1.103.000"]
        ]
      })]
    ];
    shMed.getRange(2, 1, initialMed.length, 8).setValues(initialMed);
  }

  // 5. Sheet VACCINES
  const shVac = getOrCreateSheet(ss, "VACCINES", ["id", "name", "status", "date", "notes"]);
  if (shVac.getLastRow() <= 1) {
    const vacRows = [
      ["V1", "Hepatitis B", "done", "2025-11-04", "HB0 + Hexaxim"],
      ["V2", "BCG", "done", "2025-12-01", "Selesai"],
      ["V3", "DPT 1", "done", "2026-01-10", "Hexaxim"],
      ["V4", "Rotavirus", "done", "2026-01-10", "Rotarix"],
      ["V5", "PCV 1", "done", "2026-02-13", "Prevenar 20"],
      ["V6", "DPT 2", "done", "2026-03-12", "Hexaxim"],
      ["V7", "PCV 2", "done", "2026-04-15", "Selesai"],
      ["V8", "DPT 3", "done", "2026-05-15", "Selesai"],
      ["V9", "PCV 3", "done", "2026-06-15", "Selesai"],
      ["V10", "Influenza 1", "done", "2026-07-15", "Selesai"],
      ["V11", "Influenza 2", "done", "2026-08-15", "Selesai"],
      ["V12", "MR (Campak-Rubella)", "done", "2026-08-20", "Usia 9 bulan"],
      ["V13", "JE (Japanese Encephalitis)", "done", "2026-09-20", "Usia 10 bulan"],
      ["V14", "PCV Booster", "done", "2026-11-15", "Usia 12 bulan"],
      ["V15", "Varicella (Cacar Air)", "next", "2027-01-10", "Jadwal bulan depan"],
      ["V16", "Hepatitis A (Dosis 1)", "next", "2027-01-10", "Jadwal bulan depan"],
      ["V17", "Vitamin A Kapsul Merah", "upcoming", "2027-02-01", "Program Feb & Ags (200.000 SI)"],
      ["V18", "DPT Booster + MMR", "upcoming", "2027-05-04", "Jadwal usia 18 bulan"]
    ];
    shVac.getRange(2, 1, vacRows.length, 5).setValues(vacRows);
  }

  // 6. Sheet MILESTONES
  const shMs = getOrCreateSheet(ss, "MILESTONES", ["id", "band", "domain", "title", "status", "date"]);
  if (shMs.getLastRow() <= 1) {
    const msRows = [
      ["MS1", "12-17 bln", "Gerak Kasar", "Berjalan stabil tanpa jatuh / terhuyung", "yes", "2026-11-12"],
      ["MS2", "12-17 bln", "Gerak Kasar", "Membungkuk memungut mainan lalu berdiri lagi", "yes", "2026-11-18"],
      ["MS3", "12-17 bln", "Gerak Halus", "Menyusun menara 2 kubus", "yes", "2026-11-22"],
      ["MS4", "12-17 bln", "Gerak Halus", "Memegang krayon & mencoret-coret kertas", "not_yet", ""],
      ["MS5", "12-17 bln", "Bicara & Bahasa", "Memanggil Bapak / Bunda dengan tepat", "yes", "2026-11-05"],
      ["MS6", "12-17 bln", "Bicara & Bahasa", "Menyebut 1-6 kata bermakna & merespons perintah sederhana", "yes", "2026-11-25"],
      ["MS7", "12-17 bln", "Sosial & Kemandirian", "Menunjuk benda yang diinginkan tanpa merengek", "yes", "2026-11-19"],
      ["MS8", "12-17 bln", "Sosial & Kemandirian", "Bertepuk tangan & melambaikan tangan (dadah)", "yes", "2026-11-08"]
    ];
    shMs.getRange(2, 1, msRows.length, 6).setValues(msRows);
  }

  // 7. Sheet PHOTOS
  getOrCreateSheet(ss, "PHOTOS", ["month", "file_id", "url", "caption", "updated_at"]);

  // 8. Sheet GRILL_LOGS
  getOrCreateSheet(ss, "GRILL_LOGS", ["timestamp", "theme", "answers_json", "recommendations_json"]);

  // Buat folder Google Drive untuk foto
  getOrCreatePhotoFolder();

  Logger.log("Setup Database Nayu Tracker BERHASIL!");
}

function getOrCreateSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#E8F2FC");
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreatePhotoFolder() {
  const folders = DriveApp.getFoldersByName(FOLDER_FOTO_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(FOLDER_FOTO_NAME);
}

function sheetToObjects(sh) {
  if (!sh || sh.getLastRow() <= 1) return [];
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      let val = row[i];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      obj[h] = val;
    });
    return obj;
  });
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const pin = e.parameter.pin || "";
    if (pin !== PIN_KELUARGA) {
      return jsonResponse({ ok: false, error: "PIN salah atau tidak valid." });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configRows = sheetToObjects(ss.getSheetByName("CONFIG"));
    const config = {};
    configRows.forEach(r => config[r.key] = r.value);

    return jsonResponse({
      ok: true,
      config: config,
      measurements: sheetToObjects(ss.getSheetByName("MEASUREMENTS")),
      dailyLogs: sheetToObjects(ss.getSheetByName("DAILY_LOGS")),
      medicalRecords: sheetToObjects(ss.getSheetByName("MEDICAL_RECORDS")),
      vaccines: sheetToObjects(ss.getSheetByName("VACCINES")),
      milestones: sheetToObjects(ss.getSheetByName("MILESTONES")),
      photos: sheetToObjects(ss.getSheetByName("PHOTOS"))
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.toString() });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    if (payload.pin !== PIN_KELUARGA) {
      return jsonResponse({ ok: false, error: "PIN salah." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = payload.action;

    if (action === "addMeasurement") {
      const sh = ss.getSheetByName("MEASUREMENTS");
      const id = "M-" + Date.now();
      sh.appendRow([id, payload.date, payload.age_months, payload.weight, payload.height, payload.head, payload.location, payload.note || ""]);
      return jsonResponse({ ok: true, id: id });
    }

    if (action === "addMedicalRecord") {
      const sh = ss.getSheetByName("MEDICAL_RECORDS");
      const id = "MED-" + Date.now();
      sh.appendRow([id, payload.date, payload.category, payload.title, payload.facility, payload.doctor, payload.summary, JSON.stringify(payload.detail || {})]);
      return jsonResponse({ ok: true, id: id });
    }

    if (action === "saveDailyLog") {
      const sh = ss.getSheetByName("DAILY_LOGS");
      const rows = sh.getDataRange().getValues();
      let rowIndex = -1;
      for (let i = 1; i < rows.length; i++) {
        let d = rows[i][0];
        if (d instanceof Date) d = Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
        if (d === payload.date) { rowIndex = i + 1; break; }
      }
      const rowData = [payload.date, payload.eat_status, payload.vit_d3, payload.sleep_hours, payload.stim_done, payload.calories || 0, payload.notes || ""];
      if (rowIndex > 0) {
        sh.getRange(rowIndex, 1, 1, 7).setValues([rowData]);
      } else {
        sh.appendRow(rowData);
      }
      return jsonResponse({ ok: true });
    }

    if (action === "toggleMilestone") {
      const sh = ss.getSheetByName("MILESTONES");
      const rows = sh.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === payload.id) {
          sh.getRange(i + 1, 5, 1, 2).setValues([[payload.status, payload.date || ""]]);
          break;
        }
      }
      return jsonResponse({ ok: true });
    }

    if (action === "toggleVaccine") {
      const sh = ss.getSheetByName("VACCINES");
      const rows = sh.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === payload.id) {
          sh.getRange(i + 1, 3, 1, 2).setValues([[payload.status, payload.date || ""]]);
          break;
        }
      }
      return jsonResponse({ ok: true });
    }

    if (action === "uploadProfilePic") {
      const folder = getOrCreatePhotoFolder();
      const bytes = Utilities.base64Decode(payload.base64.split(",")[1]);
      const blob = Utilities.newBlob(bytes, "image/jpeg", "nayu_profile_" + Date.now() + ".jpg");
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const url = "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w600";

      const sh = ss.getSheetByName("CONFIG");
      const rows = sh.getDataRange().getValues();
      let found = false;
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === "profile_pic_url") {
          sh.getRange(i + 1, 2).setValue(url);
          found = true;
          break;
        }
      }
      if (!found) sh.appendRow(["profile_pic_url", url]);
      return jsonResponse({ ok: true, url: url });
    }

    if (action === "uploadMonthlyPhoto") {
      const folder = getOrCreatePhotoFolder();
      const bytes = Utilities.base64Decode(payload.base64.split(",")[1]);
      const blob = Utilities.newBlob(bytes, "image/jpeg", "nayu_bulan_" + payload.month + "_" + Date.now() + ".jpg");
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const url = "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1000";

      const sh = ss.getSheetByName("PHOTOS");
      const rows = sh.getDataRange().getValues();
      let rowIndex = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(payload.month)) { rowIndex = i + 1; break; }
      }
      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
      if (rowIndex > 0) {
        sh.getRange(rowIndex, 1, 1, 5).setValues([[payload.month, file.getId(), url, payload.caption || "", nowStr]]);
      } else {
        sh.appendRow([payload.month, file.getId(), url, payload.caption || "", nowStr]);
      }
      return jsonResponse({ ok: true, url: url, file_id: file.getId() });
    }

    if (action === "saveGrillLog") {
      const sh = ss.getSheetByName("GRILL_LOGS");
      sh.appendRow([new Date(), payload.theme, JSON.stringify(payload.answers), JSON.stringify(payload.recommendations)]);
      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: "Action tidak dikenal: " + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.toString() });
  }
}
