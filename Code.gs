/**
 * GOOGLE APPS SCRIPT - PENERIMA LKPD DIGITAL
 * Misi Detektif Jaringanku - Informatika Kelas VIII
 *
 * 1. Buat/buka Google Sheets.
 * 2. Salin ID spreadsheet ke SPREADSHEET_ID.
 * 3. Extensions > Apps Script, ganti seluruh kode dengan kode ini.
 * 4. Deploy sebagai Web App.
 */

const SPREADSHEET_ID = "GANTI_DENGAN_ID_GOOGLE_SHEET";
const SHEET_NAME = "JAWABAN_SISWA";

const HEADERS = [
  "Timestamp",
  "Nama",
  "Kelas",
  "No_Absen",
  "Tanggal",
  "Q1_Kode_Kabel",
  "Q2_Lampu_Menyala",
  "Q2_Jumlah_Lampu",
  "Q3_Jumlah_Crimping",
  "Q4_IP_Address",
  "Q5_Terkirim",
  "Q5_Diterima",
  "Q5_Hilang",
  "Q5_Waktu_Rata_Rata",
  "Q6_Nomor_Kartu",
  "Q6_Isi_Kartu",
  "Q7_Prediksi_Ping",
  "Q7_Alasan",
  "Q8_Hasil_Ping",
  "Q8_Tebakan",
  "Q9_Penyebab",
  "Q9_Penyebab_Lain",
  "Q10_Hal_Tersulit",
  "Q10_Cara_Mengatasi",
  "Jumlah_Pelanggaran",
  "Catatan_Pelanggaran",
  "Status_Pengumpulan"
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  let lockAcquired = false;

  try {
    lock.waitLock(20000);
    lockAcquired = true;

    const raw = e && e.parameter && e.parameter.payload;
    if (!raw) {
      throw new Error("Payload tidak ditemukan. Pastikan HTML mengirim parameter 'payload'.");
    }

    const data = JSON.parse(raw);
    const answers = data.answers || {};

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }

    // Buat header jika sheet masih kosong.
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, HEADERS.length)
        .setFontWeight("bold")
        .setBackground("#2374D3")
        .setFontColor("#FFFFFF")
        .setWrap(true);
    } else {
      // Cegah data masuk ke sheet yang memiliki susunan kolom berbeda.
      const existingHeaders = sheet
        .getRange(1, 1, 1, HEADERS.length)
        .getDisplayValues()[0];

      if (existingHeaders[0] !== HEADERS[0] ||
          existingHeaders[1] !== HEADERS[1] ||
          existingHeaders[5] !== HEADERS[5]) {
        throw new Error(
          'Header sheet "' + SHEET_NAME +
          '" tidak sesuai. Gunakan tab kosong bernama JAWABAN_SISWA atau sesuaikan header.'
        );
      }
    }

    const q1 = answers.q1 || {};
    const q2 = answers.q2 || {};
    const q3 = answers.q3 || {};
    const q4 = answers.q4 || {};
    const q5 = answers.q5 || {};
    const q6 = answers.q6 || {};
    const q7 = answers.q7 || {};
    const q8 = answers.q8 || {};
    const q9 = answers.q9 || {};
    const q10 = answers.q10 || {};

    // Satu siswa disimpan dalam satu baris.
    const row = [
      data.waktu || new Date().toISOString(),
      data.nama || "",
      data.kelas || "",
      data.noAbsen || "",
      data.tanggal || "",
      q1.kodeLabelKabel || "",
      Array.isArray(q2.lampuMenyala) ? q2.lampuMenyala.join(", ") : "",
      q2.jumlahLampuMenyala !== undefined ? q2.jumlahLampuMenyala : "",
      q3.jumlahCrimping !== undefined ? q3.jumlahCrimping : "",
      q4.ip || "",
      q5.terkirim !== undefined ? q5.terkirim : "",
      q5.diterima !== undefined ? q5.diterima : "",
      q5.hilang !== undefined ? q5.hilang : "",
      q5.waktuRataRataMs !== undefined ? q5.waktuRataRataMs : "",
      q6.nomorKartu || "",
      q6.isiKartu || "",
      q7.prediksiPing || "",
      q7.alasan || "",
      q8.hasilPing || "",
      q8.tebakan || "",
      Array.isArray(q9.penyebab) ? q9.penyebab.join(", ") : "",
      q9.penyebabLain || "",
      q10.halTersulit || "",
      q10.caraMengatasi || "",
      Number(data.jumlahPelanggaran || 0),
      JSON.stringify(data.catatanPelanggaran || []),
      data.statusPengumpulan || "Dikirim siswa"
    ];

    sheet.appendRow(row);

    return jsonResponse({
      ok: true,
      message: "Jawaban berhasil disimpan.",
      row: sheet.getLastRow()
    });

  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });

  } finally {
    if (lockAcquired) {
      lock.releaseLock();
    }
  }
}

function doGet() {
  return jsonResponse({
    ok: true,
    message: "Web App penerima LKPD Misi Detektif Jaringanku aktif."
  });
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
