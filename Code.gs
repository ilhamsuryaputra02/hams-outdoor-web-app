
// ==========================================
// HAMS OUTDOOR - BACKEND
// ==========================================

// Daftar barang outdoor
const DAFTAR_BARANG = [
  "Tenda",
  "Carrier",
  "Sleeping Bag",
  "Kompor Portable",
  "Matras Outdoor",
  "Senter",
  "Cangkir Kopi",
  "Tracking Pole",
  "Sepatu Hiking",
  "Headlamp",
  "Flysheet",
  "Nesting"
];

const NAMA_SHEET = "Pesanan";

// Menampilkan halaman utama
function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("Hams Outdoor - Formulir Penyewaan")
    .addMetaTag(
      "viewport",
      "width=device-width, initial-scale=1"
    );
}

// Memanggil file HTML lain
function include(filename) {
  return HtmlService
    .createHtmlOutputFromFile(filename)
    .getContent();
}

// Mengambil atau membuat sheet Pesanan
function getSheetPesanan() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error("Spreadsheet tidak ditemukan.");
  }

  let sheet = ss.getSheetByName(NAMA_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(NAMA_SHEET);
  }

  // Membuat header jika sheet kosong
  if (sheet.getLastRow() === 0) {

    sheet.appendRow([
      "Waktu Pesanan",
      "Nama Lengkap",
      "Nomor WhatsApp",
      "Barang Outdoor",
      "Jumlah",
      "Tanggal Mulai",
      "Tanggal Selesai"
    ]);

    sheet.getRange(1, 1, 1, 7)
      .setFontWeight("bold");

  }

  return sheet;
}

// Validasi format tanggal
function tanggalValid(tanggal) {

  if (
    typeof tanggal !== "string" ||
    !/^\d{4}-\d{2}-\d{2}$/.test(tanggal)
  ) {
    return false;
  }

  const date = new Date(tanggal + "T00:00:00Z");

  return !isNaN(date.getTime()) &&
    date.toISOString().slice(0, 10) === tanggal;
}


// ==========================================
// MENYIMPAN PESANAN
// ==========================================

function simpanPesanan(data) {

  try {

    if (!data || typeof data !== "object") {
      throw new Error("Data formulir tidak ditemukan.");
    }

    // Mengambil data formulir
    const nama = String(data.nama || "").trim();

    const telepon = String(data.telepon || "").trim();

    const barang = String(data.barang || "").trim();

    const jumlahText = String(data.jumlah || "").trim();

    const mulai = String(data.mulai || "").trim();

    const selesai = String(data.selesai || "").trim();


    // ======================================
    // VALIDASI SERVER
    // ======================================

    // Validasi nama
    if (nama.length < 3 || nama.length > 100) {
      throw new Error(
        "Nama harus terdiri dari 3-100 karakter."
      );
    }

    // Validasi nomor WhatsApp
    if (!/^[0-9]{10,13}$/.test(telepon)) {
      throw new Error(
        "Nomor WhatsApp harus terdiri dari 10-13 digit angka."
      );
    }

    // Validasi barang
    if (!DAFTAR_BARANG.includes(barang)) {
      throw new Error(
        "Silakan pilih barang yang tersedia."
      );
    }

    // Validasi jumlah
    if (!/^\d+$/.test(jumlahText)) {
      throw new Error(
        "Jumlah barang harus berupa bilangan bulat."
      );
    }

    const jumlah = Number(jumlahText);

    if (
      !Number.isInteger(jumlah) ||
      jumlah < 1 ||
      jumlah > 50
    ) {
      throw new Error(
        "Jumlah barang harus antara 1-50."
      );
    }

    // Validasi tanggal
    if (
      !tanggalValid(mulai) ||
      !tanggalValid(selesai)
    ) {
      throw new Error(
        "Format tanggal tidak valid."
      );
    }

    // Mengambil tanggal hari ini
    const timezone = Session.getScriptTimeZone();

    const hariIni = Utilities.formatDate(
      new Date(),
      timezone,
      "yyyy-MM-dd"
    );

    if (mulai < hariIni) {
      throw new Error(
        "Tanggal mulai tidak boleh lampau."
      );
    }

    if (selesai < mulai) {
      throw new Error(
        "Tanggal selesai harus sama atau setelah tanggal mulai."
      );
    }


    // ======================================
    // SIMPAN KE GOOGLE SHEETS
    // ======================================

    const lock = LockService.getScriptLock();

    lock.waitLock(10000);

    try {

      const sheet = getSheetPesanan();

      const barisBaru = sheet.getLastRow() + 1;

      // Format nomor WhatsApp sebagai teks
      sheet.getRange(barisBaru, 3)
        .setNumberFormat("@");

      // Menyimpan data pesanan
      sheet.getRange(barisBaru, 1, 1, 7)
        .setValues([[
          new Date(),
          nama,
          telepon,
          barang,
          jumlah,
          mulai,
          selesai
        ]]);

    } finally {

      lock.releaseLock();

    }

    return {
      success: true,
      message: "Permintaan penyewaan berhasil dikirim!"
    };

  } catch (error) {

    return {
      success: false,
      message: error.message || "Terjadi kesalahan."
    };

  }

}
