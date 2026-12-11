
/**
 * SISTEM KEUANGAN & PEMBAYARAN KURSUS
 * MEDIAKOMPUTER
 */

// ID Spreadsheet dan file QRIS milik lu
const SPREADSHEET_ID = "1nR5hfrvNLeimKz-JJlSkH5mWrlLyydmmhcCBdjSboXc";
const QRIS_FILE_ID = "1VSeFxlkrtlL1C18eeG2HAqij5rf0krbj";

// Biaya pendaftaran otomatis (Rp) untuk setiap transaksi Pemasukan
const BIAYA_PENDAFTARAN = 50000;

/**
 * MENAMPILKAN HALAMAN UTAMA
 * File HTML harus bernama Index.html
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Sistem Keuangan & Pembayaran Kursus - Media Komputer")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * MENGAMBIL SPREADSHEET
 * Catatan: jika script terikat ke spreadsheet,
 * fungsi ini memakai tab yang sedang aktif.
 */
function getSheet() {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (activeSpreadsheet) {
    const sheet = activeSpreadsheet.getActiveSheet();

    if (!sheet) {
      throw new Error("Tab spreadsheet tidak ditemukan.");
    }

    return sheet;
  }

  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getActiveSheet();

  if (!sheet) {
    throw new Error("Tab spreadsheet tidak ditemukan.");
  }

  return sheet;
}

/**
 * MENGAMBIL GAMBAR QRIS DARI GOOGLE DRIVE
 */
function getQrisImage() {
  try {
    const file = DriveApp.getFileById(QRIS_FILE_ID);
    const blob = file.getBlob();
    const mimeType = blob.getContentType();

    if (!mimeType || !mimeType.startsWith("image/")) {
      throw new Error("File QRIS bukan file gambar.");
    }

    return "data:" + mimeType + ";base64," +
      Utilities.base64Encode(blob.getBytes());

  } catch (error) {
    throw new Error("Gagal mengambil QRIS: " + error.message);
  }
}

/**
 * MEMBACA DATA TRANSAKSI DARI SPREADSHEET
 *
 * Urutan kolom:
 * A Tanggal
 * B ID Transaksi
 * C Nama
 * D Nomor HP
 * E Paket/Keterangan
 * F Total Harga
 * G Nominal
 * H Sisa
 * I Status
 * J Metode
 * K Biaya Pendaftaran (BARU)
 */
function ambilDataTransaksi() {
  try {
    const sheet = getSheet();
    const data = sheet.getDataRange().getValues();
    const result = [];

    for (let i = 0; i < data.length; i++) {
      const row = data[i];

      // Lewati baris kosong
      if (!row[0] && !row[1]) continue;

      const col0 = String(row[0] || "").toUpperCase();
      const col1 = String(row[1] || "").toUpperCase();

      // Lewati baris header
      if (
        col0.includes("TANGGAL") ||
        col1.includes("ID")
      ) {
        continue;
      }

      let tanggal = row[0];

      if (tanggal instanceof Date) {
        tanggal = Utilities.formatDate(
          tanggal,
          Session.getScriptTimeZone(),
          "yyyy-MM-dd"
        );
      } else if (tanggal) {
        tanggal = String(tanggal).split("T")[0];
      } else {
        tanggal = "";
      }

      const id = String(row[1] || "");
      const tipe = id.startsWith("OUT-")
        ? "Pengeluaran"
        : "Pemasukan";

      result.push({
        tanggal: tanggal,
        id: id,
        nama: row[2] || "-",
        noHp: row[3] || "-",
        tipe: tipe,
        paket: row[4] || "-",
        totalHarga: toAmount(row[5]),
        nominal: toAmount(row[6]),
        sisa: toAmount(row[7]),
        status: row[8] || "Lunas",
        metode: row[9] || "Tunai",
        // Baris lama (sebelum kolom K ada) otomatis terbaca 0
        biayaPendaftaran: toAmount(row[10]),
        daftarDibayar: toAmount(row[11])
      });
    }

    return result;

  } catch (error) {
    throw new Error(
      "Gagal membaca data spreadsheet: " + error.message
    );
  }
}

/**
 * MENGUBAH INPUT NOMINAL MENJADI ANGKA
 */
function toAmount(value) {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  // Sel salah format Tanggal: kembalikan ke nilai angka aslinya
  if (value instanceof Date) {
    const epoch = Date.UTC(1899, 11, 30);
    const utc = Date.UTC(
      value.getFullYear(), value.getMonth(), value.getDate(),
      value.getHours(), value.getMinutes(), value.getSeconds()
    );
    return Math.round((utc - epoch) / 86400000);
  }

  if (value === null || value === undefined || value === "") {
    return 0;
  }

  const cleaned = String(value).replace(/[^\d-]/g, "");
  const amount = Number(cleaned);
  return Number.isFinite(amount) ? amount : 0;
}

/**
 * MEMBUAT ID TRANSAKSI YANG LEBIH UNIK
 */
function buatIdTransaksi(tipe) {
  const prefix = tipe === "Pengeluaran" ? "OUT-" : "TRX-";
  const timestamp = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyyMMddHHmmss"
  );

  const random = Utilities.getUuid()
    .replace(/-/g, "")
    .substring(0, 8)
    .toUpperCase();

  return prefix + timestamp + "-" + random;
}

/**
 * MEMASTIKAN KOLOM K (Biaya Pendaftaran) ADA.
 * - Menambah kolom jika sheet baru punya 10 kolom.
 * - Mengisi header K1 jika baris 1 adalah header dan K1 masih kosong.
 */
function pastikanKolomBiayaPendaftaran(sheet) {
  const maxCols = sheet.getMaxColumns();
  if (maxCols < 12) {
    sheet.insertColumnsAfter(maxCols, 12 - maxCols);
  }

  if (sheet.getLastRow() >= 1) {
    const a1 = String(sheet.getRange(1, 1).getValue() || "").toUpperCase();
    if (a1.includes("TANGGAL")) {
      if (!sheet.getRange(1, 11).getValue()) sheet.getRange(1, 11).setValue("Biaya Pendaftaran");
      if (!sheet.getRange(1, 12).getValue()) sheet.getRange(1, 12).setValue("Pendaftaran Dibayar");
    }
  }
}

/**
 * MENYIMPAN TRANSAKSI BARU
 */
function prosesTransaksi(data) {
  if (!data || typeof data !== "object") {
    throw new Error("Data transaksi tidak valid.");
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const tipe = String(data.tipe || "");
    const nama = String(data.nama || "").trim();
    const paket = String(data.paket || "").trim();
    const tanggal = String(data.tanggal || "").trim();
    const metode = String(data.metode || "Tunai").trim();

    if (!["Pemasukan", "Pengeluaran"].includes(tipe)) {
      throw new Error("Tipe transaksi tidak valid.");
    }
    if (!nama) throw new Error("Nama wajib diisi.");
    if (!paket) throw new Error("Paket atau keterangan wajib diisi.");
    if (!tanggal || isNaN(Date.parse(tanggal))) {
      throw new Error("Tanggal transaksi tidak valid.");
    }

    const bayar = toAmount(data.nominal);
    const inputTotal = toAmount(data.totalHarga);

    if (!Number.isSafeInteger(bayar) || bayar <= 0) {
      throw new Error("Nominal transaksi harus lebih dari nol.");
    }

    const total = tipe === "Pengeluaran" ? bayar : inputTotal;

    if (!Number.isSafeInteger(total) || total <= 0) {
      throw new Error("Total tagihan tidak valid.");
    }
    if (tipe === "Pemasukan" && bayar > total) {
      throw new Error("Nominal pembayaran tidak boleh melebihi total tagihan.");
    }

    const sisa = tipe === "Pengeluaran" ? 0 : total - bayar;
    const status = tipe === "Pengeluaran"
      ? "Lunas"
      : (sisa > 0 ? "Angsuran" : "Lunas");

    const biayaPendaftaran = tipe === "Pemasukan" ? BIAYA_PENDAFTARAN : 0;
    const daftarDibayar = tipe === "Pemasukan"
      ? Math.min(Math.max(toAmount(data.daftarDibayar), 0), BIAYA_PENDAFTARAN)
      : 0;

    const sheet = getSheet();
    pastikanKolomBiayaPendaftaran(sheet);

    const idTransaksi = buatIdTransaksi(tipe);
    const noHp = String(data.noHp || "-").trim();

    sheet.appendRow([
      tanggal,
      idTransaksi,
      nama,
      noHp,
      paket,
      total,
      bayar,
      sisa,
      status,
      metode,
      biayaPendaftaran,
      daftarDibayar
    ]);

    const barisBaru = sheet.getLastRow();
    sheet.getRange(barisBaru, 6, 1, 3).setNumberFormat("0");   // F:H
    sheet.getRange(barisBaru, 11, 1, 2).setNumberFormat("0");  // K:L

    return {
      id: idTransaksi,
      tanggal: tanggal,
      nama: nama,
      noHp: noHp,
      tipe: tipe,
      paket: paket,
      totalHarga: total,
      nominal: bayar,
      sisa: sisa,
      status: status,
      metode: metode,
      biayaPendaftaran: biayaPendaftaran,
      daftarDibayar: daftarDibayar
    };

  } catch (error) {
    throw new Error("Gagal menyimpan transaksi: " + error.message);

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/**
 * SHEET KHUSUS DATA PESERTA. Data peserta dipisahkan dari transaksi
 * agar laporan keuangan dan struktur transaksi yang sudah ada tetap aman.
 */
function getPesertaSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = "Data Peserta";
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "ID Peserta", "Tanggal Input", "Nama Lengkap", "Tempat Lahir",
      "Tanggal Lahir", "Agama", "Pendidikan Terakhir", "Pekerjaan",
      "Alamat", "Nama Orang Tua/Wali", "No. HP/WhatsApp", "Email", "Program Kursus"
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function buatIdPeserta() {
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMddHHmmss");
  return "PST-" + timestamp + "-" + Utilities.getUuid().replace(/-/g, "").substring(0, 6).toUpperCase();
}

/** Simpan data peserta ke tab Data Peserta, tidak mengubah tab transaksi. */
function simpanDataPeserta(data) {
  if (!data || typeof data !== "object") throw new Error("Data peserta tidak valid.");
  const nama = String(data.nama || "").trim();
  const tempatLahir = String(data.tempatLahir || "").trim();
  const tanggalLahir = String(data.tanggalLahir || "").trim();
  const agama = String(data.agama || "").trim();
  const pendidikan = String(data.pendidikan || "").trim();
  const pekerjaan = String(data.pekerjaan || "").trim();
  const alamat = String(data.alamat || "").trim();
  const orangTua = String(data.orangTua || "").trim();
  const noHp = String(data.noHp || "").trim();
  const email = String(data.email || "").trim();
  const program = String(data.program || "").trim();

  if (!nama) throw new Error("Nama lengkap wajib diisi.");
  if (!tempatLahir) throw new Error("Tempat lahir wajib diisi.");
  if (!tanggalLahir || isNaN(Date.parse(tanggalLahir))) throw new Error("Tanggal lahir wajib diisi dengan benar.");
  if (!agama) throw new Error("Agama wajib dipilih.");
  if (!noHp) throw new Error("Nomor HP/WhatsApp wajib diisi.");
  if (!program) throw new Error("Program kursus wajib dipilih.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getPesertaSheet();
    const id = buatIdPeserta();
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    sheet.appendRow([id, now, nama, tempatLahir, tanggalLahir, agama, pendidikan, pekerjaan, alamat, orangTua, noHp, email, program]);
    return { id: id, nama: nama };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/** Ambil seluruh data peserta untuk tabel dan pencarian nama. */
function ambilDataPeserta() {
  const sheet = getPesertaSheet();
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length <= 1) return [];
  return values.slice(1).filter(row => row[0] && row[2]).map(row => ({
    id: row[0], tanggalInput: row[1], nama: row[2], tempatLahir: row[3],
    tanggalLahir: row[4], agama: row[5], pendidikan: row[6], pekerjaan: row[7],
    alamat: row[8], orangTua: row[9], noHp: row[10], email: row[11], program: row[12]
  })).reverse();
}