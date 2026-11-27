
const SHEET_NAME = "PesananSewaMotor";
const STOK_PER_MOTOR = 3;

const MOTOR = [
  {
    nama: "Honda Beat",
    harga: 80000,
    gambar: "https://commons.wikimedia.org/wiki/Special:FilePath/2019%20Honda%20BeAT%20eSP%20CBS%20110%20%2820200623%29.jpg"
  },
  {
    nama: "Honda Scoopy",
    harga: 100000,
    gambar: "https://commons.wikimedia.org/wiki/Special:FilePath/2017%20Honda%20Scoopy%2C%20Jimbaran.jpg"
  },
  {
    nama: "Honda Vario",
    harga: 110000,
    gambar: "https://commons.wikimedia.org/wiki/Special:FilePath/2014%20Honda%20Vario%20110%20FI.JPG"
  },
  {
    nama: "Yamaha NMAX",
    harga: 150000,
    gambar: "https://commons.wikimedia.org/wiki/Special:FilePath/2015%20Yamaha%20NMAX.jpg"
  },
  {
    nama: "Honda PCX",
    harga: 150000,
    gambar: "https://commons.wikimedia.org/wiki/Special:FilePath/2019%20Honda%20PCX%20150%20%2820210817%29.jpg"
  },
  {
    nama: "RX-King",
    harga: 200000,
    gambar: "https://jateng.disway.id/upload/0cf6ff6e3f4774da5740e990368008d6.jpg"
  },
  {
    nama: "Supra X",
    harga: 90000,
    gambar: "https://imgcdn.oto.com/large/gallery/exterior/73/980/honda-supra-x-125-fi-right-side-viewfull-image-890023.jpg"
  },
  {
    nama: "Yamaha Aerox",
    harga: 130000,
    gambar: "https://commons.wikimedia.org/wiki/Special:FilePath/2019%20Yamaha%20Aerox%20155%20VVA%20S-Version%20%2820191018%29.jpg"
  }
];

// HEADER DISESUAIKAN PERSIS DENGAN SPREADSHEET
const HEADER = [
  "Nama Customer",
  "Waktu Pesanan",
  "Nomor Pesanan",
  "Nomor WhatsApp",
  "Alamat",
  "Jenis Motor",
  "Tanggal Mulai",
  "Tanggal Selesai",
  "Durasi",
  "Harga Per Hari",
  "Total Biaya",
  "Metode Pembayaran",
  "Status Pembayaran dan Pemesanan"
];

function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("Rental Motor")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function include(namaFile) {
  return HtmlService.createHtmlOutputFromFile(namaFile).getContent();
}

// MENGAMBIL SPREADSHEET TANPA MENGUBAH HEADER YANG SUDAH ADA
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // Header hanya dibuat jika sheet benar-benar kosong
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);

    sheet.getRange(1, 1, 1, HEADER.length)
      .setBackground("#781f35")
      .setFontColor("#fff8ed")
      .setFontWeight("bold");

    sheet.setFrozenRows(1);
  }

  // Header yang sudah dibuat pengguna tidak diubah
  return sheet;
}

function getDataMotor() {
  return MOTOR.map(m => ({
    nama: m.nama,
    harga: m.harga,
    gambar: m.gambar,
    stok: STOK_PER_MOTOR
  }));
}

// MENGHITUNG DURASI SEWA TERMASUK TANGGAL MULAI
function hitungDurasi(mulai, selesai) {
  if (!mulai || !selesai) return 0;

  const start = new Date(mulai + "T12:00:00");
  const end = new Date(selesai + "T12:00:00");

  if (
    isNaN(start.getTime()) ||
    isNaN(end.getTime()) ||
    end < start
  ) {
    return 0;
  }

  return Math.round((end - start) / 86400000) + 1;
}

// MENGUBAH TANGGAL MENJADI FORMAT YYYY-MM-DD
function tanggalString(value) {
  if (!value) return "";

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      "yyyy-MM-dd"
    );
  }

  const teks = String(value).trim();

  if (/^\d{4}-\d{2}-\d{2}$/.test(teks)) {
    return teks;
  }

  const cocok = teks.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);

  if (cocok) {
    return cocok[3] + "-" + cocok[2] + "-" + cocok[1];
  }

  return teks.substring(0, 10);
}

// MEMBACA SEMUA PESANAN YANG SUDAH TERSIMPAN
function getPesananAktif() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  const data = sheet
    .getRange(2, 1, lastRow - 1, 13)
    .getValues();

  return data.map(row => ({
    motor: row[5],
    mulai: tanggalString(row[6]),
    selesai: tanggalString(row[7])
  })).filter(p =>
    p.motor && p.mulai && p.selesai
  );
}

// CEK KETERSEDIAAN UNIT MOTOR
function cekKetersediaan(motor, mulai, selesai) {
  if (!motor || !mulai || !selesai) {
    return {
      tersedia: false,
      pesan: "Lengkapi motor dan tanggal penyewaan.",
      stok: STOK_PER_MOTOR,
      sisa: 0
    };
  }

  if (selesai < mulai) {
    return {
      tersedia: false,
      pesan: "Tanggal pengembalian tidak boleh sebelum tanggal sewa.",
      stok: STOK_PER_MOTOR,
      sisa: 0
    };
  }

  const dataMotor = MOTOR.find(m => m.nama === motor);

  if (!dataMotor) {
    return {
      tersedia: false,
      pesan: "Jenis motor tidak ditemukan.",
      stok: STOK_PER_MOTOR,
      sisa: 0
    };
  }

  const pesanan = getPesananAktif();
  let terpakai = 0;

  pesanan.forEach(p => {
    if (p.motor !== motor) return;

    const bentrok = !(selesai < p.mulai || mulai > p.selesai);

    if (bentrok) terpakai++;
  });

  const sisa = Math.max(STOK_PER_MOTOR - terpakai, 0);

  return {
    tersedia: sisa > 0,
    stok: STOK_PER_MOTOR,
    terpakai: terpakai,
    sisa: sisa,
    pesan: sisa > 0
      ? "Motor tersedia untuk tanggal tersebut."
      : "Unit motor sudah penuh pada tanggal tersebut."
  };
}

// MEMBUAT NOMOR PESANAN OTOMATIS
function buatNomorPesanan() {
  const waktu = new Date();

  const tanggal = Utilities.formatDate(
    waktu,
    Session.getScriptTimeZone(),
    "yyyyMMdd-HHmmss"
  );

  const random = Math.floor(100 + Math.random() * 900);

  return "RM-" + tanggal + "-" + random;
}

// MENYIMPAN PESANAN CUSTOMER
function simpanPesanan(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const sheet = getSheet();

    // VALIDASI DATA
    if (
      !data ||
      !data.nama ||
      !data.whatsapp ||
      !data.alamat ||
      !data.motor ||
      !data.mulai ||
      !data.selesai ||
      !data.pembayaran
    ) {
      throw new Error("Semua data pemesanan wajib diisi.");
    }

    // VALIDASI PEMBAYARAN
    const metodeValid = [
      "Cash (Pembayaran Langsung)",
      "QRIS (Simulasi)"
    ];

    if (!metodeValid.includes(data.pembayaran)) {
      throw new Error("Metode pembayaran tidak valid.");
    }

    // VALIDASI MOTOR
    const motor = MOTOR.find(m => m.nama === data.motor);

    if (!motor) {
      throw new Error("Jenis motor tidak ditemukan.");
    }

    // HITUNG DURASI
    const durasi = hitungDurasi(data.mulai, data.selesai);

    if (durasi < 1) {
      throw new Error("Tanggal penyewaan tidak valid.");
    }

    // CEK STOK
    const cek = cekKetersediaan(
      data.motor,
      data.mulai,
      data.selesai
    );

    if (!cek.tersedia) {
      throw new Error(cek.pesan);
    }

    // HITUNG TOTAL HARGA
    const total = durasi * motor.harga;

    // NOMOR DAN WAKTU PESANAN
    const nomor = buatNomorPesanan();
    const waktu = new Date();

    const waktuTeks = Utilities.formatDate(
      waktu,
      Session.getScriptTimeZone(),
      "dd/MM/yyyy HH:mm:ss"
    );

    // STATUS PESANAN
    const status = "Menunggu konfirmasi rental";

    // DATA DISESUAIKAN DENGAN KOLOM SPREADSHEET A-M
    const dataBaru = [[
      String(data.nama).trim(),            // A Nama Customer
      waktuTeks,                           // B Waktu Pesanan
      String(nomor),                        // C Nomor Pesanan
      String(data.whatsapp).trim(),         // D Nomor WhatsApp
      String(data.alamat).trim(),           // E Alamat
      motor.nama,                           // F Jenis Motor
      String(data.mulai),                   // G Tanggal Mulai
      String(data.selesai),                 // H Tanggal Selesai
      durasi + " hari",                     // I Durasi
      motor.harga,                          // J Harga Per Hari
      total,                                // K Total Biaya
      data.pembayaran,                      // L Metode Pembayaran
      status                                // M Status Pembayaran dan Pemesanan
    ]];

    // SIMPAN KE BARIS BERIKUTNYA
    const barisBaru = sheet.getLastRow() + 1;

    // TIDAK ADA SETNUMBERFORMAT
    // DATA DITULIS LANGSUNG KE KOLOM A-M
    sheet.getRange(barisBaru, 1, 1, 13).setValues(dataBaru);

    SpreadsheetApp.flush();

    // KIRIM HASIL KEMBALI KE WEBSITE
    return {
      sukses: true,
      nomorPesanan: nomor,
      waktu: waktuTeks,
      nama: data.nama,
      whatsapp: data.whatsapp,
      alamat: data.alamat,
      motor: motor.nama,
      mulai: data.mulai,
      selesai: data.selesai,
      durasi: durasi,
      harga: motor.harga,
      total: total,
      pembayaran: data.pembayaran,
      status: status
    };

  } finally {
    lock.releaseLock();
  }
}
