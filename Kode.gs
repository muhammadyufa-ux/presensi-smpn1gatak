const TZ_WIB = "Asia/Jakarta";
const CLASSES_LIST = [
  "VII A", "VII B", "VII C", "VII D", "VII E", "VII F", "VII G", "VII H", "VII I",
  "VIII A", "VIII B", "VIII C", "VIII D", "VIII E", "VIII F", "VIII G", "VIII H", "VIII I",
  "IX A", "IX B", "IX C", "IX D", "IX E", "IX F", "IX G", "IX H", "IX I"
];

// Tata letak sheet kelas: A=No, B=NIS / NISN, C=Nama Siswa, D=JK, E=Agama, F..=Tanggal
const HEADER_ROW = 8;
const DATA_START_ROW = 9;
const FIRST_DATE_COL = 6;

const SHEET_NAMES = {
  GURU: "Database_Guru",
  LIBUR: "Hari_Libur",
  PELANGGARAN: "Catatan_Pelanggaran",
  KITAB: "Setoran_Kitab_Suci",
  IBADAH: "Presensi_Ibadah",
  LITNUM: "Penilaian_LitNum",
  RENTANG: "Rentang_Penilaian",
  LOG: "Log_Aktivitas"
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Sistem Presensi, Kedisiplinan & Kokulikuler - SMP Negeri 1 Gatak")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getTodayWIB_() {
  return Utilities.formatDate(new Date(), TZ_WIB, "yyyy-MM-dd");
}

function normalizeDateStr_(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ_WIB, "yyyy-MM-dd");
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

function normalizeKey_(str) {
  return String(str || "").toLowerCase().replace(/\s+/g, " ").trim();
}

function normalizeNisKey_(nis) {
  const s = String(nis || "").trim();
  if (!s || s === "-") return "";
  return s.replace(/\s+/g, "").toLowerCase();
}

function getClassIndexLabel_(kelas) {
  const idx = CLASSES_LIST.indexOf(kelas);
  return idx >= 0 ? `${idx + 1}. Kelas ${kelas}` : `Kelas ${kelas}`;
}

function getAdminPassword_() {
  const props = PropertiesService.getScriptProperties();
  let pwd = props.getProperty("ADMIN_PASSWORD");
  if (!pwd) {
    pwd = "smpn1gatak";
    props.setProperty("ADMIN_PASSWORD", pwd);
  }
  return pwd;
}

function verifikasiPasswordAksi(password) {
  const input = String(password || "").trim();
  const validPwd = getAdminPassword_();
  if (!input) return { valid: false, message: "Password tidak boleh kosong." };
  if (input === validPwd) return { valid: true, message: "Otorisasi berhasil." };
  return { valid: false, message: "Password otorisasi salah." };
}

function ensureSheet_(name, headers) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    }
  } else if (headers && headers.length && sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function findHistorySectionStartRow_(sh) {
  const lastRow = sh.getLastRow();
  if (lastRow < DATA_START_ROW) return -1;
  const colA = sh.getRange(1, 1, lastRow, 1).getValues();
  for (let r = DATA_START_ROW - 1; r < colA.length; r++) {
    const val = String(colA[r][0] || "").trim().toUpperCase();
    if (val.indexOf("RIWAYAT PENGISIAN") === 0) return r + 1;
  }
  return -1;
}

function ensureClassSheet_(kelas) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(kelas);
  if (!sh) sh = ss.insertSheet(kelas);

  const titleCell = String(sh.getRange(1, 1).getValue() || "").trim();
  if (!titleCell) {
    sh.getRange(1, 1).setValue(`REKAP PRESENSI SISWA - KELAS ${getClassIndexLabel_(kelas)}`);
  }

  const headers = sh.getRange(HEADER_ROW, 1, 1, 5).getValues()[0];
  if (!headers[0] && !headers[1] && !headers[2]) {
    sh.getRange(HEADER_ROW, 1, 1, 5).setValues([["No", "NIS / NISN", "Nama Siswa", "JK", "Agama"]]);
  } else if (String(headers[4] || "").trim().toLowerCase() !== "agama") {
    const lastCol = sh.getLastColumn();
    if (lastCol >= 5 && /^\d{4}-\d{2}-\d{2}$/.test(normalizeDateStr_(headers[4]))) {
      sh.insertColumnBefore(5);
      sh.getRange(HEADER_ROW, 5).setValue("Agama");
      const lastRow = sh.getLastRow();
      const histStart = findHistorySectionStartRow_(sh);
      const endRow = histStart > 0 ? histStart - 1 : lastRow;
      if (endRow >= DATA_START_ROW) {
        sh.getRange(DATA_START_ROW, 5, endRow - DATA_START_ROW + 1, 1).setValue("Islam");
      }
    } else {
      sh.getRange(HEADER_ROW, 5).setValue("Agama");
    }
  }
  return sh;
}

function getMuridListFromClassSheet_(sh) {
  const lastRow = sh.getLastRow();
  const histStart = findHistorySectionStartRow_(sh);
  const endRow = histStart > 0 ? histStart - 1 : lastRow;
  const murid = [];
  if (endRow < DATA_START_ROW) return murid;

  const vals = sh.getRange(DATA_START_ROW, 1, endRow - DATA_START_ROW + 1, 5).getValues();
  for (let i = 0; i < vals.length; i++) {
    const namaVal = String(vals[i][2] || "").trim();
    if (!namaVal) {
      if (histStart > 0) continue;
      break;
    }
    murid.push({
      index: murid.length,
      rowIndex: DATA_START_ROW + i,
      no: vals[i][0] || (murid.length + 1),
      nis: String(vals[i][1] || "").trim() || "-",
      nama: namaVal,
      jk: String(vals[i][3] || "").trim(),
      agama: String(vals[i][4] || "Islam").trim() || "Islam"
    });
  }
  return murid;
}

function findDateColumnInClassSheet_(sh, tanggal) {
  const target = normalizeDateStr_(tanggal);
  const lastCol = sh.getLastColumn();
  if (lastCol < FIRST_DATE_COL) return -1;
  const headers = sh.getRange(HEADER_ROW, FIRST_DATE_COL, 1, lastCol - FIRST_DATE_COL + 1).getValues()[0];
  for (let c = 0; c < headers.length; c++) {
    if (normalizeDateStr_(headers[c]) === target) return FIRST_DATE_COL + c;
  }
  return -1;
}

function appendRiwayatPresensiSheet_(sh, namaGuru, tanggalPresensi) {
  const nowDate = new Date();
  let histRow = findHistorySectionStartRow_(sh);

  if (histRow === -1) {
    const murid = getMuridListFromClassSheet_(sh);
    const lastStudentRow = murid.length ? murid[murid.length - 1].rowIndex : DATA_START_ROW;
    histRow = lastStudentRow + 3;
    sh.getRange(histRow, 1).setValue("RIWAYAT PENGISIAN & PERUBAHAN PRESENSI");
    sh.getRange(histRow + 1, 1, 1, 4).setValues([["No", "Nama Guru / Editor", "Waktu Perubahan", "Tanggal Presensi"]]);
  }

  const headerRow = histRow + 1;
  let nextRow = headerRow + 1;
  let nextNo = 1;
  const lastRow = sh.getLastRow();

  if (lastRow >= nextRow) {
    const existing = sh.getRange(nextRow, 1, lastRow - nextRow + 1, 4).getValues();
    let count = 0;
    for (let i = 0; i < existing.length; i++) {
      const guru = String(existing[i][1] || "").trim();
      if (guru) count++;
      if (existing[i][0] !== "" || guru) nextRow = (headerRow + 1) + i + 1;
    }
    nextNo = count + 1;
  }

  const p = normalizeDateStr_(tanggalPresensi).split("-");
  const tglObj = p.length === 3 ? new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])) : nowDate;

  sh.getRange(nextRow, 1, 1, 4).setValues([[nextNo, namaGuru, nowDate, tglObj]]);
  sh.getRange(nextRow, 3).setNumberFormat("yyyy-mm-dd hh:mm:ss");
  sh.getRange(nextRow, 4).setNumberFormat("yyyy-mm-dd");
}

function appendLogAktivitas_(modul, kelas, tanggal, aktor, detail) {
  try {
    const sh = ensureSheet_(SHEET_NAMES.LOG, ["Waktu WIB", "Modul", "Kelas", "Tanggal", "Aktor", "Detail"]);
    const waktu = Utilities.formatDate(new Date(), TZ_WIB, "yyyy-MM-dd HH:mm:ss");
    sh.appendRow([waktu, modul, kelas || "-", tanggal || "-", aktor || "-", detail || "-"]);
  } catch (e) {}
}

function getMasterPelanggaran_() {
  return [
    { id: "P01", kode: "1", kategori: "Ringan", poin: 10, jenis: "Datang terlambat masuk sekolah (0–15 menit)" },
    { id: "P02", kode: "2", kategori: "Ringan", poin: 15, jenis: "Tidak mengikuti apel/upacara tanpa keterangan" },
    { id: "P03", kode: "3", kategori: "Ringan", poin: 15, jenis: "Alpa / tidak masuk sekolah tanpa keterangan" },
    { id: "P04", kode: "4", kategori: "Ringan", poin: 10, jenis: "Seragam sekolah tidak lengkap / tidak rapi / atribut kurang" },
    { id: "P05", kode: "5", kategori: "Ringan", poin: 10, jenis: "Rambut tidak rapi / melebihi batas (putra) atau diwarnai" },
    { id: "P06", kode: "6", kategori: "Sedang", poin: 25, jenis: "Membawa / menggunakan HP di jam pelajaran tanpa izin guru" },
    { id: "P07", kode: "7", kategori: "Sedang", poin: 30, jenis: "Keluar lingkungan sekolah saat jam KBM tanpa izin" },
    { id: "P08", kode: "8", kategori: "Sedang", poin: 35, jenis: "Berkata kasar / tidak sopan kepada guru atau warga sekolah" },
    { id: "P09", kode: "9", kategori: "Sedang", poin: 40, jenis: "Merusak / mencoret fasilitas sekolah atau milik orang lain" },
    { id: "P10", kode: "10", kategori: "Berat", poin: 75, jenis: "Membawa / menghisap rokok / vape di lingkungan sekolah" },
    { id: "P11", kode: "11", kategori: "Berat", poin: 100, jenis: "Perkelahian / perundungan (bullying) fisik maupun verbal" },
    { id: "P12", kode: "12", kategori: "Berat", poin: 150, jenis: "Membawa senjata tajam, narkoba, atau minuman keras" }
  ];
}

function hitungSanksiDariSkor_(skor) {
  const num = Number(skor || 0);
  if (num <= 0) return { rentang: "0 Poin", jenisSanksi: "Tidak Ada Sanksi (Tertib / Baik)", tindakLanjut: "Pertahankan kedisiplinan dan peran positif di kelas.", pihakKoordinasi: "Wali Kelas & Guru BK" };
  if (num <= 50) return { rentang: "1 – 50 Poin", jenisSanksi: "Teguran Lisan & Pembinaan Awal", tindakLanjut: "Pencatatan pada buku pembinaan, nasihat langsung, dan tugas edukatif.", pihakKoordinasi: "Guru Mapel / Wali Kelas" };
  if (num <= 100) return { rentang: "51 – 100 Poin", jenisSanksi: "Teguran Tertulis & Perjanjian Pembinaan", tindakLanjut: "Pemberitahuan kepada orang tua/wali dan kontrak komitmen perbaikan sikap.", pihakKoordinasi: "Wali Kelas, Guru BK & Orang Tua" };
  if (num <= 200) return { rentang: "101 – 200 Poin", jenisSanksi: "Panggilan Orang Tua & Pembinaan Intensif", tindakLanjut: "Konferensi kasus bersama orang tua, jadwal konseling rutin, dan pembinaan karakter.", pihakKoordinasi: "Guru BK, Kesiswaan & Orang Tua" };
  return { rentang: "> 200 Poin", jenisSanksi: "Tindakan Khusus Sesuai Tata Tertib Sekolah", tindakLanjut: "Sidang pembinaan sekolah bersama pimpinan satuan pendidikan dan orang tua/wali.", pihakKoordinasi: "Kepala Sekolah, Wakasek Kesiswaan, BK & Orang Tua" };
}

function getRentangPenilaian_() {
  const sh = ensureSheet_(SHEET_NAMES.RENTANG, ["Jenis", "Min", "Max", "Predikat"]);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) {
    return [
      { rowIndex: 2, jenis: "Kokulikuler / Ibadah", min: 85, max: 100, predikat: "Sangat Baik (SB)" },
      { rowIndex: 3, jenis: "Kokulikuler / Ibadah", min: 70, max: 84.99, predikat: "Baik (B)" },
      { rowIndex: 4, jenis: "Kokulikuler / Ibadah", min: 55, max: 69.99, predikat: "Cukup (C)" },
      { rowIndex: 5, jenis: "Kokulikuler / Ibadah", min: 0, max: 54.99, predikat: "Perlu Bimbingan (PB)" },
      { rowIndex: 6, jenis: "Literasi", min: 85, max: 100, predikat: "Mahir" },
      { rowIndex: 7, jenis: "Literasi", min: 70, max: 84.99, predikat: "Cakap" },
      { rowIndex: 8, jenis: "Literasi", min: 50, max: 69.99, predikat: "Dasar" },
      { rowIndex: 9, jenis: "Literasi", min: 0, max: 49.99, predikat: "Perlu Pendampingan" }
    ];
  }
  return sh.getRange(2, 1, lastRow - 1, 4).getValues()
    .map((r, i) => ({ rowIndex: i + 2, jenis: String(r[0] || "").trim(), min: Number(r[1]), max: Number(r[2]), predikat: String(r[3] || "").trim() }))
    .filter(x => x.jenis && x.predikat);
}

function getDaftarGuru_() {
  const sh = ensureSheet_(SHEET_NAMES.GURU, ["NIP / NUPTK", "Nama Guru", "Jabatan / Mapel", "Kelas Wali"]);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];
  const guru = [];
  sh.getRange(2, 1, lastRow - 1, 4).getValues().forEach(r => {
    const nama = String(r[1] || r[0] || "").trim();
    if (nama && !guru.includes(nama)) guru.push(nama);
  });
  return guru;
}

function getPetaLibur_() {
  const sh = ensureSheet_(SHEET_NAMES.LIBUR, ["Tanggal", "Kategori", "Keterangan"]);
  const lastRow = sh.getLastRow();
  const map = {};
  if (lastRow <= 1) return map;
  sh.getRange(2, 1, lastRow - 1, 3).getValues().forEach(r => {
    const tgl = normalizeDateStr_(r[0]);
    if (tgl) map[tgl] = { kategori: String(r[1] || "Libur").trim(), keterangan: String(r[2] || "Hari Libur").trim() };
  });
  return map;
}

function getInitData() {
  try {
    return {
      success: true,
      hariIni: getTodayWIB_(),
      daftarKelas: CLASSES_LIST.slice(),
      daftarGuru: getDaftarGuru_(),
      petaLibur: getPetaLibur_(),
      referensiPelanggaran: { pelanggaran: getMasterPelanggaran_(), aturanSanksi: [] },
      rentangPenilaian: getRentangPenilaian_()
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function cekStatusPresensi(kelas, tanggal) {
  try {
    const sh = ensureClassSheet_(kelas);
    const murid = getMuridListFromClassSheet_(sh);
    const col = findDateColumnInClassSheet_(sh, tanggal);
    if (col === -1 || !murid.length) return { success: true, statusSudahDiisi: false, guruPengisi: "" };
    const adaIsi = murid.some(m => String(sh.getRange(m.rowIndex, col).getValue() || "").trim() !== "");
    return { success: true, statusSudahDiisi: adaIsi, guruPengisi: adaIsi ? "Tercatat di Riwayat" : "" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getMuridDanPresensiByKelas(kelas, tanggal) {
  try {
    const sh = ensureClassSheet_(kelas);
    const murid = getMuridListFromClassSheet_(sh);
    const col = findDateColumnInClassSheet_(sh, tanggal);
    return {
      success: true,
      muridList: murid.map(m => ({
        index: m.index, rowIndex: m.rowIndex, no: m.no, nis: m.nis, nama: m.nama, jk: m.jk, agama: m.agama,
        status: col === -1 ? "" : String(sh.getRange(m.rowIndex, col).getValue() || "").trim()
      }))
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getKelasBelumPresensi(tanggal) {
  try {
    const tgl = normalizeDateStr_(tanggal || getTodayWIB_());
    const cache = CacheService.getScriptCache();
    const cacheKey = "BELUM_PRESENSI_" + tgl;
    const cached = cache.get(cacheKey);
    if (cached) return { success: true, tanggal: tgl, belumPresensi: JSON.parse(cached) };

    const belum = CLASSES_LIST.filter(kls => !cekStatusPresensi(kls, tgl).statusSudahDiisi);
    cache.put(cacheKey, JSON.stringify(belum), 120);
    return { success: true, tanggal: tgl, belumPresensi: belum };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function simpanPresensi(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const namaGuru = String((payload && payload.namaGuru) || "").trim();
    const kelas = String((payload && payload.kelas) || "").trim();
    const tanggal = normalizeDateStr_((payload && payload.tanggal) || getTodayWIB_());
    const absensi = (payload && payload.absensi) || {};
    const pwd = String((payload && payload.passwordOtorisasi) || "").trim();

    if (!namaGuru || !kelas || !tanggal) return { success: false, message: "Nama guru, kelas, dan tanggal wajib diisi." };

    const sh = ensureClassSheet_(kelas);
    const murid = getMuridListFromClassSheet_(sh);
    if (!murid.length) return { success: false, message: "Data murid pada kelas ini masih kosong." };

    let col = findDateColumnInClassSheet_(sh, tanggal);
    const sudahAda = col !== -1 && murid.some(m => String(sh.getRange(m.rowIndex, col).getValue() || "").trim() !== "");

    if (sudahAda || tanggal !== getTodayWIB_()) {
      const checkPwd = verifikasiPasswordAksi(pwd);
      if (!checkPwd.valid) return { success: false, message: "Otorisasi password gagal: " + checkPwd.message };
    }

    if (col === -1) {
      const lastCol = sh.getLastColumn();
      col = lastCol < FIRST_DATE_COL ? FIRST_DATE_COL : lastCol + 1;
      const p = tanggal.split("-");
      sh.getRange(HEADER_ROW, col).setValue(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]))).setNumberFormat("yyyy-mm-dd");
    }

    const alpaMurid = [];
    const absenKhususIbadah = [];
    for (let i = 0; i < murid.length; i++) {
      const m = murid[i];
      const st = String(absensi[String(i)] || "").trim();
      sh.getRange(m.rowIndex, col).setValue(st);
      if (st === "Alpa") alpaMurid.push(m);
      if (st === "Sakit" || st === "Izin" || st === "Alpa") absenKhususIbadah.push({ murid: m, status: st });
    }

    appendRiwayatPresensiSheet_(sh, namaGuru, tanggal);
    alpaMurid.forEach(m => sinkronPelanggaranAlpa_(kelas, m.nama, tanggal, namaGuru));
    if (absenKhususIbadah.length) sinkronIbadahDariPresensi_(kelas, tanggal, namaGuru, absenKhususIbadah);
    appendLogAktivitas_(sudahAda ? "Edit Presensi" : "Simpan Presensi", kelas, tanggal, namaGuru, `Presensi ${murid.length} siswa (Alpa otomatis: ${alpaMurid.length})`);

    CacheService.getScriptCache().remove("BELUM_PRESENSI_" + tanggal);
    return { success: true, message: `Presensi kelas <strong>${kelas}</strong> tanggal <strong>${tanggal}</strong> berhasil disimpan oleh <strong>${namaGuru}</strong>.` };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function sinkronPelanggaranAlpa_(kelas, namaMurid, tanggal, pencatat) {
  const sh = ensureSheet_(SHEET_NAMES.PELANGGARAN, ["Tanggal", "Kelas", "Nama Murid", "Jenis Pelanggaran", "Poin", "Keterangan", "Pencatat"]);
  const jenisAlpa = "Alpa / tidak masuk sekolah tanpa keterangan";
  if (sh.getLastRow() > 1) {
    const exists = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().some(r =>
      normalizeDateStr_(r[0]) === tanggal && String(r[1] || "").trim() === kelas &&
      String(r[2] || "").trim() === namaMurid && String(r[3] || "").trim() === jenisAlpa
    );
    if (exists) return;
  }
  sh.appendRow([tanggal, kelas, namaMurid, jenisAlpa, 15, "Otomatis dari presensi Alpa", pencatat]);
}

function getNamaKegiatanIbadah_(tanggalStr, agama, jk) {
  const p = String(tanggalStr || getTodayWIB_()).split("-");
  const day = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])).getDay();
  const agm = String(agama || "Islam").toUpperCase();
  if (agm.indexOf("ISLAM") === 0) {
    return (day === 5 && String(jk || "").toUpperCase() === "L") ? "Sholat Jum'at Berjamaah" : "Sholat Dhuha / Pembiasaan";
  }
  if (agm.indexOf("KRISTEN") === 0 || agm.indexOf("KATOLIK") === 0) return "Doa & Renungan Rohani";
  return "Pembiasaan Karakter & Ibadah";
}

function sinkronIbadahDariPresensi_(kelas, tanggal, pencatat, items) {
  const sh = ensureSheet_(SHEET_NAMES.IBADAH, ["Tanggal", "Kelas", "Nama Murid", "Agama", "L/P", "Kegiatan Ibadah", "Haid", "Status Kehadiran", "Pencatat"]);
  const existingMap = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach((r, idx) => {
      existingMap[`${normalizeDateStr_(r[0])}__${String(r[1] || "").trim()}__${String(r[2] || "").trim()}`] = idx + 2;
    });
  }
  items.forEach(it => {
    const m = it.murid;
    const key = `${tanggal}__${kelas}__${m.nama}`;
    const kegiatan = getNamaKegiatanIbadah_(tanggal, m.agama, m.jk);
    if (existingMap[key]) {
      const rIdx = existingMap[key];
      if (String(sh.getRange(rIdx, 7).getValue() || "").trim() !== "Ya") sh.getRange(rIdx, 8, 1, 2).setValues([[it.status, pencatat]]);
    } else {
      sh.appendRow([tanggal, kelas, m.nama, m.agama || "Islam", m.jk || "", kegiatan, "Tidak", it.status, pencatat]);
    }
  });
}

function getProfilPelanggaranMurid(namaMurid, kelas) {
  const sh = ensureSheet_(SHEET_NAMES.PELANGGARAN, ["Tanggal", "Kelas", "Nama Murid", "Jenis Pelanggaran", "Poin", "Keterangan", "Pencatat"]);
  const kodeByJenis = {};
  getMasterPelanggaran_().forEach(p => { kodeByJenis[p.jenis] = p.kode; });
  const riwayat = [], akumMap = {};
  let totalSkor = 0;

  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(r => {
      const tgl = normalizeDateStr_(r[0]);
      if (String(r[1] || "").trim() === kelas && String(r[2] || "").trim() === namaMurid) {
        const jenis = String(r[3] || "").trim();
        const poin = Number(r[4] || 0);
        totalSkor += poin;
        riwayat.push({ tanggal: tgl, kelas, nama: namaMurid, jenis, poin, keterangan: String(r[5] || "").trim(), pencatat: String(r[6] || "").trim() });
        if (!akumMap[jenis]) akumMap[jenis] = { kode: kodeByJenis[jenis] || "-", jenis, kasus: 0, totalPoin: 0, tanggalTerakhir: tgl };
        akumMap[jenis].kasus += 1;
        akumMap[jenis].totalPoin += poin;
        if (tgl > akumMap[jenis].tanggalTerakhir) akumMap[jenis].tanggalTerakhir = tgl;
      }
    });
  }
  riwayat.sort((a, b) => b.tanggal.localeCompare(a.tanggal));
  return { success: true, namaMurid, kelas, totalSkor, sanksi: hitungSanksiDariSkor_(totalSkor), akumulasiJenis: Object.values(akumMap).sort((a, b) => b.totalPoin - a.totalPoin), riwayat };
}

function simpanTransaksiPelanggaran(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const tanggal = normalizeDateStr_((payload && payload.tanggal) || getTodayWIB_());
    if (tanggal < getTodayWIB_()) {
      const checkPwd = verifikasiPasswordAksi(payload && payload.passwordOtorisasi);
      if (!checkPwd.valid) return { success: false, message: "Otorisasi tanggal lampau gagal: " + checkPwd.message };
    }
    const ids = (payload && payload.pelanggaranIds) || [];
    const selected = getMasterPelanggaran_().filter(p => ids.includes(p.id));
    if (!selected.length) return { success: false, message: "Pilih minimal satu jenis pelanggaran." };

    const sh = ensureSheet_(SHEET_NAMES.PELANGGARAN, ["Tanggal", "Kelas", "Nama Murid", "Jenis Pelanggaran", "Poin", "Keterangan", "Pencatat"]);
    selected.forEach(item => sh.appendRow([tanggal, payload.kelas, payload.namaMurid, item.jenis, Number(item.poin), payload.keterangan || "", payload.pencatat || ""]));
    return { success: true, message: `Catatan pelanggaran untuk <strong>${payload.namaMurid}</strong> (${selected.length} item) berhasil disimpan.`, profil: getProfilPelanggaranMurid(payload.namaMurid, payload.kelas) };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function hapusCatatanPelanggaranMurid(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const checkPwd = verifikasiPasswordAksi(payload && payload.passwordHapus);
    if (!checkPwd.valid) return { success: false, message: checkPwd.message };
    const sh = ensureSheet_(SHEET_NAMES.PELANGGARAN, ["Tanggal", "Kelas", "Nama Murid", "Jenis Pelanggaran", "Poin", "Keterangan", "Pencatat"]);
    const vals = sh.getRange(2, 1, Math.max(0, sh.getLastRow() - 1), 7).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (
        normalizeDateStr_(vals[i][0]) === normalizeDateStr_(payload.tanggal) &&
        String(vals[i][1] || "").trim() === payload.kelas &&
        String(vals[i][2] || "").trim() === payload.namaMurid &&
        String(vals[i][3] || "").trim() === payload.jenis &&
        Number(vals[i][4] || 0) === Number(payload.poin || 0)
      ) {
        sh.deleteRow(i + 2);
        return { success: true, message: "Catatan pelanggaran berhasil dihapus.", profil: getProfilPelanggaranMurid(payload.namaMurid, payload.kelas) };
      }
    }
    return { success: false, message: "Catatan pelanggaran tidak ditemukan." };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getMonitoringIndividu(kelas, namaMurid) {
  try {
    const sh = ensureClassSheet_(kelas);
    const murid = getMuridListFromClassSheet_(sh);
    const m = murid.find(x => x.nama === namaMurid);
    const kehadiran = { hadir: 0, sakit: 0, izin: 0, alpa: 0, dispen: 0 };
    const lastCol = sh.getLastColumn();
    if (m && lastCol >= FIRST_DATE_COL) {
      sh.getRange(m.rowIndex, FIRST_DATE_COL, 1, lastCol - FIRST_DATE_COL + 1).getValues()[0].forEach(st => {
        const s = String(st || "").trim();
        if (s === "Hadir") kehadiran.hadir++;
        else if (s === "Sakit") kehadiran.sakit++;
        else if (s === "Izin") kehadiran.izin++;
        else if (s === "Alpa") kehadiran.alpa++;
        else if (s === "Dispen") kehadiran.dispen++;
      });
    }
    return { success: true, kehadiran, pelanggaran: getProfilPelanggaranMurid(namaMurid, kelas) };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getRekapHarianSemuaKelas(tanggal) {
  try {
    const tgl = normalizeDateStr_(tanggal || getTodayWIB_());
    const ringkasan = { hadir: 0, sakit: 0, izin: 0, alpa: 0, dispen: 0 };
    const detailKelas = [], kelasBelumIsi = [], daftarMuridTidakHadir = [];
    let totalSemuaMurid = 0;

    const shPlg = ensureSheet_(SHEET_NAMES.PELANGGARAN, ["Tanggal", "Kelas", "Nama Murid", "Jenis Pelanggaran", "Poin", "Keterangan", "Pencatat"]);
    const skorMap = {};
    if (shPlg.getLastRow() > 1) {
      shPlg.getRange(2, 1, shPlg.getLastRow() - 1, 5).getValues().forEach(r => {
        const key = `${String(r[1] || "").trim()}__${String(r[2] || "").trim()}`;
        skorMap[key] = (skorMap[key] || 0) + Number(r[4] || 0);
      });
    }

    CLASSES_LIST.forEach(kls => {
      const sh = ensureClassSheet_(kls);
      const murid = getMuridListFromClassSheet_(sh);
      totalSemuaMurid += murid.length;
      const col = findDateColumnInClassSheet_(sh, tgl);
      let h = 0, s = 0, i = 0, a = 0, d = 0, sudahIsi = false;

      if (col !== -1 && murid.length) {
        murid.forEach(m => {
          const st = String(sh.getRange(m.rowIndex, col).getValue() || "").trim();
          if (st) sudahIsi = true;
          if (st === "Hadir") { h++; ringkasan.hadir++; }
          else if (st === "Sakit") { s++; ringkasan.sakit++; }
          else if (st === "Izin") { i++; ringkasan.izin++; }
          else if (st === "Alpa") { a++; ringkasan.alpa++; }
          else if (st === "Dispen") { d++; ringkasan.dispen++; }
          if (st && st !== "Hadir") {
            daftarMuridTidakHadir.push({
              kelas: kls, nama: m.nama, agama: m.agama, status: st,
              totalSkor: skorMap[`${kls}__${m.nama}`] || 0
            });
          }
        });
      }
      if (!sudahIsi) kelasBelumIsi.push(kls);
      detailKelas.push({ kelas: kls, hadir: h, sakit: s, izin: i, alpa: a, dispen: d, sudahIsi });
    });

    return { success: true, tanggal: tgl, totalSemuaMurid, ringkasan, kelasBelumIsi, daftarMuridTidakHadir, detailKelas };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getDashboardBulananSekolah(bulan, tahun) {
  try {
    const bln = Number(bulan), thn = Number(tahun);
    const petaLibur = getPetaLibur_();
    const daysInMonth = new Date(thn, bln, 0).getDate();
    const hariAktif = [];
    for (let d = 1; d <= daysInMonth; d++) {
      if (new Date(thn, bln - 1, d).getDay() === 0) continue;
      const tglStr = `${thn}-${String(bln).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
      if (!petaLibur[tglStr]) hariAktif.push(tglStr);
    }

    let totalSlotTerisi = 0, totalSlotKosong = 0;
    const rekapKelas = CLASSES_LIST.map(kls => {
      const sh = ensureClassSheet_(kls);
      const murid = getMuridListFromClassSheet_(sh);
      let sudahIsi = 0, belumIsi = 0, hadir = 0, sakit = 0, izin = 0, alpa = 0, dispen = 0;
      const tanggalBelumIsi = [];

      hariAktif.forEach(tgl => {
        const col = findDateColumnInClassSheet_(sh, tgl);
        let filled = false;
        if (col !== -1 && murid.length) {
          murid.forEach(m => {
            const st = String(sh.getRange(m.rowIndex, col).getValue() || "").trim();
            if (st) filled = true;
            if (st === "Hadir") hadir++; else if (st === "Sakit") sakit++; else if (st === "Izin") izin++; else if (st === "Alpa") alpa++; else if (st === "Dispen") dispen++;
          });
        }
        if (filled) { sudahIsi++; totalSlotTerisi++; }
        else { belumIsi++; totalSlotKosong++; tanggalBelumIsi.push(tgl); }
      });

      return { kelas: kls, totalHariAktif: hariAktif.length, sudahIsi, belumIsi, hadir, sakit, izin, alpa, dispen, tanggalBelumIsi };
    });

    const totalSlot = totalSlotTerisi + totalSlotKosong;
    return { success: true, bulan: bln, tahun: thn, jumlahHariAktif: hariAktif.length, totalSlotTerisi, totalSlotKosong, persenKepatuhan: totalSlot ? Math.round((totalSlotTerisi / totalSlot) * 100) : 0, rekapKelas };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getRekapNominatifBulanan(bulan, tahun, kelas) {
  try {
    const bln = Number(bulan), thn = Number(tahun);
    const petaLibur = getPetaLibur_();
    const daysInMonth = new Date(thn, bln, 0).getDate();
    const infoHari = [];
    for (let d = 1; d <= daysInMonth; d++) {
      const tglStr = `${thn}-${String(bln).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
      const dow = new Date(thn, bln - 1, d).getDay();
      const libObj = petaLibur[tglStr];
      infoHari.push({ tanggal: d, tglFull: tglStr, isLibur: dow === 0 || Boolean(libObj), keteranganLibur: libObj ? libObj.keterangan : (dow === 0 ? "Hari Minggu" : "") });
    }

    const sh = ensureClassSheet_(kelas);
    const muridDasar = getMuridListFromClassSheet_(sh);
    const colByDate = {};
    infoHari.forEach(h => {
      const c = findDateColumnInClassSheet_(sh, h.tglFull);
      if (c !== -1) colByDate[h.tglFull] = c;
    });

    const murid = muridDasar.map(m => {
      let hadir = 0, sakit = 0, izin = 0, alpa = 0, dispen = 0;
      const harian = infoHari.map(h => {
        const col = colByDate[h.tglFull];
        const st = col ? String(sh.getRange(m.rowIndex, col).getValue() || "").trim() : "";
        if (st === "Hadir") { hadir++; return "H"; }
        if (st === "Sakit") { sakit++; return "S"; }
        if (st === "Izin") { izin++; return "I"; }
        if (st === "Alpa") { alpa++; return "A"; }
        if (st === "Dispen") { dispen++; return "D"; }
        return "";
      });
      const tot = hadir + sakit + izin + alpa + dispen;
      return { no: m.no, nis: m.nis, nama: m.nama, agama: m.agama, harian, hadir, sakit, izin, alpa, dispen, persenHadir: tot ? Math.round((hadir / tot) * 100) : 0, poin: getProfilPelanggaranMurid(m.nama, kelas).totalSkor };
    });

    return { success: true, kelas, bulan: bln, tahun: thn, infoHari, murid };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getDataSubMenuKokulikuler(kelas, tanggal) {
  try {
    const tgl = normalizeDateStr_(tanggal || getTodayWIB_());
    const shKelas = ensureClassSheet_(kelas);
    const muridDasar = getMuridListFromClassSheet_(shKelas);
    const colPres = findDateColumnInClassSheet_(shKelas, tgl);

    const shIbadah = ensureSheet_(SHEET_NAMES.IBADAH, ["Tanggal", "Kelas", "Nama Murid", "Agama", "L/P", "Kegiatan Ibadah", "Haid", "Status Kehadiran", "Pencatat"]);
    const ibadahMap = {};
    if (shIbadah.getLastRow() > 1) {
      shIbadah.getRange(2, 1, shIbadah.getLastRow() - 1, 9).getValues().forEach(r => {
        if (normalizeDateStr_(r[0]) === tgl && String(r[1] || "").trim() === kelas) {
          ibadahMap[String(r[2] || "").trim()] = { haid: String(r[6] || "").trim() === "Ya", status: String(r[7] || "Hadir").trim() };
        }
      });
    }

    const shLit = ensureSheet_(SHEET_NAMES.LITNUM, ["Kelas", "Nama Murid", "Aktif", "Nilai 1", "Nilai 2", "Nilai 3", "Pencatat", "Update"]);
    const litMap = {};
    if (shLit.getLastRow() > 1) {
      shLit.getRange(2, 1, shLit.getLastRow() - 1, 8).getValues().forEach(r => {
        if (String(r[0] || "").trim() === kelas) {
          litMap[String(r[1] || "").trim()] = { aktif: Boolean(r[2]) || String(r[2] || "").toLowerCase() === "true", n1: r[3], n2: r[4], n3: r[5] };
        }
      });
    }

    const muridList = muridDasar.map(m => {
      const stPres = colPres !== -1 ? String(shKelas.getRange(m.rowIndex, colPres).getValue() || "").trim() : "";
      const savedI = ibadahMap[m.nama];
      const savedL = litMap[m.nama];
      const haid = savedI ? savedI.haid : false;
      let statusIbadah = "Hadir", sinkronPresensi = false;
      if (haid) statusIbadah = "Haid";
      else if (stPres === "Sakit" || stPres === "Izin" || stPres === "Alpa") { statusIbadah = stPres; sinkronPresensi = true; }
      else if (savedI && savedI.status) statusIbadah = savedI.status;

      return Object.assign({}, m, {
        kelas, jenisIbadah: getNamaKegiatanIbadah_(tgl, m.agama, m.jk),
        haid, statusIbadah, statusPresensiHarian: stPres, sinkronPresensi,
        aktif: savedL ? savedL.aktif : true, n1: savedL ? savedL.n1 : "", n2: savedL ? savedL.n2 : "", n3: savedL ? savedL.n3 : ""
      });
    });

    const shKitab = ensureSheet_(SHEET_NAMES.KITAB, ["Tanggal", "Kelas", "NIS", "Nama Murid", "Agama", "Kitab Suci", "Surat / Kitab", "Mulai", "Selesai", "Jenis", "Catatan", "Pencatat"]);
    const riwayatKitab = [];
    if (shKitab.getLastRow() > 1) {
      shKitab.getRange(2, 1, shKitab.getLastRow() - 1, 12).getValues().forEach((r, idx) => {
        if (String(r[1] || "").trim() === kelas) {
          riwayatKitab.push({
            rowIndex: idx + 2, tanggal: normalizeDateStr_(r[0]), kelas, nis: String(r[2] || "").trim(),
            nama: String(r[3] || "").trim(), agama: String(r[4] || "").trim(), kitabSuci: String(r[5] || "").trim(),
            namaKitab: String(r[6] || "").trim(), mulai: r[7], selesai: r[8], jenis: String(r[9] || "").trim(),
            catatan: String(r[10] || "").trim(), pencatat: String(r[11] || "").trim()
          });
        }
      });
      riwayatKitab.reverse();
    }

    return { success: true, muridList, riwayatKitab, rentang: getRentangPenilaian_() };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getRekapHapalanQuran(kelasFilter) {
  try {
    const targetKelas = String(kelasFilter || "").trim();
    const shKitab = ensureSheet_(SHEET_NAMES.KITAB, ["Tanggal", "Kelas", "NIS", "Nama Murid", "Agama", "Kitab Suci", "Surat / Kitab", "Mulai", "Selesai", "Jenis", "Catatan", "Pencatat"]);
    const rekap = [];
    if (shKitab.getLastRow() > 1) {
      shKitab.getRange(2, 1, shKitab.getLastRow() - 1, 12).getValues().forEach(r => {
        if (String(r[5] || "").trim() !== "Al-Qur'an") return;
        const kls = String(r[1] || "").trim();
        if (targetKelas && kls !== targetKelas) return;
        const jenisFull = String(r[9] || "").trim();
        const status = /\(Lancar\)/i.test(jenisFull) ? "Lancar" : /\(Perlu Diulang\)/i.test(jenisFull) ? "Perlu Diulang" : "Cukup";
        rekap.push({ tanggal: normalizeDateStr_(r[0]), kelas: kls, nis: String(r[2] || "").trim(), nama: String(r[3] || "").trim(), surat: String(r[6] || "").trim(), ayatDari: r[7], ayatSampai: r[8], rentangAyat: `${r[7] || "-"}–${r[8] || "-"}`, jenis: jenisFull, status, catatan: String(r[10] || "").trim(), pencatat: String(r[11] || "").trim() });
      });
    }
    return { success: true, rekap };
  } catch (err) {
    return { success: false, message: err.message, rekap: [] };
  }
}

function simpanPresensiIbadahKokulikuler(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const tanggal = normalizeDateStr_((payload && payload.tanggal) || getTodayWIB_());
    if (tanggal !== getTodayWIB_()) {
      const checkPwd = verifikasiPasswordAksi(payload && payload.passwordOtorisasi);
      if (!checkPwd.valid) return { success: false, message: "Otorisasi tanggal gagal: " + checkPwd.message };
    }
    const sh = ensureSheet_(SHEET_NAMES.IBADAH, ["Tanggal", "Kelas", "Nama Murid", "Agama", "L/P", "Kegiatan Ibadah", "Haid", "Status Kehadiran", "Pencatat"]);
    const rowMap = {};
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach((r, idx) => {
        if (normalizeDateStr_(r[0]) === tanggal && String(r[1] || "").trim() === payload.kelas) rowMap[String(r[2] || "").trim()] = idx + 2;
      });
    }
    (payload.muridData || []).forEach(m => {
      const haidBool = Boolean(m.haid) || m.statusIbadah === "Haid";
      const vals = [m.agama || "Islam", m.jk || "", m.jenisIbadah || getNamaKegiatanIbadah_(tanggal, m.agama, m.jk), haidBool ? "Ya" : "Tidak", haidBool ? "Haid" : (m.statusIbadah || "Hadir"), payload.pencatat || ""];
      if (rowMap[m.nama]) sh.getRange(rowMap[m.nama], 4, 1, 6).setValues([vals]);
      else sh.appendRow([tanggal, payload.kelas, m.nama].concat(vals));
    });
    return { success: true, message: `Presensi ibadah kelas <strong>${payload.kelas}</strong> tanggal <strong>${tanggal}</strong> berhasil disimpan.` };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function simpanSetoranKitabSuci(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheet_(SHEET_NAMES.KITAB, ["Tanggal", "Kelas", "NIS", "Nama Murid", "Agama", "Kitab Suci", "Surat / Kitab", "Mulai", "Selesai", "Jenis", "Catatan", "Pencatat"])
      .appendRow([normalizeDateStr_(payload.tanggal || getTodayWIB_()), payload.kelas, payload.nis || "-", payload.nama, payload.agama || "Islam", payload.kitabSuci || "Al-Qur'an", payload.namaKitab, payload.mulai, payload.selesai, payload.jenis, payload.catatan || "", payload.pencatat || ""]);
    return { success: true, message: `Catatan ${payload.kitabSuci} untuk <strong>${payload.nama}</strong> berhasil disimpan.` };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function hapusSetoranKitabSuci(rowIndex, password) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const checkPwd = verifikasiPasswordAksi(password);
    if (!checkPwd.valid) return { success: false, message: checkPwd.message };
    const sh = ensureSheet_(SHEET_NAMES.KITAB, ["Tanggal", "Kelas", "NIS", "Nama Murid", "Agama", "Kitab Suci", "Surat / Kitab", "Mulai", "Selesai", "Jenis", "Catatan", "Pencatat"]);
    const idx = Number(rowIndex);
    if (idx >= 2 && idx <= sh.getLastRow()) { sh.deleteRow(idx); return { success: true, message: "Riwayat kitab suci berhasil dihapus." }; }
    return { success: false, message: "Baris data tidak ditemukan." };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function simpanPenilaianLiterasiNumerasi(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = ensureSheet_(SHEET_NAMES.LITNUM, ["Kelas", "Nama Murid", "Aktif", "Nilai 1", "Nilai 2", "Nilai 3", "Pencatat", "Update"]);
    const rowMap = {};
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach((r, idx) => {
        if (String(r[0] || "").trim() === payload.kelas) rowMap[String(r[1] || "").trim()] = idx + 2;
      });
    }
    const nowStr = Utilities.formatDate(new Date(), TZ_WIB, "yyyy-MM-dd HH:mm");
    (payload.muridData || []).forEach(m => {
      const n1 = m.n1 !== "" && m.n1 !== null && !isNaN(Number(m.n1)) ? Number(m.n1) : "";
      const n2 = m.n2 !== "" && m.n2 !== null && !isNaN(Number(m.n2)) ? Number(m.n2) : "";
      const n3 = m.n3 !== "" && m.n3 !== null && !isNaN(Number(m.n3)) ? Number(m.n3) : "";
      const vals = [Boolean(m.aktif), n1, n2, n3, payload.pencatat || "", nowStr];
      if (rowMap[m.nama]) sh.getRange(rowMap[m.nama], 3, 1, 6).setValues([vals]);
      else sh.appendRow([payload.kelas, m.nama].concat(vals));
    });
    return { success: true, message: `Penilaian Literasi & Numerasi kelas <strong>${payload.kelas}</strong> berhasil disimpan.` };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getRekapBulananKokulikuler(kelas, bulanYm) {
  try {
    const ym = String(bulanYm || getTodayWIB_().slice(0, 7));
    const [tahun, bulan] = ym.split("-").map(Number);
    const daysInMonth = new Date(tahun, bulan, 0).getDate();
    const daftarHari = [];
    for (let d = 1; d <= daysInMonth; d++) {
      const dow = new Date(tahun, bulan - 1, d).getDay();
      daftarHari.push({ tgl: `${tahun}-${String(bulan).padStart(2, "0")}-${String(d).padStart(2, "0")}`, isWeekend: dow === 0 || dow === 6, isJumat: dow === 5 });
    }
    const muridDasar = getMuridListFromClassSheet_(ensureClassSheet_(kelas));
    const shIbadah = ensureSheet_(SHEET_NAMES.IBADAH, ["Tanggal", "Kelas", "Nama Murid", "Agama", "L/P", "Kegiatan Ibadah", "Haid", "Status Kehadiran", "Pencatat"]);
    const logMap = {};
    if (shIbadah.getLastRow() > 1) {
      shIbadah.getRange(2, 1, shIbadah.getLastRow() - 1, 8).getValues().forEach(r => {
        const tgl = normalizeDateStr_(r[0]);
        if (!tgl.startsWith(ym) || String(r[1] || "").trim() !== kelas) return;
        const nama = String(r[2] || "").trim();
        const haid = String(r[6] || "").trim() === "Ya";
        const st = String(r[7] || "").trim();
        const kode = (haid || st === "Haid") ? "HD" : (st === "Hadir" ? "H" : st === "Sakit" ? "S" : st === "Izin" ? "I" : st === "Alpa" ? "A" : "");
        if (!logMap[nama]) logMap[nama] = {};
        logMap[nama][tgl] = kode;
      });
    }
    const muridList = muridDasar.map(m => {
      const harian = logMap[m.nama] || {};
      let totH = 0, totHD = 0, totS = 0, totI = 0, totA = 0;
      daftarHari.forEach(h => {
        const kd = harian[h.tgl] || "";
        if (kd === "H") totH++; else if (kd === "HD") totHD++; else if (kd === "S") totS++; else if (kd === "I") totI++; else if (kd === "A") totA++;
      });
      const tot = totH + totHD + totS + totI + totA;
      const pct = tot ? Math.round(((totH + totHD) / tot) * 100) : 0;
      return { no: m.no, nama: m.nama, agama: m.agama, harian, totH, totHD, totS, totI, totA, jumlahHadirIbadah: totH + totHD, persen: `${pct}%`, predikatIbadah: tot ? (pct >= 85 ? "Sangat Baik (SB)" : pct >= 70 ? "Baik (B)" : pct >= 55 ? "Cukup (C)" : "Perlu Bimbingan (PB)") : "-" };
    });
    return { success: true, kelas, bulan: ym, daftarHari, muridList };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function tambahRentangPenilaian(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const checkPwd = verifikasiPasswordAksi(payload && payload.password);
    if (!checkPwd.valid) return { success: false, message: checkPwd.message };
    ensureSheet_(SHEET_NAMES.RENTANG, ["Jenis", "Min", "Max", "Predikat"]).appendRow([payload.jenis, Number(payload.min), Number(payload.max), payload.predikat]);
    return { success: true, message: "Rentang penilaian berhasil ditambahkan." };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function hapusRentangPenilaian(rowIndex, password) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const checkPwd = verifikasiPasswordAksi(password);
    if (!checkPwd.valid) return { success: false, message: checkPwd.message };
    const sh = ensureSheet_(SHEET_NAMES.RENTANG, ["Jenis", "Min", "Max", "Predikat"]);
    const idx = Number(rowIndex);
    if (idx >= 2 && idx <= sh.getLastRow()) { sh.deleteRow(idx); return { success: true, message: "Rentang penilaian dihapus." }; }
    return { success: false, message: "Baris tidak ditemukan." };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function tambahHariLibur(tanggal, keterangan, password) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const checkPwd = verifikasiPasswordAksi(password);
    if (!checkPwd.valid) return { success: false, message: checkPwd.message };
    ensureSheet_(SHEET_NAMES.LIBUR, ["Tanggal", "Kategori", "Keterangan"]).appendRow([normalizeDateStr_(tanggal), "Libur Sekolah", keterangan || ""]);
    return { success: true, message: `Hari libur <strong>${tanggal}</strong> berhasil ditambahkan.` };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function kunciSemuaSheetDatabase() {
  try {
    const me = Session.getEffectiveUser();
    getSpreadsheet_().getSheets().forEach(sh => {
      if (!sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) {
        const p = sh.protect().setDescription("Dikunci oleh Sistem SMP Negeri 1 Gatak");
        if (me && me.getEmail()) {
          p.addEditor(me.getEmail());
          p.removeEditors(p.getEditors().filter(e => e.getEmail() !== me.getEmail()));
        }
      }
    });
    return { success: true, message: "Seluruh sheet database berhasil dikunci." };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function uploadMassalDatabase(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const checkPwd = verifikasiPasswordAksi(payload && payload.password);
    if (!checkPwd.valid) return { success: false, message: checkPwd.message };

    const target = String((payload && payload.target) || "murid");
    const rows = (payload && payload.rows) || [];
    if (!rows.length) return { success: false, message: "Tidak ada baris data." };

    if (target === "guru") {
      const sh = ensureSheet_(SHEET_NAMES.GURU, ["NIP / NUPTK", "Nama Guru", "Jabatan / Mapel", "Kelas Wali"]);
      rows.forEach(r => { if (r.nama) sh.appendRow([r.nip || "-", r.nama, r.jabatan || "Guru", r.kelasWali || "-"]); });
      return { success: true, message: `${rows.length} data guru berhasil diunggah.` };
    }

    if (target === "libur") {
      const sh = ensureSheet_(SHEET_NAMES.LIBUR, ["Tanggal", "Kategori", "Keterangan"]);
      rows.forEach(r => { if (r.tanggal) sh.appendRow([normalizeDateStr_(r.tanggal), r.kategori || "Libur", r.keterangan || ""]); });
      return { success: true, message: `${rows.length} data hari libur berhasil diunggah.` };
    }

    const grouped = {};
    rows.forEach(r => {
      const kls = String(r.kelas || r.Kelas || "").trim();
      const nama = String(r.nama || r["Nama Siswa"] || "").trim();
      const nis = String(r.nis || r["NIS / NISN"] || "-").trim();
      const jk = String(r.jk || r.JK || "").trim();
      const agama = String(r.agama || r.Agama || "Islam").trim() || "Islam";
      if (!kls || !nama) return;
      if (!grouped[kls]) grouped[kls] = [];
      grouped[kls].push({ nis, nama, jk, agama });
    });

    let updatedCount = 0;
    let insertedCount = 0;

    Object.keys(grouped).forEach(kls => {
      const sh = ensureClassSheet_(kls);
      const existing = getMuridListFromClassSheet_(sh);
      const byNis = {}, byName = {};
      existing.forEach(m => {
        const nk = normalizeNisKey_(m.nis);
        const nm = normalizeKey_(m.nama);
        if (nk) byNis[nk] = m;
        if (nm) byName[nm] = m;
      });

      const newStudents = [];
      grouped[kls].forEach(item => {
        const match = (normalizeNisKey_(item.nis) && byNis[normalizeNisKey_(item.nis)]) || byName[normalizeKey_(item.nama)];
        if (match) {
          sh.getRange(match.rowIndex, 2, 1, 4).setValues([[item.nis || match.nis, item.nama, item.jk || match.jk, item.agama || match.agama || "Islam"]]);
          updatedCount++;
        } else {
          newStudents.push(item);
        }
      });

      if (newStudents.length) {
        const histStart = findHistorySectionStartRow_(sh);
        const lastExistingRow = existing.length ? existing[existing.length - 1].rowIndex : DATA_START_ROW - 1;
        const insertAt = lastExistingRow + 1;
        if (histStart > 0 && insertAt >= histStart - 2) sh.insertRowsBefore(histStart, newStudents.length + 1);
        newStudents.forEach((ns, idx) => {
          sh.getRange(insertAt + idx, 1, 1, 5).setValues([[existing.length + idx + 1, ns.nis || "-", ns.nama, ns.jk, ns.agama || "Islam"]]);
          insertedCount++;
        });
      }

      getMuridListFromClassSheet_(sh).forEach((m, idx) => sh.getRange(m.rowIndex, 1).setValue(idx + 1));
    });

    CacheService.getScriptCache().remove("BELUM_PRESENSI_" + getTodayWIB_());
    return { success: true, message: `Sinkronisasi selesai: <strong>${updatedCount}</strong> data ditimpa (kolom tanggal tetap), <strong>${insertedCount}</strong> siswa baru ditambahkan.` };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function migrasiDataLama_(sourceSpreadsheetId, options) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const id = String(sourceSpreadsheetId || "").trim();
    if (!id) throw new Error("sourceSpreadsheetId wajib diisi.");

    const opt = Object.assign({
      dryRun: false,
      overwriteStudentMeta: true,
      mergeDateColumns: true,
      migrateAuxiliarySheets: true
    }, options || {});

    const srcSS = SpreadsheetApp.openById(id);
    const dstSS = getSpreadsheet_();
    if (srcSS.getId() === dstSS.getId()) {
      throw new Error("Spreadsheet sumber dan tujuan tidak boleh sama.");
    }

    const summary = {
      dryRun: opt.dryRun,
      sourceTitle: srcSS.getName(),
      targetTitle: dstSS.getName(),
      classesProcessed: 0,
      studentsUpdated: 0,
      studentsInserted: 0,
      dateCellsMerged: 0,
      auxiliaryRowsCopied: {},
      missingClassSheets: []
    };

    CLASSES_LIST.forEach(kelas => {
      const srcSh = srcSS.getSheetByName(kelas);
      if (!srcSh) {
        summary.missingClassSheets.push(kelas);
        return;
      }
      summary.classesProcessed++;

      const dstSh = ensureClassSheet_(kelas);
      const srcMurid = getMuridListFromClassSheet_(srcSh);
      const dstMurid = getMuridListFromClassSheet_(dstSh);

      const dstByNis = {};
      const dstByName = {};
      dstMurid.forEach(m => {
        const nk = normalizeNisKey_(m.nis);
        const nm = normalizeKey_(m.nama);
        if (nk) dstByNis[nk] = m;
        if (nm) dstByName[nm] = m;
      });

      const rowMapSrcToDst = {};
      const newStudents = [];

      srcMurid.forEach(sm => {
        const match =
          (normalizeNisKey_(sm.nis) && dstByNis[normalizeNisKey_(sm.nis)]) ||
          dstByName[normalizeKey_(sm.nama)];

        if (match) {
          rowMapSrcToDst[sm.rowIndex] = match.rowIndex;
          if (opt.overwriteStudentMeta && !opt.dryRun) {
            dstSh.getRange(match.rowIndex, 2, 1, 4).setValues([[
              sm.nis && sm.nis !== "-" ? sm.nis : match.nis,
              sm.nama,
              sm.jk || match.jk,
              sm.agama || match.agama || "Islam"
            ]]);
          }
          summary.studentsUpdated++;
        } else {
          newStudents.push(sm);
        }
      });

      if (newStudents.length) {
        const nextRowIndex = dstMurid.length
          ? dstMurid[dstMurid.length - 1].rowIndex + 1
          : DATA_START_ROW;

        newStudents.forEach((ns, idx) => {
          const targetRow = nextRowIndex + idx;
          rowMapSrcToDst[ns.rowIndex] = targetRow;
          if (!opt.dryRun) {
            const histStart = findHistorySectionStartRow_(dstSh);
            if (histStart > 0 && targetRow >= histStart - 1) {
              dstSh.insertRowBefore(histStart);
            }
            dstSh.getRange(targetRow, 1, 1, 5).setValues([[
              dstMurid.length + idx + 1,
              ns.nis || "-",
              ns.nama,
              ns.jk || "",
              ns.agama || "Islam"
            ]]);
          }
          summary.studentsInserted++;
        });
      }

      if (opt.mergeDateColumns && srcSh.getLastColumn() >= FIRST_DATE_COL) {
        const srcLastCol = srcSh.getLastColumn();
        const srcDateHeaders = srcSh
          .getRange(HEADER_ROW, FIRST_DATE_COL, 1, srcLastCol - FIRST_DATE_COL + 1)
          .getValues()[0];

        srcDateHeaders.forEach((hdrVal, offset) => {
          const tglStr = normalizeDateStr_(hdrVal);
          if (!/^\d{4}-\d{2}-\d{2}$/.test(tglStr)) return;

          const srcCol = FIRST_DATE_COL + offset;
          let dstCol = findDateColumnInClassSheet_(dstSh, tglStr);

          if (dstCol === -1 && !opt.dryRun) {
            const lastCol = dstSh.getLastColumn();
            dstCol = lastCol < FIRST_DATE_COL ? FIRST_DATE_COL : lastCol + 1;
            const p = tglStr.split("-");
            dstSh
              .getRange(HEADER_ROW, dstCol)
              .setValue(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])))
              .setNumberFormat("yyyy-mm-dd");
          }

          Object.keys(rowMapSrcToDst).forEach(srcRowStr => {
            const srcRow = Number(srcRowStr);
            const dstRow = rowMapSrcToDst[srcRow];
            const srcVal = String(srcSh.getRange(srcRow, srcCol).getValue() || "").trim();
            if (!srcVal) return;

            if (dstCol > 0) {
              const dstVal = String(dstSh.getRange(dstRow, dstCol).getValue() || "").trim();
              if (!dstVal) {
                if (!opt.dryRun) dstSh.getRange(dstRow, dstCol).setValue(srcVal);
                summary.dateCellsMerged++;
              }
            } else {
              summary.dateCellsMerged++;
            }
          });
        });
      }

      if (!opt.dryRun) {
        getMuridListFromClassSheet_(dstSh).forEach((m, i) => {
          dstSh.getRange(m.rowIndex, 1).setValue(i + 1);
        });
      }
    });

    if (opt.migrateAuxiliarySheets) {
      const auxConfigs = [
        { name: SHEET_NAMES.GURU, headers: ["NIP / NUPTK", "Nama Guru", "Jabatan / Mapel", "Kelas Wali"], keyCols: [1, 2] },
        { name: SHEET_NAMES.LIBUR, headers: ["Tanggal", "Kategori", "Keterangan"], keyCols: [0, 2] },
        { name: SHEET_NAMES.PELANGGARAN, headers: ["Tanggal", "Kelas", "Nama Murid", "Jenis Pelanggaran", "Poin", "Keterangan", "Pencatat"], keyCols: [0, 1, 2, 3] },
        { name: SHEET_NAMES.KITAB, headers: ["Tanggal", "Kelas", "NIS", "Nama Murid", "Agama", "Kitab Suci", "Surat / Kitab", "Mulai", "Selesai", "Jenis", "Catatan", "Pencatat"], keyCols: [0, 1, 3, 6, 7, 8] },
        { name: SHEET_NAMES.IBADAH, headers: ["Tanggal", "Kelas", "Nama Murid", "Agama", "L/P", "Kegiatan Ibadah", "Haid", "Status Kehadiran", "Pencatat"], keyCols: [0, 1, 2] },
        { name: SHEET_NAMES.LITNUM, headers: ["Kelas", "Nama Murid", "Aktif", "Nilai 1", "Nilai 2", "Nilai 3", "Pencatat", "Update"], keyCols: [0, 1] },
        { name: SHEET_NAMES.RENTANG, headers: ["Jenis", "Min", "Max", "Predikat"], keyCols: [0, 1, 2, 3] }
      ];

      auxConfigs.forEach(cfg => {
        const srcSh = srcSS.getSheetByName(cfg.name);
        if (!srcSh || srcSh.getLastRow() <= 1) {
          summary.auxiliaryRowsCopied[cfg.name] = 0;
          return;
        }
        const dstSh = ensureSheet_(cfg.name, cfg.headers);
        const existingKeys = new Set();
        if (dstSh.getLastRow() > 1) {
          dstSh.getRange(2, 1, dstSh.getLastRow() - 1, cfg.headers.length).getValues().forEach(r => {
            existingKeys.add(buildAuxKey_(r, cfg.keyCols));
          });
        }

        let copied = 0;
        const srcVals = srcSh.getRange(2, 1, srcSh.getLastRow() - 1, cfg.headers.length).getValues();
        srcVals.forEach(r => {
          if (r.every(c => String(c || "").trim() === "")) return;
          const rowCopy = r.slice();
          if (cfg.name === SHEET_NAMES.LIBUR || cfg.name === SHEET_NAMES.PELANGGARAN || cfg.name === SHEET_NAMES.KITAB || cfg.name === SHEET_NAMES.IBADAH) {
            rowCopy[0] = normalizeDateStr_(rowCopy[0]);
          }
          const k = buildAuxKey_(rowCopy, cfg.keyCols);
          if (!existingKeys.has(k)) {
            existingKeys.add(k);
            if (!opt.dryRun) dstSh.appendRow(rowCopy);
            copied++;
          }
        });
        summary.auxiliaryRowsCopied[cfg.name] = copied;
      });
    }

    if (!opt.dryRun) {
      CacheService.getScriptCache().remove("BELUM_PRESENSI_" + getTodayWIB_());
      appendLogAktivitas_(
        "Migrasi Data",
        "SEMUA KELAS",
        getTodayWIB_(),
        Session.getActiveUser().getEmail() || "Admin",
        JSON.stringify(summary)
      );
    }

    Logger.log(JSON.stringify(summary, null, 2));
    return { success: true, summary: summary };
  } catch (err) {
    Logger.log("ERROR MIGRASI: " + err.message);
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function buildAuxKey_(row, keyCols) {
  return keyCols.map(idx => {
    const v = row[idx];
    if (idx === 0 && /^\d{4}-\d{2}-\d{2}/.test(normalizeDateStr_(v))) {
      return normalizeDateStr_(v);
    }
    return normalizeKey_(v);
  }).join("__");
}

function jalankanMigrasiSekali() {
  const SOURCE_SPREADSHEET_ID = "1IT7T0HlRqa5qDGvcKLt0-_EUjwa0aq36CpHtF0Dv3Zc";
  return migrasiDataLama_(SOURCE_SPREADSHEET_ID, {
    dryRun: true,
    overwriteStudentMeta: true,
    mergeDateColumns: true,
    migrateAuxiliarySheets: true
  });
}
