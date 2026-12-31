// Dibuat otomatis dari Code.gs
export default function(SpreadsheetApp,LockService,CacheService,Session,Utilities,Logger,DocumentApp,DriveApp,UrlFetchApp,ScriptApp){
/**
 * APLIKASI MANAJEMEN RISIKO – Kabupaten Manggarai Barat
 * Perbup Pedoman Pengelolaan Risiko 2024
 * Ver 5.0 — Data Program APBD 2026 dari Excel Rekap Pergeseran Anggaran
 * ============================================================
 * SKEMA SHEET:
 *
 * MR_Users       : Username|Password|Nama_OPD|Role
 *
 * MR_Program(11) : ID_Program|Nama_OPD|Tahun|Kode|Nama|
 *                  Ind1|Tgt1|Ind2|Tgt2|Ind3|Tgt3  (3 IKU max di DB, lebih di OPD_DATA)
 *
 * MR_Kegiatan(8) : ID_Keg|ID_Program|Nama_OPD|Tahun|Kode|Nama|Indikator|Target
 *
 * MR_SubKeg(9)   : ID_Sub|ID_Keg|ID_Prg|Nama_OPD|Tahun|Kode|Nama|Indikator|Target
 *
 * MR_Konteks(19) : ID|Nama_OPD|Tahun|Periode|Urusan|Tujuan|Sasaran|
 *                  IKU_1..10|Target_IKU_1..10|Konteks|Tgl
 *                  (total 19 kolom: 7 tetap + 10 IKU + 10 Target + 2 akhir)
 *
 * MR_Master(27)  : [0]ID|[1]OPD|[2]Tahun|[3]Jenis|[4]Sasaran|[5]Indikator|
 *                  [6]Tahapan|[7]Kode|[8]Uraian|[9]Pemilik|[10]Sebab|
 *                  [11]Sumber|[12]CUC|[13]DampakAkibat|[14]Pihak|
 *                  [15]D|[16]K|[17]Skor|[18]Warna|[19]Prioritas|[20]Tingkat|
 *                  [21]ID_Sub|[22]Nama_Sub|[23]ID_Keg|[24]Nama_Keg|[25]ID_Prg|[26]Nama_Prg
 *
 * MR_Monitoring(19): [0]IDMon|[1]IDRisiko|[2]OPD|[3]Jenis|[4]Kode|[5]Uraian|
 *                    [6]Pemilik|[7]PengAda|[8]Celah|[9]RTP|[10]Target|
 *                    [11]D_Ev|[12]K_Ev|[13]Skor_Ev|[14]Warna_Ev|[15]Tingkat_Ev|
 *                    [16]Status|[17]Catatan|[18]TglUpdate
 *
 * MR_Evaluasi(26): [0]IDEval|[1]IDRisiko|[2]OPD|[3]JenisEval|[4]Kode|[5]Uraian|
 *                  [6]Pemilik|[7]Sebab|[8]Sumber|[9]CUC|[10]DampakAkibat|[11]Pihak|
 *                  [12]DLama|[13]KLama|[14]SkorLama|[15]ZonaLama|[16]RTPLama|[17]Alasan|
 *                  [18]DBaru|[19]KBaru|[20]SkorBaru|[21]ZonaBaru|[22]TingkatBaru|[23]RTPBaru|
 *                  [24]Status|[25]Tgl
 *
 * MR_KodeRisiko  : OPD|Tahun|Urutan|Kode_Risiko|Jenis|Keterangan  (auto-increment)
 * ============================================================
 */

var SH_USR = "MR_Users";
var SH_PRG = "MR_Program";
var SH_KEG = "MR_Kegiatan";
var SH_SUB = "MR_SubKeg";
// MR_Target_Tahunan — target/indikator per TAHUN untuk Program/Kegiatan/Sub
// Kegiatan. Dipisah dari struktur (nama/kode) supaya struktur TIDAK perlu
// digandakan tiap tahun (nama Program/Kegiatan/Sub Kegiatan jarang berubah),
// sementara target capaian (yang memang beda tiap tahun) tersimpan ringkas
// per-baris-per-tahun. Kolom: ID, ID_Ref, Jenis_Ref, Nama_OPD, Tahun,
// Indikator_1..10, Target_1..10.
var SH_TGT = "MR_Target_Tahunan";
var SH_KS  = "MR_Konteks";
// MR_Target_Tahunan_KS — target IKU & target Sasaran per TAHUN untuk
// Konteks Strategis. Dipisah dari struktur (Tujuan/Sasaran/IKU/Konteks)
// dengan alasan sama seperti MR_Target_Tahunan untuk Program/Kegiatan:
// nama Tujuan Strategis, Sasaran, dan IKU biasanya tetap sepanjang
// periode Renstra — yang beda tiap tahun cuma angka targetnya.
var SH_TGT_KS = "MR_Target_Tahunan_KS";
var SH_MAS = "MR_Master";
var SH_MON = "MR_Monitoring";
var SH_EVL = "MR_Evaluasi";
var SH_KOD = "MR_KodeRisiko";
var SH_KOM = "MR_Komunikasi";  // Form 8: Pengkomunikasian Kegiatan Pengendalian
var SH_PMT = "MR_Pemantauan";  // Form 9: Pemantauan Kegiatan Pengendalian

// ============================================================
// HELPER FUNCTIONS
// ============================================================
function H(sh, cols) {
  var r = sh.getRange(1, 1, 1, cols.length);
  r.setValues([cols])
   .setBackground("#0d2137")
   .setFontColor("#ffffff")
   .setFontWeight("bold")
   .setHorizontalAlignment("center");
  sh.setFrozenRows(1);
}

// Membaca data sheet (mulai baris 2) dan MEMAKSA SETIAP SEL menjadi
// string bersih, apapun format aslinya di Google Sheets (Number, Date,
// Currency, Automatic, dll). Ini menghilangkan kebutuhan mengubah sel
// manual ke "Plain Text" di spreadsheet — normalisasi dilakukan di sini,
// satu tempat, untuk SEMUA sheet dan SEMUA kolom sekaligus.
function RS(sh, numCols) {
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var actualCols = sh.getLastColumn();
  var readCols = actualCols > 0 ? actualCols : numCols;
  var data = sh.getRange(2, 1, last - 1, readCols).getValues();
  return data.map(function(row) {
    var clean = row.map(function(cell) { return S(cell); });
    while (clean.length < numCols) clean.push("");
    return clean;
  });
}

function S(v) {
  if (v == null || v === undefined) return "";
  if (v instanceof Date) return v.toLocaleDateString("id-ID");
  // Jika sel terbaca sebagai Number oleh Sheets (misal kolom kode/tahun
  // tersimpan dengan format Number, bukan Plain Text, setelah paste dari
  // Excel), pastikan tidak muncul notasi ilmiah / desimal mengambang
  // yang tidak diinginkan (mis. 2026 jangan jadi "2026.0000000001").
  if (typeof v === "number") {
    if (Number.isInteger(v)) return String(v);
    // Bulatkan ke 6 desimal lalu buang trailing zero agar tidak ada noise float
    var rounded = Math.round(v * 1e6) / 1e6;
    return String(rounded);
  }
  return String(v)
    .replace(/\u00A0/g, " ")     // non-breaking space (umum dari paste Excel/Word) -> spasi biasa
    .replace(/[\u200B-\u200D\uFEFF]/g, "") // zero-width space/BOM tersembunyi -> hapus
    .trim();
}

// Normalisasi nama OPD untuk perbandingan: trim, collapse spasi ganda,
// hapus karakter non-breaking space, lowercase. Mencegah data "hilang"
// karena perbedaan format spasi/kapitalisasi kecil antar sheet.
function NORM(v) {
  if (v == null || v === undefined) return "";
  return String(v)
    .replace(/\u00A0/g, " ")   // non-breaking space -> spasi biasa
    .replace(/\s+/g, " ")      // spasi ganda/tab/newline -> 1 spasi
    .trim()
    .toLowerCase();
}

function N(v) {
  if (v == null || v === undefined) return 0;
  var n = parseInt(String(v));
  return isNaN(n) ? 0 : n;
}

function TS() { return new Date().getTime(); }

// ============================================================
// PASTIKAN KOLOM ADA (migrasi ringan untuk spreadsheet yang sudah
// berjalan/sudah ada datanya). Dipakai supaya penambahan kolom baru
// seperti "Link_Bukti_Dukung" TIDAK mengharuskan initDatabase() ulang
// (yang akan menghapus semua data lama). Jika header di kolom target
// belum sesuai, header itu akan ditulis/diperbaiki di tempat.
// ============================================================
function pastikanKolom(sh, colIndex1Based, headerName) {
  try {
    var headerCell = sh.getRange(1, colIndex1Based);
    if (S(headerCell.getValue()) !== headerName) {
      headerCell.setValue(headerName);
    }
  } catch(e) {}
}

// ============================================================
// MATRIKS NON-LINEAR (Perbup Mabar 2024)
// ============================================================
var MX = {
  5:{1:9, 2:15,3:18,4:23,5:25},
  4:{1:6, 2:12,3:16,4:19,5:24},
  3:{1:4, 2:10,3:14,4:17,5:22},
  2:{1:2, 2:7, 3:11,4:13,5:21},
  1:{1:1, 2:3, 3:5, 4:8, 5:20}
};

function HR(d, k) {
  d = Math.max(1, Math.min(5, N(d) || 3));
  k = Math.max(1, Math.min(5, N(k) || 3));
  var s = MX[k][d];
  var w, p, t;
  if      (s >= 20) { w="merah";  p="Ya";    t="Sangat Tinggi"; }
  else if (s >= 16) { w="orange"; p="Ya";    t="Tinggi"; }
  else if (s >= 12) { w="kuning"; p="Ya";    t="Sedang"; }
  else if (s >= 6)  { w="hijau";  p="Tidak"; t="Rendah"; }
  else              { w="biru";   p="Tidak"; t="Sangat Rendah"; }
  return { skor:s, warna:w, prioritas:p, tingkat:t };
}

// ============================================================
// INISIALISASI DATABASE
// ============================================================
function initDatabase() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var tmp = ss.insertSheet("__tmp__");

  ss.getSheets().forEach(function(sh) {
    if (sh.getName() !== "__tmp__") {
      try { ss.deleteSheet(sh); } catch(e) {}
    }
  });

  // MR_Users — semua 42 OPD + 2 admin
  var su = ss.insertSheet(SH_USR);
  H(su, ["Username","Password","Nama_OPD","Role"]);
  [
    ["admin",                    "admin123",  "Inspektorat Daerah Manggarai Barat",                               "Admin"],
    ["sekda",                    "sekda123",  "Sekretariat Daerah",                                               "OPD"],
    ["inspektorat",              "opd123",    "Inspektorat",                                                       "OPD"],
    ["pendidikan_kepemudaan_dan","opd123",    "Dinas Pendidikan, Kepemudaan dan Olahraga",                        "OPD"],
    ["kesehatan",                "opd123",    "Dinas Kesehatan",                                                   "OPD"],
    ["sumber_daya_air_bina_marg","opd123",    "Dinas Sumber Daya Air, Bina Marga dan Bina Konstruksi",            "OPD"],
    ["cipta_karya__tata_ruang_p","opd123",    "Dinas Cipta Karya,  Tata Ruang, Perumahan dan Kawasan Permukiman", "OPD"],
    ["satpolpp",                 "opd123",    "Satuan Polisi Pamong Praja",                                        "OPD"],
    ["badan_penanggulangan_benc","opd123",    "Badan Penanggulangan Bencana Daerah",                              "OPD"],
    ["sosial_pemberdayaan_perem","opd123",    "Dinas Sosial, Pemberdayaan Perempuan dan Perlidungan Anak",        "OPD"],
    ["tenaga_kerja_transmigrasi","opd123",    "Dinas Tenaga Kerja, Transmigrasi, Koperasi dan UKM",              "OPD"],
    ["ketahanan_pangan_dan_peri","opd123",    "Dinas Ketahanan Pangan dan Perikanan",                             "OPD"],
    ["lingkungan_hidup_dan_pert","opd123",    "Dinas Lingkungan Hidup dan Pertanahan",                            "OPD"],
    ["kependudukan_dan_pencatat","opd123",    "Dinas Kependudukan dan Pencatatan Sipil",                          "OPD"],
    ["pemberdayaan_masyarakat_d","opd123",    "Dinas Pemberdayaan Masyarakat dan Desa",                           "OPD"],
    ["pengendalian_penduduk_dan","opd123",    "Dinas Pengendalian Penduduk dan Keluarga Berencana",               "OPD"],
    ["perhubungan",              "opd123",    "Dinas Perhubungan",                                                 "OPD"],
    ["komunikasi_dan_informatik","opd123",    "Dinas Komunikasi dan Informatika",                                  "OPD"],
    ["penanaman_modal_dan_pelay","opd123",    "Dinas Penanaman Modal dan Pelayanan Terpadu Satu Pintu",           "OPD"],
    ["kearsipan_dan_perpustakaa","opd123",    "Dinas Kearsipan dan Perpustakaan",                                  "OPD"],
    ["pariwisata_ekonomi_kreati","opd123",    "Dinas Pariwisata, Ekonomi Kreatif dan Kebudayaan",                 "OPD"],
    ["tanaman_pangan_hortikultu","opd123",    "Dinas Tanaman Pangan, Hortikultura dan Perkebunan",                "OPD"],
    ["peternakan_dan_kesehatan_","opd123",    "Dinas Peternakan dan Kesehatan Hewan",                             "OPD"],
    ["perdagangan_dan_perindust","opd123",    "Dinas Perdagangan dan Perindustrian",                              "OPD"],
    ["sekret_dprd",              "opd123",    "Sekretariat DPRD",                                                  "OPD"],
    ["badan_perencanaan_pembang","opd123",    "Badan Perencanaan Pembangunan Daerah",                             "OPD"],
    ["badan_keuangan_dan_aset_d","opd123",    "Badan Keuangan dan Aset Daerah",                                   "OPD"],
    ["badan_pendapatan_daerah",  "opd123",    "Badan Pendapatan Daerah",                                          "OPD"],
    ["badan_kepegawaian_dan_pen","opd123",    "Badan Kepegawaian dan Pengembangan Sumber Daya Manusia Daerah",   "OPD"],
    ["badan_riset_dan_inovasi_d","opd123",    "Badan Riset dan Inovasi Daerah",                                   "OPD"],
    ["kec_komodo",               "opd123",    "Kecamatan Komodo",                                                  "OPD"],
    ["kec_boleng",               "opd123",    "Kecamatan Boleng",                                                  "OPD"],
    ["kec_mbeliling",            "opd123",    "Kecamatan Mbeliling",                                               "OPD"],
    ["kec_sano_nggoang",         "opd123",    "Kecamatan Sano Nggoang",                                            "OPD"],
    ["kec_lembor",               "opd123",    "Kecamatan Lembor",                                                  "OPD"],
    ["kec_welak",                "opd123",    "Kecamatan Welak",                                                   "OPD"],
    ["kec_lembor_selatan",       "opd123",    "Kecamatan Lembor Selatan",                                         "OPD"],
    ["kec_kuwus",                "opd123",    "Kecamatan Kuwus",                                                   "OPD"],
    ["kec_macang_pacar",         "opd123",    "Kecamatan Macang Pacar",                                            "OPD"],
    ["kec_ndoso",                "opd123",    "Kecamatan Ndoso",                                                   "OPD"],
    ["kec_kuwus_barat",          "opd123",    "Kecamatan Kuwus Barat",                                             "OPD"],
    ["kec_pacar",                "opd123",    "Kecamatan Pacar",                                                   "OPD"],
    ["badan_kesatuan_bangsa_dan","opd123",    "Badan Kesatuan Bangsa dan Politik",                                 "OPD"],
    ["rsud_komodo",               "opd123",    "Rumah Sakit Umum Daerah Komodo",                                   "OPD"]
  ].forEach(function(r) { su.appendRow(r); });

  // MR_Program — mendukung hingga 10 Indikator Kinerja Program + Target,
  // sesuai kebutuhan OPD yang punya banyak indikator per program.
  var sp = ss.insertSheet(SH_PRG);
  H(sp, ["ID_Program","Nama_OPD","Tahun","Kode_Program","Nama_Program",
         "Indikator_1","Target_1","Indikator_2","Target_2","Indikator_3","Target_3",
         "Indikator_4","Target_4","Indikator_5","Target_5","Indikator_6","Target_6",
         "Indikator_7","Target_7","Indikator_8","Target_8","Indikator_9","Target_9",
         "Indikator_10","Target_10"]);

  // MR_Kegiatan
  // MR_Kegiatan — mendukung hingga 5 Indikator Kinerja Kegiatan + Target
  var sk = ss.insertSheet(SH_KEG);
  H(sk, ["ID_Kegiatan","ID_Program","Nama_OPD","Tahun",
         "Kode_Kegiatan","Nama_Kegiatan",
         "Indikator_1","Target_1","Indikator_2","Target_2","Indikator_3","Target_3",
         "Indikator_4","Target_4","Indikator_5","Target_5"]);

  // MR_SubKeg — mendukung hingga 5 Indikator Kinerja Sub Kegiatan + Target
  var ss2 = ss.insertSheet(SH_SUB);
  H(ss2, ["ID_SubKeg","ID_Kegiatan","ID_Program","Nama_OPD","Tahun",
          "Kode_SubKeg","Nama_SubKeg",
          "Indikator_1","Target_1","Indikator_2","Target_2","Indikator_3","Target_3",
          "Indikator_4","Target_4","Indikator_5","Target_5"]);

  // MR_Konteks — 19 kolom, mendukung 10 IKU
  // MR_Konteks — 84 kolom:
  //   0-6  : ID, Nama_OPD, Tahun, Periode, Urusan, Tujuan_Strategis, Sasaran_Strategis (ringkasan)
  //   7-16 : IKU_1..10
  //   17-26: Target_IKU_1..10
  //   27-28: Konteks_Uraian, Tgl_Ttd
  //   29-33: Sasaran_1..5
  //   34-58: Ind_S1_1..Ind_S5_5  (5 sasaran × 5 indikator = 25)
  //   59-83: Tgt_S1_1..Tgt_S5_5  (5 sasaran × 5 target   = 25)
  var sks = ss.insertSheet(SH_KS);
  H(sks, ["ID","Nama_OPD","Tahun","Periode","Urusan","Tujuan_Strategis","Sasaran_Strategis",
          "IKU_1","IKU_2","IKU_3","IKU_4","IKU_5","IKU_6","IKU_7","IKU_8","IKU_9","IKU_10",
          "Target_IKU_1","Target_IKU_2","Target_IKU_3","Target_IKU_4","Target_IKU_5",
          "Target_IKU_6","Target_IKU_7","Target_IKU_8","Target_IKU_9","Target_IKU_10",
          "Konteks_Uraian","Tgl_Ttd",
          "Sasaran_1","Sasaran_2","Sasaran_3","Sasaran_4","Sasaran_5",
          "Ind_S1_1","Ind_S1_2","Ind_S1_3","Ind_S1_4","Ind_S1_5",
          "Ind_S2_1","Ind_S2_2","Ind_S2_3","Ind_S2_4","Ind_S2_5",
          "Ind_S3_1","Ind_S3_2","Ind_S3_3","Ind_S3_4","Ind_S3_5",
          "Ind_S4_1","Ind_S4_2","Ind_S4_3","Ind_S4_4","Ind_S4_5",
          "Ind_S5_1","Ind_S5_2","Ind_S5_3","Ind_S5_4","Ind_S5_5",
          "Tgt_S1_1","Tgt_S1_2","Tgt_S1_3","Tgt_S1_4","Tgt_S1_5",
          "Tgt_S2_1","Tgt_S2_2","Tgt_S2_3","Tgt_S2_4","Tgt_S2_5",
          "Tgt_S3_1","Tgt_S3_2","Tgt_S3_3","Tgt_S3_4","Tgt_S3_5",
          "Tgt_S4_1","Tgt_S4_2","Tgt_S4_3","Tgt_S4_4","Tgt_S4_5",
          "Tgt_S5_1","Tgt_S5_2","Tgt_S5_3","Tgt_S5_4","Tgt_S5_5"]);

  // MR_Master (27 kolom)
  var sm = ss.insertSheet(SH_MAS);
  H(sm, ["ID_Risiko","Nama_OPD","Tahun","Jenis_Risiko","Sasaran","Indikator",
         "Tahapan","Kode_Risiko","Uraian_Risiko","Pemilik_Risiko","Sebab",
         "Sumber_Risiko","Control_CUC","Dampak_Akibat","Pihak_Terkena",
         "Skala_D","Skala_K","Skor_Risiko","Warna_Zona","Status_Prioritas","Tingkat_Risiko",
         "ID_SubKeg","Nama_SubKeg","ID_Kegiatan","Nama_Kegiatan","ID_Program","Nama_Program",
         "Tingkat_Kode","Kode_Urusan","Status_Siklus","Jumlah_Evaluasi","Carry_Dari_ID"]);

  // MR_Monitoring — sesuai Form 10 Lampiran Perbup ("Pencatatan Kejadian
  // Risiko dan Pelaksanaan RTP"). Kolom 1-19 adalah skema dasar yang sudah
  // ada; kolom 20-26 ditambahkan untuk mendukung pencatatan Kejadian Risiko,
  // Rencana/Realisasi Waktu Pelaksanaan RTP, dan Status Efektivitas RTP
  // secara eksplisit (Sudah Dilaksanakan-Efektif / Belum Efektif / dst).
  // Kolom 27-28 ditambahkan sesuai Form 7 Lampiran Perbup ("RTP atas
  // Pengendalian yang sudah ada"): Pemilik/Penanggung Jawab RTP (bisa
  // berbeda dari Pemilik Risiko, mis. "Kepala Daerah cq. Ka BKD") dan
  // Target Waktu Penyelesaian RTP.
  var sn = ss.insertSheet(SH_MON);
  H(sn, ["ID_Mon","ID_Risiko","Nama_OPD","Jenis_Risiko","Kode_Risiko",
         "Uraian_Risiko","Pemilik_Risiko","Pengendalian_Ada","Celah_Kelemahan",
         "Rencana_RTP","Target_Waktu","Skala_D_Eval","Skala_K_Eval",
         "Skor_Eval","Warna_Eval","Tingkat_Eval","Status_Mitigasi","Catatan","Tgl_Update",
         "Tgl_Kejadian","Sebab_Kejadian","Dampak_Kejadian",
         "Rencana_Waktu_RTP","Realisasi_Waktu_RTP","Status_Efektivitas_RTP","Keterangan_Efektivitas",
         "Penanggung_Jawab_RTP","Target_Waktu_Penyelesaian","Link_Bukti_Dukung"]);

  // MR_Evaluasi (26 kolom)
  var se = ss.insertSheet(SH_EVL);
  H(se, ["ID_Eval","ID_Risiko","Nama_OPD","Jenis_Eval","Kode_Risiko",
         "Uraian_Risiko","Pemilik_Risiko","Sebab","Sumber","CUC","Dampak_Akibat","Pihak",
         "Skala_D_Lama","Skala_K_Lama","Skor_Lama","Zona_Lama","RTP_Lama","Alasan",
         "Skala_D_Baru","Skala_K_Baru","Skor_Baru","Zona_Baru","Tingkat_Baru",
         "RTP_Baru","Status_Eval","Tgl_Eval"]);

  // MR_KodeRisiko — sheet format kode risiko auto-increment
  var skr = ss.insertSheet(SH_KOD);
  H(skr, ["Nama_OPD","Tahun","Urutan","Kode_Risiko","Jenis","Keterangan","Tgl_Generate"]);
  // Tambah contoh format kode
  skr.appendRow(["CONTOH","2026",1,"RSP.26.01.00.01","RSP","Format: [Tingkat].[Tahun 2dgt].[Urusan 2dgt].[KodeOPD 2dgt].[Urutan 2dgt] — sesuai Form 3.b Lampiran Perbup MR Mabar 2024",new Date()]);
  skr.appendRow(["CONTOH","2026",1,"RSO.26.01.06.01","RSO","Risiko Strategis Perangkat Daerah (cth: urusan 01=Wajib Dasar, OPD ke-06)",new Date()]);
  skr.appendRow(["CONTOH","2026",1,"ROO.26.02.08.13","ROO","Risiko Operasional Perangkat Daerah (cth: urusan 02=Wajib Bukan Dasar, OPD ke-08)",new Date()]);

  // MR_Komunikasi — Form 8: "Rencana dan Realisasi atas Pengkomunikasian
  // atas Kegiatan Pengendalian yang Dibangun". Mencatat bagaimana suatu
  // kegiatan pengendalian (RTP) dikomunikasikan ke pihak terkait.
  var skom = ss.insertSheet(SH_KOM);
  H(skom, ["ID_Kom","ID_Risiko","Nama_OPD","Tahun","Kode_Risiko",
           "Kegiatan_Pengendalian","Media_Sarana","Penyedia_Informasi","Penerima_Informasi",
           "Rencana_Waktu","Realisasi_Waktu","Keterangan","Tgl_Update","Link_Bukti_Dukung"]);

  // MR_Pemantauan — Form 9: "Rencana dan Realisasi atas Pengkomunikasian
  // atas Kegiatan Pengendalian Intern yang Dibutuhkan". Mencatat rencana
  // pemantauan terhadap pelaksanaan suatu kegiatan pengendalian.
  var spmt = ss.insertSheet(SH_PMT);
  H(spmt, ["ID_Pmt","ID_Risiko","Nama_OPD","Tahun","Kode_Risiko",
           "Kegiatan_Pengendalian","Bentuk_Metode_Pemantauan","Penanggung_Jawab_Pemantauan",
           "Rencana_Waktu","Realisasi_Waktu","Keterangan","Tgl_Update","Link_Bukti_Dukung"]);

  try { ss.deleteSheet(tmp); } catch(e) {}

  // Set SEMUA kolom di SEMUA sheet data sebagai Plain Text sejak awal
  // (sampai baris 2000 ke depan), supaya Google Sheets tidak pernah
  // menafsirkan ulang isi sel sebagai Number/Date/Currency — baik saat
  // ditulis oleh aplikasi maupun saat data di-paste manual oleh user.
  [sp, sk, ss2, sks, sm, sn, se, skr, su].forEach(function(sh) {
    try {
      var lastCol = Math.max(sh.getLastColumn(), sh.getMaxColumns());
      sh.getRange(2, 1, 2000, lastCol).setNumberFormat("@");
    } catch(e) {}
  });
  SpreadsheetApp.flush();

  return "OK: Database berhasil dibuat. " + (su.getLastRow()-1) + " akun pengguna tersedia. " +
         "Semua kolom sudah diformat Plain Text agar data selalu terbaca dengan benar. " +
         "Login dengan akun yang tercantum di sheet MR_Users.";
}

// ============================================================
// GENERATE KODE RISIKO AUTO-INCREMENT
// ============================================================
// ============================================================
// GENERATE KODE RISIKO AUTO-INCREMENT
// Format: [Tingkat].[Tahun 2digit].[Kode OPD 2digit].[Urutan 2digit]
//   Tingkat: RSP = Risiko Strategis Pemda
//            RSO = Risiko Strategis OPD
//            ROO = Risiko Operasional OPD
//   Contoh : RSP.19.01.01 / RSO.19.05.01 / ROO.26.25.13
//   Urutan berjalan per kombinasi Tingkat+Tahun+OPD, reset tiap tahun.
// ============================================================
// ============================================================
// GENERATE KODE RISIKO — DETEKSI OTOMATIS DARI KODE TERAKHIR
// Format: [Tingkat].[Tahun 2digit].[Kode OPD 2digit].[Urutan 2digit]
//   Tingkat: RSP = Risiko Strategis Pemda
//            RSO = Risiko Strategis OPD
//            ROO = Risiko Operasional OPD
//   Contoh : RSP.19.01.01 / RSO.19.05.01 / ROO.26.25.13
//
// CARA KERJA (mendukung input manual pertama kali):
//   1. Cari SEMUA kode risiko yang sudah ada di MR_Master untuk
//      kombinasi Tingkat+Tahun+OPD ini (parsing toleran: regex angka
//      di posisi terakhir setelah titik, bukan exact string match).
//   2. Jika ditemukan kode sebelumnya -> urutan berikutnya = max+1.
//   3. Jika BELUM ADA kode sama sekali -> kembalikan null, sehingga
//      frontend akan memperbolehkan OPD mengisi kode PERTAMA secara
//      manual. Setelah kode pertama itu tersimpan, generate berikutnya
//      otomatis akan terdeteksi dan melanjutkan urutannya.
// ============================================================
// ============================================================
// GENERATE KODE RISIKO — sesuai Form 3.b Lampiran Perbup MR Mabar 2024
// Format resmi: [Tingkat].[Tahun 2dgt].[Urusan 2dgt].[Kode OPD 2dgt].[Urutan 2dgt]
//   Tingkat : RSP = Risiko Strategis Pemda
//             RSO = Risiko Strategis Perangkat Daerah
//             ROO = Risiko Operasional Perangkat Daerah
//   Urusan  : 01 = Wajib Pelayanan Dasar | 02 = Wajib Bukan Pelayanan Dasar
//             03 = Pilihan | 04 = Fungsi Penunjang
//   Kode OPD: nomor urut akun OPD di sheet MR_Users (baris ke berapa
//             di antara akun ber-Role "OPD"), konsisten & otomatis.
//   Contoh  : RSP.19.01.01.01 / RSO.19.01.05.01 / ROO.19.02.05.13
//
// CARA KERJA (mendukung input manual pertama kali):
//   1. Cari SEMUA kode risiko yang sudah ada di MR_Master untuk
//      kombinasi Tingkat+Tahun+Urusan+OPD ini (parsing toleran: regex
//      angka di posisi terakhir setelah titik, bukan exact string match).
//   2. Jika ditemukan kode sebelumnya -> urutan berikutnya = max+1.
//   3. Jika BELUM ADA kode sama sekali -> kembalikan null, sehingga
//      frontend akan memperbolehkan OPD mengisi kode PERTAMA secara
//      manual. Setelah kode pertama itu tersimpan, generate berikutnya
//      otomatis akan terdeteksi dan melanjutkan urutannya.
// ============================================================
function generateKodeRisiko(opd, tingkat, tahun, urusan) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var ss  = SpreadsheetApp.getActiveSpreadsheet();
    var shm = ss.getSheetByName(SH_MAS);
    if (!shm) { lock.releaseLock(); return null; }

    tingkat = S(tingkat);
    if (["RSP","RSO","ROO"].indexOf(tingkat) === -1) tingkat = "ROO";

    // Normalisasi kode urusan: pastikan selalu 2 digit, apa pun bentuk
    // input aslinya (mis. "4" dari sel yang sempat tersimpan sebagai
    // Number akan dipadkan jadi "04", bukan salah fallback ke default).
    urusan = S(urusan).replace(/\D/g, "").padStart(2, "0").slice(-2);
    if (["01","02","03","04"].indexOf(urusan) === -1) urusan = "04";

    // Kode OPD 2 digit — TETAP sesuai tabel resmi Perbup (Form 3.b), tidak
    // dihitung dari urutan baris MR_Users. Ini memastikan kode yang
    // di-generate sistem SELALU sama persis dengan yang diketik manual
    // oleh OPD untuk kode pertama, sehingga kode kedua dst dapat terdeteksi
    // dan melanjutkan urutan dengan benar.
    var opdCode = (tingkat === "RSP") ? "01" : getKodeOpdResmi(opd);

    var thnStr = String(tahun).slice(-2);
    var prefixCari = tingkat + "." + thnStr + "." + urusan + "." + opdCode + ".";

    // Cari urutan tertinggi yang sudah dipakai untuk prefix ini, dengan
    // parsing TOLERAN: terima kode yang ditulis manual dalam berbagai
    // variasi spasi/kapitalisasi, selama pola dasarnya cocok.
    var rows = RS(shm, 32);
    var maxUrutan = 0;
    var found = false;
    rows.forEach(function(r) {
      if (!S(r[0])) return; // baris kosong
      var kodeBaris = S(r[7]); // Kode_Risiko
      if (!kodeBaris) return;
      var kodeNorm = kodeBaris.toUpperCase().replace(/\s+/g, "");
      var prefixNorm = prefixCari.toUpperCase().replace(/\s+/g, "");
      if (kodeNorm.indexOf(prefixNorm) === 0) {
        found = true;
        // Ambil angka di bagian paling akhir setelah titik terakhir
        var m = kodeNorm.match(/(\d+)$/);
        if (m) {
          var n = parseInt(m[1], 10);
          if (!isNaN(n) && n > maxUrutan) maxUrutan = n;
        }
      }
    });

    if (!found) {
      // Belum ada kode sama sekali untuk kombinasi ini -> biarkan
      // OPD mengisi kode PERTAMA secara manual.
      lock.releaseLock();
      return null;
    }

    var urutan    = maxUrutan + 1;
    var urutanStr = String(urutan).padStart(2, "0");
    var kode = tingkat + "." + thnStr + "." + urusan + "." + opdCode + "." + urutanStr;

    lock.releaseLock();
    return kode;
  } catch(e) {
    try { lock.releaseLock(); } catch(e2) {}
    return null;
  }
}

// Mengembalikan daftar kode urusan (01-04) yang relevan untuk OPD
// tertentu, sesuai data Rekap APBD 2026 dipetakan ke 4 kategori Perbup.
// Dipakai frontend untuk dropdown pilihan urusan saat OPD lintas-urusan.
function getUrusanOPD(opd) {
  var kodes = OPD_URUSAN[opd];
  if (!kodes) {
    // fallback toleran nama (spasi/kapitalisasi)
    for (var key in OPD_URUSAN) {
      if (NORM(key) === NORM(opd)) { kodes = OPD_URUSAN[key]; break; }
    }
  }
  var labelMap = {
    "01": "01 - Urusan Wajib Pelayanan Dasar",
    "02": "02 - Urusan Wajib Bukan Pelayanan Dasar",
    "03": "03 - Urusan Pilihan",
    "04": "04 - Urusan Pemerintah Fungsi Penunjang"
  };
  var hasil = (kodes || ["04"]).map(function(k) {
    return { kode: k, label: labelMap[k] || k };
  });
  return hasil;
}

// ============================================================
// GET DAFTAR KODE RISIKO PER OPD
// ============================================================
function getKodeRisikoList(opd, tahun) {
  try {
    var skr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KOD);
    if (!skr) return [];
    var rows = RS(skr, 7);
    return rows.filter(function(r) {
      return S(r[0]) === S(opd) && (tahun ? S(r[1]) === S(tahun) : true) && S(r[0]) !== "CONTOH";
    }).map(function(r) {
      return { urutan: N(r[2]), kode: S(r[3]), jenis: S(r[4]), ket: S(r[5]) };
    });
  } catch(e) { return []; }
}

// ============================================================
// LOGIN
// ============================================================
function loginUser(u, pw) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return { ok:false, msg:"Database belum dibuat. Jalankan initDatabase() dulu." };
    var rows = RS(sh, 4);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(u) && S(rows[i][1]) === S(pw)) {
        return { ok:true, username:S(rows[i][0]), opd:S(rows[i][2]), role:S(rows[i][3]) };
      }
    }
    return { ok:false, msg:"Username atau password salah." };
  } catch(e) {
    return { ok:false, msg:"Error login: " + e.message };
  }
}

// ============================================================
// GANTI PASSWORD — bisa dipakai semua role (Admin & OPD). Mewajibkan
// password lama benar dulu sebagai verifikasi sebelum diganti.
// ============================================================
function gantiPassword(username, passwordLama, passwordBaru) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return { ok:false, msg:"Sheet pengguna tidak ditemukan." };

    if (!S(passwordBaru)) return { ok:false, msg:"Password baru wajib diisi." };
    if (S(passwordBaru).length < 5) return { ok:false, msg:"Password baru minimal 5 karakter." };
    if (S(passwordBaru) === S(passwordLama)) return { ok:false, msg:"Password baru tidak boleh sama dengan password lama." };

    var rows = RS(sh, 4);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(username)) {
        if (S(rows[i][1]) !== S(passwordLama)) {
          return { ok:false, msg:"Password lama yang Anda masukkan salah." };
        }
        sh.getRange(i + 2, 2, 1, 1).setValue(S(passwordBaru));
        sh.getRange(i + 2, 2, 1, 1).setNumberFormat("@");
        SpreadsheetApp.flush();
        return { ok:true, msg:"Password berhasil diganti. Gunakan password baru untuk login berikutnya." };
      }
    }
    return { ok:false, msg:"Akun pengguna tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// MANAJEMEN PENGGUNA — KHUSUS ADMIN
// CRUD akun di sheet MR_Users (Username|Password|Nama_OPD|Role).
// Password TIDAK pernah dikirim ke client saat listing, hanya saat
// admin melakukan reset (di-generate/di-input baru, bukan dibaca).
// ============================================================
function getDaftarPenggunaAdmin() {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return [];
    return RS(sh, 4).filter(function(r){ return S(r[0]); }).map(function(r) {
      return { username: S(r[0]), opd: S(r[2]), role: S(r[3]) };
    });
  } catch(e) { return []; }
}

function tambahPenggunaAdmin(username, password, opd, role) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    username = S(username).trim(); password = S(password).trim();
    opd = S(opd).trim(); role = S(role).trim();
    if (!username) return { ok:false, msg:"Username wajib diisi." };
    if (!password || password.length < 5) return { ok:false, msg:"Password wajib diisi, minimal 5 karakter." };
    if (["Admin","OPD"].indexOf(role) === -1) return { ok:false, msg:"Role harus Admin atau OPD." };
    if (role === "OPD" && !opd) return { ok:false, msg:"Nama OPD wajib diisi untuk akun ber-role OPD." };

    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return { ok:false, msg:"Sheet pengguna tidak ditemukan." };
    var rows = RS(sh, 4);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]).toLowerCase() === username.toLowerCase()) {
        return { ok:false, msg:"Username '" + username + "' sudah dipakai. Gunakan username lain." };
      }
    }
    sh.appendRow([username, password, opd, role]);
    sh.getRange(sh.getLastRow(), 2, 1, 1).setNumberFormat("@");
    SpreadsheetApp.flush();
    return { ok:true, msg:"Akun '" + username + "' berhasil dibuat." };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

function ubahPenggunaAdmin(username, opdBaru, roleBaru) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    username = S(username).trim(); opdBaru = S(opdBaru).trim(); roleBaru = S(roleBaru).trim();
    if (["Admin","OPD"].indexOf(roleBaru) === -1) return { ok:false, msg:"Role harus Admin atau OPD." };
    if (roleBaru === "OPD" && !opdBaru) return { ok:false, msg:"Nama OPD wajib diisi untuk akun ber-role OPD." };

    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return { ok:false, msg:"Sheet pengguna tidak ditemukan." };
    var rows = RS(sh, 4);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === username) {
        if (S(rows[i][3]) === "Admin" && roleBaru === "OPD") {
          var jmlAdmin = rows.filter(function(r){ return S(r[3]) === "Admin"; }).length;
          if (jmlAdmin <= 1) return { ok:false, msg:"Tidak bisa mengubah role — ini satu-satunya akun Admin yang tersisa." };
        }
        sh.getRange(i + 2, 3, 1, 2).setValues([[opdBaru, roleBaru]]);
        SpreadsheetApp.flush();
        return { ok:true, msg:"Akun '" + username + "' berhasil diperbarui." };
      }
    }
    return { ok:false, msg:"Akun pengguna tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

function resetPasswordAdmin(username, passwordBaru) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    username = S(username).trim(); passwordBaru = S(passwordBaru).trim();
    if (!passwordBaru || passwordBaru.length < 5) return { ok:false, msg:"Password baru wajib diisi, minimal 5 karakter." };
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return { ok:false, msg:"Sheet pengguna tidak ditemukan." };
    var rows = RS(sh, 4);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === username) {
        sh.getRange(i + 2, 2, 1, 1).setValue(passwordBaru);
        sh.getRange(i + 2, 2, 1, 1).setNumberFormat("@");
        SpreadsheetApp.flush();
        return { ok:true, msg:"Password akun '" + username + "' berhasil direset." };
      }
    }
    return { ok:false, msg:"Akun pengguna tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

function hapusPenggunaAdmin(username, usernamePenghapus) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    username = S(username).trim();
    if (username === S(usernamePenghapus).trim()) {
      return { ok:false, msg:"Tidak bisa menghapus akun yang sedang Anda pakai untuk login." };
    }
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return { ok:false, msg:"Sheet pengguna tidak ditemukan." };
    var rows = RS(sh, 4);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === username) {
        if (S(rows[i][3]) === "Admin") {
          var jmlAdmin = rows.filter(function(r){ return S(r[3]) === "Admin"; }).length;
          if (jmlAdmin <= 1) return { ok:false, msg:"Tidak bisa menghapus — ini satu-satunya akun Admin yang tersisa." };
        }
        sh.deleteRow(i + 2);
        SpreadsheetApp.flush();
        return { ok:true, msg:"Akun '" + username + "' berhasil dihapus." };
      }
    }
    return { ok:false, msg:"Akun pengguna tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// GET DAFTAR OPD (untuk Admin melihat semua)
// ============================================================
function getDaftarOPD() {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (!sh) return [];
    // Khusus akun ber-Role "OPD" — akun Admin (mis. "Inspektorat Daerah
    // Manggarai Barat") sengaja TIDAK dimasukkan karena daftar ini dipakai
    // untuk rekap/monitoring yang seharusnya hanya berisi OPD, bukan admin.
    return RS(sh, 4)
      .filter(function(r) { return S(r[3]) === "OPD"; })
      .map(function(r) { return S(r[2]); })
      .filter(function(v) { return v; });
  } catch(e) { return []; }
}

// ============================================================
// Set nama OPD (Role === "OPD") ternormalisasi, dipakai untuk menyaring
// baris data supaya akun Admin (mis. "Inspektorat Daerah Manggarai Barat")
// tidak pernah ikut masuk ke rekap yang seharusnya khusus OPD.
// Di-cache per eksekusi (skrip cache 5 menit) supaya tidak baca ulang
// MR_Users berkali-kali dalam rentetan pemanggilan rekap admin.
// ============================================================
function getOpdRoleSet_() {
  try {
    var cache = CacheService.getScriptCache();
    var cached = cache.get("OPD_ROLE_SET_V1");
    if (cached) return JSON.parse(cached);
  } catch(e) {}

  var set = {};
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_USR);
    if (sh) {
      RS(sh, 4).forEach(function(r) {
        if (S(r[3]) === "OPD" && S(r[2])) set[NORM(r[2])] = true;
      });
    }
  } catch(e) {}

  try { CacheService.getScriptCache().put("OPD_ROLE_SET_V1", JSON.stringify(set), 300); } catch(e) {}
  return set;
}

// ============================================================
// REKAP SEMUA OPD — KHUSUS ADMIN
// Mengambil SEMUA risiko dari MR_Master (lintas OPD), dikelompokkan
// per OPD, dihitung rata-rata skor Strategis/Operasional/Total, jumlah
// per zona, dan status siklus. Dipakai Admin Dashboard untuk tampilan
// command-center lintas OPD dalam satu tahun tertentu.
// ============================================================
function getRekapSemuaOPD(tahun) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var su = ss.getSheetByName(SH_USR);
    if (!sm || !su) return [];

    var tahunFilter = S(tahun);
    var statusDiterima = { "Diterima":1, "Diterima (Residual Tinggi)":1 };

    // Daftar OPD resmi dari MR_Users (urutan resmi Perbup)
    var opdList = [];
    RS(su, 4).forEach(function(r) {
      if (S(r[2]) && S(r[3]) === "OPD") opdList.push(S(r[2]));
    });

    // Bangun map per OPD
    var opdMap = {};
    opdList.forEach(function(opd) {
      opdMap[NORM(opd)] = {
        nama: opd,
        strat: [], ops: [],
        zona: {merah:0,orange:0,kuning:0,hijau:0,biru:0},
        siklus: {dimitigasi:0,diterima:0,residual:0},
        total: 0
      };
    });

    RS(sm, 32).forEach(function(r) {
      if (!S(r[0])) return;
      var opd = NORM(r[1]);
      if (!opdMap[opd]) return; // skip Admin/akun non-OPD

      var thnBaris = S(r[2]);
      var status = S(r[29]) || "Dimitigasi";
      var diterima = statusDiterima[status];
      if (tahunFilter && !diterima && thnBaris !== tahunFilter) return;

      var skor = N(r[17]) || 0;
      if (skor <= 0) return;
      var jenis = S(r[3]);
      var warna = S(r[18]).toLowerCase();

      var entry = opdMap[opd];
      entry.total++;
      if (jenis === "Strategis") entry.strat.push(skor);
      else entry.ops.push(skor);

      var z = ['merah','orange','kuning','hijau','biru'].indexOf(warna) >= 0 ? warna : 'biru';
      entry.zona[z]++;

      if (status === "Dimitigasi") entry.siklus.dimitigasi++;
      else if (status === "Diterima") entry.siklus.diterima++;
      else if (status === "Diterima (Residual Tinggi)") entry.siklus.residual++;
    });

    function avg(arr) {
      if (!arr.length) return null;
      return Math.round((arr.reduce(function(a,b){return a+b;},0) / arr.length) * 10) / 10;
    }
    function warna(s) {
      if (s === null) return "biru";
      if (s >= 20) return "merah";
      if (s >= 16) return "orange";
      if (s >= 12) return "kuning";
      if (s >= 6)  return "hijau";
      return "biru";
    }

    return opdList.map(function(opd) {
      var d = opdMap[NORM(opd)];
      var rS = avg(d.strat), rO = avg(d.ops);
      var total = d.strat.length + d.ops.length;
      var rT = total > 0
        ? Math.round(((rS||0)*d.strat.length + (rO||0)*d.ops.length) / total * 10) / 10
        : null;
      return {
        nama: d.nama,
        totalRisiko: total,
        rataStrat: rS,   warnaStrat: warna(rS),
        rataOps:   rO,   warnaOps:   warna(rO),
        rataTotal: rT,   warnaTotal: warna(rT),
        jmlStrat: d.strat.length, jmlOps: d.ops.length,
        zona: d.zona, siklus: d.siklus
      };
    }).filter(function(d) { return d.totalRisiko > 0; })
      .sort(function(a,b) { return (b.rataTotal||0) - (a.rataTotal||0); });
  } catch(e) { return []; }
}

// Ambil semua baris risiko dari semua OPD untuk tabel detail Admin,
// dengan filter tahun sama seperti loadData. Disatukan dengan data
// Sebab/Sumber/C-UC/Dampak (identifikasi) DAN data RTP/status
// pelaksanaan (penanganan) supaya Admin melihat gambaran selengkap
// yang dilihat OPD di menu Risiko Strategis/Operasional & RTP —
// tanpa perlu buka-tutup beberapa menu terpisah.
function getRisikoSemuaOPD(tahun) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    if (!sm) return [];
    var tahunFilter = S(tahun);
    var statusDiterima = { "Diterima":1, "Diterima (Residual Tinggi)":1 };

    var sn = ss.getSheetByName(SH_MON);
    var rtpMap = {};
    if (sn) {
      RS(sn, 29).forEach(function(r) {
        if (S(r[0])) rtpMap[S(r[1])] = r;
      });
    }

    var opdSet = getOpdRoleSet_();
    return RS(sm, 32).filter(function(r) {
      if (!S(r[0])) return false;
      if (!opdSet[NORM(r[1])]) return false; // skip Admin/akun non-OPD
      var status = S(r[29]) || "Dimitigasi";
      if (tahunFilter && !statusDiterima[status] && S(r[2]) !== tahunFilter) return false;
      return true;
    }).map(function(r) {
      var rtp = rtpMap[S(r[0])];
      return {
        id: S(r[0]), opd: S(r[1]), tahun: S(r[2]), jenis: S(r[3]),
        kode: S(r[7]), uraian: S(r[8]), pemilik: S(r[9]),
        sebab: S(r[10]), sumber: S(r[11]), cuc: S(r[12]), dampak: S(r[13]),
        d: N(r[15]), k: N(r[16]), skor: N(r[17]),
        warna: S(r[18]), tingkat: S(r[20]), status: S(r[29])||"Dimitigasi",
        rtp: rtp ? S(rtp[9]) : "", statusPelaksanaan: rtp ? S(rtp[16]) : "",
        statusEfektivitas: rtp ? S(rtp[24]) : "", penanggungJawab: rtp ? S(rtp[26]) : "",
        targetWaktu: rtp ? S(rtp[27]) : "", linkBukti: rtp ? S(rtp[28]) : ""
      };
    });
  } catch(e) { return []; }
}

// ============================================================
// Gabungan rekap + detail semua OPD dalam SATU kali panggilan RPC.
// Sebelumnya dashboard Admin memanggil getRekapSemuaOPD() lalu,
// baru setelah itu selesai, memanggil getRisikoSemuaOPD() secara
// berantai dari sisi client. Jika panggilan kedua ini lambat/gagal,
// overlay "Memuat data semua OPD..." bisa macet tanpa pernah
// tertutup. Fungsi ini menyatukan keduanya jadi satu round-trip
// supaya lebih cepat & lebih sedikit titik gagal.
// ============================================================
function getAdminDashboardData(tahun) {
  var out = { rekap: [], semua: [], tren: [] };
  try { out.rekap = getRekapSemuaOPD(tahun); } catch(e) {}
  try { out.semua = getRisikoSemuaOPD(tahun); } catch(e) {}
  try { out.tren = getTrenRisikoKabupaten(); } catch(e) {}
  return out;
}

// ============================================================
// DASHBOARD EKSEKUTIF ADMIN — TREN RISIKO KABUPATEN LINTAS TAHUN
// Menghitung jumlah risiko per tingkat (Sangat Tinggi/Tinggi/Sedang/
// Rendah/Sangat Rendah) untuk SETIAP tahun yang ada di MR_Master,
// gabungan seluruh OPD. Berbeda dari getAdminDashboardData(tahun) yang
// hanya snapshot 1 tahun terpilih -- fungsi ini mengembalikan seluruh
// histori tahun sekaligus supaya Admin bisa melihat tren naik/turun
// risiko se-Kabupaten dari waktu ke waktu, bukan cuma potret 1 tahun.
// Kolom Tingkat (indeks 20) & Skor (indeks 17) di MR_Master SUDAH
// diperbarui otomatis tiap kali ada evaluasi (lihat simpanEvaluasiRR),
// jadi angka yang dihitung di sini selalu mencerminkan skor TERBARU
// dari setiap risiko pada tahun yang bersangkutan.
// ============================================================
function getTrenRisikoKabupaten() {
  try {
    var sm = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MAS);
    if (!sm) return [];
    var rows = RS(sm, 32);
    var byYear = {};
    rows.forEach(function(r) {
      var thn = S(r[2]);
      if (!thn) return;
      var tingkat = S(r[20]) || "Sangat Rendah";
      var skor = N(r[17]) || 0;
      if (!byYear[thn]) {
        byYear[thn] = {
          tahun: thn, sangatTinggi: 0, tinggi: 0, sedang: 0,
          rendah: 0, sangatRendah: 0, total: 0, sumSkor: 0
        };
      }
      var y = byYear[thn];
      y.total++;
      y.sumSkor += skor;
      if      (tingkat === "Sangat Tinggi") y.sangatTinggi++;
      else if (tingkat === "Tinggi")        y.tinggi++;
      else if (tingkat === "Sedang")        y.sedang++;
      else if (tingkat === "Rendah")        y.rendah++;
      else                                  y.sangatRendah++;
    });
    return Object.keys(byYear).sort().map(function(k) {
      var y = byYear[k];
      y.rataSkor = y.total ? Math.round((y.sumSkor / y.total) * 10) / 10 : 0;
      delete y.sumSkor;
      return y;
    });
  } catch(e) { return []; }
}

// ============================================================
// KOMUNIKASI & PEMANTAUAN PENGENDALIAN -- SEMUA OPD (khusus Admin)
// Supaya Admin/Inspektorat bisa memantau kepatuhan pengisian
// Komunikasi Pengendalian & Pemantauan Pengendalian oleh seluruh OPD
// tanpa perlu membuka akun tiap OPD satu per satu. Digabung jadi satu
// round-trip (pola sama seperti getAdminDashboardData) supaya cepat &
// tidak mudah macet saat dimuat.
// ============================================================
function getKomunikasiSemuaOPDAdmin(tahun) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KOM);
    if (!sh) return [];
    var tahunFilter = S(tahun);
    var opdSet = getOpdRoleSet_();
    return RS(sh, 14).filter(function(r) {
      return S(r[0]) && opdSet[NORM(r[2])] && (!tahunFilter || S(r[3]) === tahunFilter);
    }).map(function(r) {
      return {
        id: S(r[0]), opd: S(r[2]), tahun: S(r[3]), kode: S(r[4]),
        kegiatan: S(r[5]), media: S(r[6]), penyedia: S(r[7]), penerima: S(r[8]),
        rencana: S(r[9]), realisasi: S(r[10]), keterangan: S(r[11]),
        linkBukti: S(r[13])
      };
    });
  } catch(e) { return []; }
}

function getPemantauanSemuaOPDAdmin(tahun) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_PMT);
    if (!sh) return [];
    var tahunFilter = S(tahun);
    var opdSet = getOpdRoleSet_();
    return RS(sh, 13).filter(function(r) {
      return S(r[0]) && opdSet[NORM(r[2])] && (!tahunFilter || S(r[3]) === tahunFilter);
    }).map(function(r) {
      return {
        id: S(r[0]), opd: S(r[2]), tahun: S(r[3]), kode: S(r[4]),
        kegiatan: S(r[5]), bentukMetode: S(r[6]), penanggungJawab: S(r[7]),
        rencana: S(r[8]), realisasi: S(r[9]), keterangan: S(r[10]),
        linkBukti: S(r[12])
      };
    });
  } catch(e) { return []; }
}

function getKomunikasiPemantauanSemuaOPD(tahun) {
  var out = { komunikasi: [], pemantauan: [], kejadianRtp: [] };
  try { out.komunikasi = getKomunikasiSemuaOPDAdmin(tahun); } catch(e) {}
  try { out.pemantauan = getPemantauanSemuaOPDAdmin(tahun); } catch(e) {}
  try { out.kejadianRtp = getKejadianRTPSemuaOPDAdmin(tahun); } catch(e) {}
  return out;
}

// Pencatatan Kejadian Risiko & Pelaksanaan RTP (Form 10 Lampiran Perbup)
// -- SEMUA OPD, khusus Admin. Sumbernya sama dengan RTP biasa (MR_Monitoring)
// tapi hanya baris yang statusnya SUDAH DIISI lewat Form 10 (bukan default
// "Belum Dilaksanakan" yang belum pernah disentuh sama sekali).
function getKejadianRTPSemuaOPDAdmin(tahun) {
  try {
    var sn = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MON);
    if (!sn) return [];
    var sm = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MAS);
    var tahunMap = {};
    if (sm) { RS(sm, 3).forEach(function(r){ if (S(r[0])) tahunMap[S(r[0])] = S(r[2]); }); }
    var tahunFilter = S(tahun);
    var opdSet = getOpdRoleSet_();
    return RS(sn, 29).filter(function(r) {
      if (!S(r[0])) return false;
      if (!opdSet[NORM(r[2])]) return false; // skip Admin/akun non-OPD
      var thnRisiko = tahunMap[S(r[1])] || "";
      if (tahunFilter && thnRisiko && thnRisiko !== tahunFilter) return false;
      return true;
    }).map(function(r) {
      return {
        idMon: S(r[0]), opd: S(r[2]), kode: S(r[4]), uraian: S(r[5]),
        rtp: S(r[9]), tglKejadian: S(r[19]), sebabKejadian: S(r[20]),
        dampakKejadian: S(r[21]), rencanaWaktu: S(r[22]), realisasiWaktu: S(r[23]),
        statusEfektivitas: S(r[24]) || "Belum Dilaksanakan",
        keterangan: S(r[25]), penanggungJawab: S(r[26]), linkBukti: S(r[28])
      };
    });
  } catch(e) { return []; }
}

// ============================================================
// ADMIN — KONTEKS STRATEGIS & OPERASIONAL (SEMUA OPD)
// ============================================================
function getKonteksStrategisSemuaOPDAdmin(tahun) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KS);
    if (!sh) return [];
    var tahunFilter = S(tahun);
    var tgtMap = getTargetTahunanKSMap_(tahunFilter);
    function berlaku_(nama, tm) {
      if (!S(nama)) return false;
      if (!tahunFilter || !S(tm)) return true;
      return parseInt(S(tm)) <= parseInt(tahunFilter);
    }
    var opdSet = getOpdRoleSet_();
    return RS(sh, 88).filter(function(r) {
      return S(r[0]) && opdSet[NORM(r[1])];
    }).map(function(r) {
      // struktur baru: [id,opd,periode,urusan,tujuan,sasaranRingkas,
      //   IKU1..10(6-15),konteks(16),timestamp(17),Sasaran1..5(18-22),
      //   IndS1_1..5(23-47),TmIku(48-57),TmSasaran(58-62),TmInd(63-87)]
      var iku = r.slice(6,16), tmIku = r.slice(48,58);
      var sasaran = r.slice(18,23), tmSasaran = r.slice(58,63);
      var jmlIku = iku.filter(function(v,i){ return berlaku_(v, tmIku[i]); }).length;
      var jmlSasaran = sasaran.filter(function(v,i){ return berlaku_(v, tmSasaran[i]); }).length;
      var tgt = tgtMap[S(r[0])];
      var adaTargetTahunIni = tgt ? tgt.some(function(v){ return S(v) !== ""; }) : false;
      return {
        id: S(r[0]), opd: S(r[1]), tahun: tahunFilter, periode: S(r[2]), urusan: S(r[3]),
        tujuan: S(r[4]), sasaranRingkas: S(r[5]), jumlahIku: jmlIku,
        jumlahSasaran: jmlSasaran, konteks: S(r[16]),
        waktu: r[17] ? String(r[17]) : "", adaTargetTahunIni: adaTargetTahunIni
      };
    });
  } catch(e) { return []; }
}

// Konteks Operasional belum punya form terpisah — struktur organisasinya
// (Program/Kegiatan/Sub Kegiatan) yang dipakai sebagai konteks operasional
// OPD. Fungsi ini menghitung rekap per OPD supaya admin bisa melihat
// kelengkapannya lintas OPD tanpa harus membuka satu-satu.
//
// Jumlah Program/Kegiatan/Sub Kegiatan TIDAK difilter per tahun (struktur
// bersifat tetap lintas tahun begitu diimpor sekali — lihat komentar di
// loadData()). Yang DIFILTER per tahun adalah "subKegiatanAdaTarget" —
// berapa dari Sub Kegiatan itu yang SUDAH diisi target untuk tahun yang
// sedang dipilih Admin, supaya Admin tahu OPD mana yang strukturnya sudah
// ada tapi target tahun berjalannya belum diisi.
function getKonteksOperasionalSemuaOPDAdmin(tahun) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var shp = ss.getSheetByName(SH_PRG), shk = ss.getSheetByName(SH_KEG), shs = ss.getSheetByName(SH_SUB);
    var map = {};
    function bump(opd, field) {
      if (!opd) return;
      if (!map[opd]) map[opd] = { opd: opd, program: 0, kegiatan: 0, subKegiatan: 0, subKegiatanAdaTarget: 0 };
      map[opd][field]++;
    }
    var subByOpd = {};
    if (shp) RS(shp, 4).forEach(function(r) { if (S(r[0])) bump(S(r[1]), 'program'); });
    if (shk) RS(shk, 5).forEach(function(r) { if (S(r[0])) bump(S(r[2]), 'kegiatan'); });
    if (shs) RS(shs, 6).forEach(function(r) {
      if (!S(r[0])) return;
      bump(S(r[3]), 'subKegiatan');
      if (!subByOpd[S(r[3])]) subByOpd[S(r[3])] = [];
      subByOpd[S(r[3])].push(S(r[0]));
    });

    var tgtMap = getTargetTahunanMap_(tahun);
    Object.keys(subByOpd).forEach(function(opd) {
      var jumlahAdaTarget = subByOpd[opd].filter(function(idSub) { return !!tgtMap[idSub + "|subkegiatan"]; }).length;
      if (map[opd]) map[opd].subKegiatanAdaTarget = jumlahAdaTarget;
    });

    return Object.keys(map).map(function(k) { return map[k]; });
  } catch(e) { return []; }
}

function getKonteksSemuaOPDAdmin(tahun) {
  var out = { strategis: [], operasional: [] };
  try { out.strategis = getKonteksStrategisSemuaOPDAdmin(tahun); } catch(e) {}
  try { out.operasional = getKonteksOperasionalSemuaOPDAdmin(tahun); } catch(e) {}
  return out;
}

// ============================================================
// ADMIN — EVALUASI RISK REGISTER (SEMUA OPD)
// ============================================================
function getEvaluasiSemuaOPDAdmin(tahun) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var se = ss.getSheetByName(SH_EVL);
    if (!se) return [];
    var sm = ss.getSheetByName(SH_MAS);
    var tahunMap = {};
    if (sm) { RS(sm, 3).forEach(function(r){ if (S(r[0])) tahunMap[S(r[0])] = S(r[2]); }); }
    var tahunFilter = S(tahun);
    var opdSet = getOpdRoleSet_();
    return RS(se, 26).filter(function(r) {
      if (!S(r[0])) return false;
      if (!opdSet[NORM(r[2])]) return false; // skip Admin/akun non-OPD
      var thn = tahunMap[S(r[1])] || "";
      if (tahunFilter && thn && thn !== tahunFilter) return false;
      return true;
    }).map(function(r) {
      return {
        id: S(r[0]), idRisiko: S(r[1]), opd: S(r[2]), jenisEval: S(r[3]),
        kode: S(r[4]), uraian: S(r[5]), pemilik: S(r[6]),
        skorLama: N(r[14]) || 0, zonaLama: S(r[15]), rtpLama: S(r[16]),
        hasil: S(r[17]), skorBaru: N(r[20]) || 0, zonaBaru: S(r[21]),
        tingkatBaru: S(r[22]), rtpBaru: S(r[23]),
        waktu: r[25] ? String(r[25]) : ""
      };
    });
  } catch(e) { return []; }
}

// ============================================================
// TARGET TAHUNAN — helper generik dipakai Program/Kegiatan/SubKeg
// ============================================================
function ensureSheetTarget_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_TGT);
  if (!sh) {
    sh = ss.insertSheet(SH_TGT);
    var header = ["ID","ID_Ref","Jenis_Ref","Nama_OPD","Tahun"];
    for (var i = 1; i <= 10; i++) { header.push("Indikator_"+i); header.push("Target_"+i); }
    sh.getRange(1,1,1,header.length).setValues([header]);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Simpan/update target tahunan untuk satu id_ref (Program/Kegiatan/SubKeg)
// di tahun tertentu. jumlahPasang = 5 (Kegiatan/SubKeg) atau 10 (Program).
function simpanTargetTahunan_(idRef, jenisRef, opd, tahun, indArr, jumlahPasang) {
  var sh = ensureSheetTarget_();
  tahun = S(tahun);
  var indikatorCols = [];
  for (var i = 0; i < 10; i++) {
    var item = (i < jumlahPasang && indArr && indArr[i]) ? indArr[i] : {};
    indikatorCols.push(S(item.ind), S(item.tgt));
  }
  var rows = RS(sh, 5);
  for (var i2 = 0; i2 < rows.length; i2++) {
    if (S(rows[i2][1]) === S(idRef) && S(rows[i2][2]) === jenisRef && S(rows[i2][4]) === tahun) {
      var rowUpd = [S(rows[i2][0]), S(idRef), jenisRef, S(opd), tahun].concat(indikatorCols);
      sh.getRange(i2 + 2, 1, 1, rowUpd.length).setValues([rowUpd]);
      return;
    }
  }
  // Kalau semua indikator kosong & belum ada baris sebelumnya, tidak perlu
  // menulis baris kosong — biarkan target tetap "belum diisi" untuk tahun ini.
  var adaIsi = indikatorCols.some(function(v){ return S(v) !== ""; });
  if (!adaIsi) return;
  var newRow = ["TGT-"+TS()+"-"+Math.floor(Math.random()*1000), S(idRef), jenisRef, S(opd), tahun].concat(indikatorCols);
  sh.appendRow(newRow);
}

// Ambil map id_ref -> {ind1,tgt1...ind10,tgt10} untuk tahun tertentu,
// dipakai loadData() untuk "menyambung" struktur dengan target tahun aktif.
function getTargetTahunanMap_(tahun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_TGT);
  var map = {};
  if (!sh) return map;
  tahun = S(tahun);
  RS(sh, 5).forEach(function(r) {
    if (!S(r[0])) return;
    if (tahun && S(r[4]) !== tahun) return;
    map[S(r[1]) + "|" + S(r[2])] = r.slice(5, 25); // ind1,tgt1...ind10,tgt10
  });
  return map;
}

function hapusTargetTahunanUntukRef_(idRef, jenisRef) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_TGT);
  if (!sh || sh.getLastRow() <= 1) return;
  var rows = RS(sh, 5);
  for (var i = rows.length - 1; i >= 0; i--) {
    if (S(rows[i][1]) === S(idRef) && S(rows[i][2]) === jenisRef) sh.deleteRow(i + 2);
  }
}

// Salin seluruh target tahunan milik satu OPD dari tahunAsal ke tahunTujuan.
// Tidak menimpa target yang sudah ada di tahunTujuan (aman dijalankan ulang).
function salinTargetTahunSebelumnya(opd, tahunAsal, tahunTujuan) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    opd = S(opd); tahunAsal = S(tahunAsal); tahunTujuan = S(tahunTujuan);
    if (!opd || !tahunAsal || !tahunTujuan) return { ok:false, msg:"OPD dan kedua tahun wajib diisi." };
    if (tahunAsal === tahunTujuan) return { ok:false, msg:"Tahun asal dan tahun tujuan tidak boleh sama." };
    var sh = ensureSheetTarget_();
    var rows = RS(sh, 5);
    var existingTujuan = {};
    rows.forEach(function(r) {
      if (S(r[3]) === opd && S(r[4]) === tahunTujuan) existingTujuan[S(r[1]) + "|" + S(r[2])] = true;
    });
    var disalin = 0, dilewati = 0;
    rows.forEach(function(r) {
      if (S(r[3]) !== opd || S(r[4]) !== tahunAsal) return;
      var key = S(r[1]) + "|" + S(r[2]);
      if (existingTujuan[key]) { dilewati++; return; }
      var newRow = ["TGT-"+TS()+"-"+Math.floor(Math.random()*1000), S(r[1]), S(r[2]), opd, tahunTujuan].concat(r.slice(5, 25));
      sh.appendRow(newRow);
      disalin++;
    });
    SpreadsheetApp.flush();
    return { ok:true, msg:"Berhasil menyalin " + disalin + " target dari " + tahunAsal + " ke " + tahunTujuan + (dilewati ? (" (" + dilewati + " dilewati karena sudah ada target di " + tahunTujuan + ").") : ".") };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// TARGET TAHUNAN — KONTEKS STRATEGIS (10 Target IKU + 25 Target Sasaran)
// ============================================================
function ensureSheetTargetKS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_TGT_KS);
  if (!sh) {
    sh = ss.insertSheet(SH_TGT_KS);
    var header = ["ID","ID_Ref","Nama_OPD","Tahun"];
    for (var i = 1; i <= 10; i++) header.push("Target_IKU_"+i);
    for (var s = 1; s <= 5; s++) for (var j = 1; j <= 5; j++) header.push("Tgt_S"+s+"_"+j);
    sh.getRange(1,1,1,header.length).setValues([header]);
    sh.setFrozenRows(1);
  }
  return sh;
}

// tgtIkuArr: array 10 string target IKU. tgtSasaranArr: array 25 string
// (urut S1_1..S1_5, S2_1..S2_5, dst) target per indikator sasaran.
function simpanTargetTahunanKS_(idRef, opd, tahun, tgtIkuArr, tgtSasaranArr) {
  var sh = ensureSheetTargetKS_();
  tahun = S(tahun);
  var tgtIku = []; for (var i = 0; i < 10; i++) tgtIku.push(S((tgtIkuArr||[])[i]));
  var tgtSas = []; for (var j = 0; j < 25; j++) tgtSas.push(S((tgtSasaranArr||[])[j]));
  var cols = tgtIku.concat(tgtSas);

  var rows = RS(sh, 4);
  for (var i2 = 0; i2 < rows.length; i2++) {
    if (S(rows[i2][1]) === S(idRef) && S(rows[i2][3]) === tahun) {
      var rowUpd = [S(rows[i2][0]), S(idRef), S(opd), tahun].concat(cols);
      sh.getRange(i2 + 2, 1, 1, rowUpd.length).setValues([rowUpd]);
      return;
    }
  }
  var adaIsi = cols.some(function(v){ return S(v) !== ""; });
  if (!adaIsi) return;
  var newRow = ["TGTKS-"+TS()+"-"+Math.floor(Math.random()*1000), S(idRef), S(opd), tahun].concat(cols);
  sh.appendRow(newRow);
}

// Ambil map id_ref -> [tgtIku1..10, tgtS1_1..tgtS5_5] (35 nilai) untuk
// tahun tertentu, dipakai loadData() menyambung struktur + target aktif.
function getTargetTahunanKSMap_(tahun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_TGT_KS);
  var map = {};
  if (!sh) return map;
  tahun = S(tahun);
  RS(sh, 4).forEach(function(r) {
    if (!S(r[0])) return;
    if (tahun && S(r[3]) !== tahun) return;
    map[S(r[1])] = r.slice(4, 39); // 10 target IKU + 25 target sasaran
  });
  return map;
}

function hapusTargetTahunanKSUntukRef_(idRef) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_TGT_KS);
  if (!sh || sh.getLastRow() <= 1) return;
  var rows = RS(sh, 4);
  for (var i = rows.length - 1; i >= 0; i--) {
    if (S(rows[i][1]) === S(idRef)) sh.deleteRow(i + 2);
  }
}

// Salin seluruh target tahunan Konteks Strategis milik satu OPD dari
// tahunAsal ke tahunTujuan. Tidak menimpa target yang sudah ada di
// tahunTujuan (aman dijalankan ulang).
function salinTargetTahunSebelumnyaKS(opd, tahunAsal, tahunTujuan) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    opd = S(opd); tahunAsal = S(tahunAsal); tahunTujuan = S(tahunTujuan);
    if (!opd || !tahunAsal || !tahunTujuan) return { ok:false, msg:"OPD dan kedua tahun wajib diisi." };
    if (tahunAsal === tahunTujuan) return { ok:false, msg:"Tahun asal dan tahun tujuan tidak boleh sama." };
    var sh = ensureSheetTargetKS_();
    var rows = RS(sh, 4);
    var adaTujuan = rows.some(function(r) { return S(r[2]) === opd && S(r[3]) === tahunTujuan; });
    if (adaTujuan) return { ok:false, msg:"Target Konteks Strategis untuk tahun " + tahunTujuan + " sudah ada. Tidak disalin ulang supaya tidak menimpa data yang sudah diisi." };
    var sumber = null;
    rows.forEach(function(r) { if (S(r[2]) === opd && S(r[3]) === tahunAsal) sumber = r; });
    if (!sumber) return { ok:false, msg:"Tidak ada data target Konteks Strategis OPD ini untuk tahun " + tahunAsal + "." };
    var newRow = ["TGTKS-"+TS()+"-"+Math.floor(Math.random()*1000), S(sumber[1]), opd, tahunTujuan].concat(sumber.slice(4, 39));
    sh.appendRow(newRow);
    SpreadsheetApp.flush();
    return { ok:true, msg:"Berhasil menyalin target Konteks Strategis dari tahun " + tahunAsal + " ke " + tahunTujuan + "." };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// PROGRAM CRUD
// ============================================================

function simpanProgram(p) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_PRG);
    if (!sh) return { ok:false, msg:"Sheet program tidak ada." };
    if (!S(p.nama)) return { ok:false, msg:"Nama Program wajib diisi." };
    var id  = S(p.id) || ("PRG-" + TS());
    var tahunSekarang = S(p.tahun || "2026");

    // Struktur (nama & kode) TIDAK terikat tahun — disimpan sekali, dipakai
    // lintas tahun. Target/Indikator disimpan terpisah per tahun di bawah.
    // Kolom ke-5 (Tahun_Mulai) menandai sejak tahun berapa item ini "ada" —
    // dipakai supaya Program yang BARU ditambahkan tahun 2027 misalnya,
    // tidak ikut muncul kalau OPD membuka tahun 2026 (sebelum item itu
    // dibuat). Data lama (kolom ini kosong) dianggap "berlaku dari dulu",
    // jadi tetap tampil di semua tahun seperti sebelumnya.
    if (S(p.id)) {
      var rows = RS(sh, 5);
      for (var i2 = 0; i2 < rows.length; i2++) {
        if (S(rows[i2][0]) === S(p.id)) {
          var tahunMulaiLama = S(rows[i2][4]); // pertahankan, jangan diubah saat edit
          var rowUpd = [id, S(p.opd), S(p.kode), S(p.nama), tahunMulaiLama];
          sh.getRange(i2 + 2, 1, 1, rowUpd.length).setValues([rowUpd]);
          simpanTargetTahunan_(id, "program", S(p.opd), tahunSekarang, p.indikator, 10);
          SpreadsheetApp.flush();
          return { ok:true, msg:"Program diperbarui.", id:id };
        }
      }
    }
    var rowBaru = [id, S(p.opd), S(p.kode), S(p.nama), tahunSekarang];
    sh.appendRow(rowBaru);
    simpanTargetTahunan_(id, "program", S(p.opd), tahunSekarang, p.indikator, 10);
    SpreadsheetApp.flush();
    return { ok:true, msg:"Program disimpan: " + S(p.nama), id:id };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

function hapusProgram(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var shkeg = ss.getSheetByName(SH_KEG);
    var kegIds = [];
    if (shkeg && shkeg.getLastRow() > 1) {
      RS(shkeg, 2).forEach(function(r, i) {
        if (S(r[1]) === S(id)) kegIds.push(S(r[0]));
      });
    }
    var shsub = ss.getSheetByName(SH_SUB);
    var subIds = [];
    if (shsub && shsub.getLastRow() > 1) {
      var srows = RS(shsub, 2);
      for (var i = srows.length - 1; i >= 0; i--) {
        if (kegIds.indexOf(S(srows[i][1])) >= 0) { subIds.push(S(srows[i][0])); shsub.deleteRow(i + 2); }
      }
    }
    if (shkeg && shkeg.getLastRow() > 1) {
      var krows = RS(shkeg, 2);
      for (var i = krows.length - 1; i >= 0; i--) {
        if (S(krows[i][1]) === S(id)) shkeg.deleteRow(i + 2);
      }
    }
    var shp = ss.getSheetByName(SH_PRG);
    if (shp && shp.getLastRow() > 1) {
      var prows = RS(shp, 1);
      for (var i = prows.length - 1; i >= 0; i--) {
        if (S(prows[i][0]) === S(id)) shp.deleteRow(i + 2);
      }
    }
    hapusTargetTahunanUntukRef_(id, "program");
    kegIds.forEach(function(kid) { hapusTargetTahunanUntukRef_(kid, "kegiatan"); });
    subIds.forEach(function(sid) { hapusTargetTahunanUntukRef_(sid, "subkegiatan"); });
    SpreadsheetApp.flush();
    return { ok:true, msg:"Program dan semua data terkait dihapus." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// KEGIATAN CRUD
// ============================================================
function simpanKegiatan(p) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KEG);
    if (!sh) return { ok:false, msg:"Sheet kegiatan tidak ada." };
    if (!S(p.nama))   return { ok:false, msg:"Nama Kegiatan wajib diisi." };
    if (!S(p.id_prg)) return { ok:false, msg:"Program wajib dipilih." };
    var id  = S(p.id) || ("KEG-" + TS());
    var tahunSekarang = S(p.tahun || "2026");
    var indArr = p.indikator || [{ind:p.indikator_single, tgt:p.target_single}];

    if (S(p.id)) {
      var rows = RS(sh, 6);
      for (var i2 = 0; i2 < rows.length; i2++) {
        if (S(rows[i2][0]) === S(p.id)) {
          var tahunMulaiLama = S(rows[i2][5]);
          var rowUpd = [id, S(p.id_prg), S(p.opd), S(p.kode), S(p.nama), tahunMulaiLama];
          sh.getRange(i2 + 2, 1, 1, rowUpd.length).setValues([rowUpd]);
          simpanTargetTahunan_(id, "kegiatan", S(p.opd), tahunSekarang, indArr, 5);
          SpreadsheetApp.flush();
          return { ok:true, msg:"Kegiatan diperbarui.", id:id };
        }
      }
    }
    var rowBaru = [id, S(p.id_prg), S(p.opd), S(p.kode), S(p.nama), tahunSekarang];
    sh.appendRow(rowBaru);
    simpanTargetTahunan_(id, "kegiatan", S(p.opd), tahunSekarang, indArr, 5);
    SpreadsheetApp.flush();
    return { ok:true, msg:"Kegiatan disimpan: " + S(p.nama), id:id };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

function hapusKegiatan(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var shsub = ss.getSheetByName(SH_SUB);
    var subIds = [];
    if (shsub && shsub.getLastRow() > 1) {
      var srows = RS(shsub, 2);
      for (var i = srows.length - 1; i >= 0; i--) {
        if (S(srows[i][1]) === S(id)) { subIds.push(S(srows[i][0])); shsub.deleteRow(i + 2); }
      }
    }
    var shkeg = ss.getSheetByName(SH_KEG);
    if (shkeg && shkeg.getLastRow() > 1) {
      var krows = RS(shkeg, 1);
      for (var i = krows.length - 1; i >= 0; i--) {
        if (S(krows[i][0]) === S(id)) shkeg.deleteRow(i + 2);
      }
    }
    hapusTargetTahunanUntukRef_(id, "kegiatan");
    subIds.forEach(function(sid) { hapusTargetTahunanUntukRef_(sid, "subkegiatan"); });
    SpreadsheetApp.flush();
    return { ok:true, msg:"Kegiatan dan sub kegiatan terkait dihapus." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// SUB KEGIATAN CRUD
// ============================================================
function simpanSubKeg(p) {
  try {
    var ss   = SpreadsheetApp.getActiveSpreadsheet();
    var sh   = ss.getSheetByName(SH_SUB);
    var shk  = ss.getSheetByName(SH_KEG);
    if (!sh || !shk) return { ok:false, msg:"Sheet tidak ada." };
    if (!S(p.nama))   return { ok:false, msg:"Nama Sub Kegiatan wajib diisi." };
    if (!S(p.id_keg)) return { ok:false, msg:"Kegiatan wajib dipilih." };
    var id_prg = "";
    RS(shk, 2).forEach(function(r) {
      if (S(r[0]) === S(p.id_keg)) id_prg = S(r[1]);
    });
    var id  = S(p.id) || ("SUB-" + TS());
    var tahunSekarang = S(p.tahun || "2026");
    var indArr = p.indikator || [{ind:p.indikator_single, tgt:p.target_single}];

    if (S(p.id)) {
      var rows = RS(sh, 7);
      for (var i2 = 0; i2 < rows.length; i2++) {
        if (S(rows[i2][0]) === S(p.id)) {
          var tahunMulaiLama = S(rows[i2][6]);
          var rowUpd = [id, S(p.id_keg), id_prg, S(p.opd), S(p.kode), S(p.nama), tahunMulaiLama];
          sh.getRange(i2 + 2, 1, 1, rowUpd.length).setValues([rowUpd]);
          simpanTargetTahunan_(id, "subkegiatan", S(p.opd), tahunSekarang, indArr, 5);
          SpreadsheetApp.flush();
          return { ok:true, msg:"Sub Kegiatan diperbarui.", id:id };
        }
      }
    }
    var rowBaru = [id, S(p.id_keg), id_prg, S(p.opd), S(p.kode), S(p.nama), tahunSekarang];
    sh.appendRow(rowBaru);
    simpanTargetTahunan_(id, "subkegiatan", S(p.opd), tahunSekarang, indArr, 5);
    SpreadsheetApp.flush();
    return { ok:true, msg:"Sub Kegiatan disimpan: " + S(p.nama), id:id };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

function hapusSubKeg(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_SUB);
    if (sh && sh.getLastRow() > 1) {
      var rows = RS(sh, 1);
      for (var i = rows.length - 1; i >= 0; i--) {
        if (S(rows[i][0]) === S(id)) sh.deleteRow(i + 2);
      }
    }
    hapusTargetTahunanUntukRef_(id, "subkegiatan");
    SpreadsheetApp.flush();
    return { ok:true, msg:"Sub Kegiatan dihapus." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// KONTEKS STRATEGIS — mendukung 10 IKU
// ============================================================
function hitungTahunMulaiSlots_(newArr, oldArr, oldTmArr, tahunSekarang) {
  var out = [];
  for (var i = 0; i < newArr.length; i++) {
    var newVal = S(newArr[i]);
    var oldVal = S((oldArr || [])[i]);
    if (!newVal) { out.push(""); continue; }        // slot kosong, tidak relevan
    if (!oldVal) { out.push(tahunSekarang); continue; } // baru diisi sekarang → mulai berlaku tahun ini
    out.push(S((oldTmArr || [])[i]) || tahunSekarang);  // sudah ada sebelumnya → pertahankan tahun mulai lama
  }
  return out;
}

function simpanKonteks(p) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KS);
    if (!sh) return { ok:false, msg:"Sheet konteks tidak ada." };
    if (!S(p.tujuan)) return { ok:false, msg:"Tujuan Strategis wajib diisi." };
    var tahunSekarang = S(p.tahun || "2026");

    // IKU 1-10 (nama) + Target IKU 1-10 (angka, disimpan terpisah per tahun)
    var ikuArr = p.iku || [];
    var tgtArr = p.tgt_iku || [];
    while (ikuArr.length < 10) ikuArr.push("");
    while (tgtArr.length < 10) tgtArr.push("");

    // Sasaran: array hingga 5 objek {sasaran, indikator:[], target:[]}
    var sasaranArr = p.sasaranArr || [];
    var namaKols = [];
    for (var s = 0; s < 5; s++) namaKols.push(S((sasaranArr[s] || {}).sasaran));
    var indKols = [];
    for (var s2 = 0; s2 < 5; s2++) {
      var indArr2 = (sasaranArr[s2] || {}).indikator || [];
      for (var i2 = 0; i2 < 5; i2++) indKols.push(S(indArr2[i2]));
    }
    var tgtKols = [];
    for (var s3 = 0; s3 < 5; s3++) {
      var tgtArr3 = (sasaranArr[s3] || {}).target || [];
      for (var i3 = 0; i3 < 5; i3++) tgtKols.push(S(tgtArr3[i3]));
    }
    var sasaranRingkas = namaKols.filter(Boolean).join("; ");

    // Struktur — TIDAK terikat tahun (Tujuan/Sasaran/IKU/Konteks dipakai
    // lintas tahun dalam satu periode Renstra). ID dicari/diupsert per OPD
    // (satu OPD = satu struktur Konteks Strategis).
    // Kolom 48-87 (Tahun_Mulai per slot IKU/Sasaran/Indikator) menandai
    // sejak tahun berapa slot itu mulai diisi — supaya IKU/Indikator BARU
    // yang ditambahkan tahun 2027 tidak ikut muncul saat OPD membuka tahun
    // 2026. Slot lama (kosong di kolom ini) dianggap "berlaku dari dulu".
    var idExisting = "", rowMatch = null;
    var rowsExisting = RS(sh, 88);
    for (var i = 0; i < rowsExisting.length; i++) {
      if (S(rowsExisting[i][1]) === S(p.opd)) { idExisting = S(rowsExisting[i][0]); rowMatch = rowsExisting[i]; break; }
    }
    var id = idExisting || S(p.id) || ("KS-" + TS());

    var oldIku = rowMatch ? rowMatch.slice(6,16) : [];
    var oldSasaranNama = rowMatch ? rowMatch.slice(18,23) : [];
    var oldIndikator = rowMatch ? rowMatch.slice(23,48) : [];
    var oldTmIku = rowMatch ? rowMatch.slice(48,58) : [];
    var oldTmSasaran = rowMatch ? rowMatch.slice(58,63) : [];
    var oldTmIndikator = rowMatch ? rowMatch.slice(63,88) : [];

    var tmIku = hitungTahunMulaiSlots_(ikuArr, oldIku, oldTmIku, tahunSekarang);
    var tmSasaran = hitungTahunMulaiSlots_(namaKols, oldSasaranNama, oldTmSasaran, tahunSekarang);
    var tmIndikator = hitungTahunMulaiSlots_(indKols, oldIndikator, oldTmIndikator, tahunSekarang);

    var structRow = [id, S(p.opd), S(p.periode), S(p.urusan), S(p.tujuan), sasaranRingkas]
      .concat(ikuArr.slice(0,10))          // index 6-15
      .concat([S(p.konteks), new Date()])  // index 16-17
      .concat(namaKols)                    // index 18-22
      .concat(indKols)                     // index 23-47
      .concat(tmIku)                       // index 48-57
      .concat(tmSasaran)                   // index 58-62
      .concat(tmIndikator);                // index 63-87

    if (idExisting) {
      for (var i4 = 0; i4 < rowsExisting.length; i4++) {
        if (S(rowsExisting[i4][0]) === idExisting) {
          sh.getRange(i4 + 2, 1, 1, structRow.length).setValues([structRow]);
          break;
        }
      }
    } else {
      sh.appendRow(structRow);
    }

    simpanTargetTahunanKS_(id, S(p.opd), tahunSekarang, tgtArr, tgtKols);
    SpreadsheetApp.flush();

    var jmlSasaran = namaKols.filter(Boolean).length;
    var totalInd = indKols.filter(Boolean).length;
    return {
      ok:true,
      msg:"Konteks Strategis disimpan: " + ikuArr.filter(Boolean).length + " IKU, " +
          jmlSasaran + " Sasaran Strategis, " + totalInd + " total indikator sasaran."
    };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// ============================================================
// SIMPAN RISIKO BARU — kode otomatis dari generateKodeRisiko jika kosong
// ============================================================
function simpanRisiko(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var sn = ss.getSheetByName(SH_MON);
    if (!sm || !sn) return { ok:false, msg:"Database belum dibuat. Hubungi Admin." };
    if (!S(p.uraian))  return { ok:false, msg:"Uraian Risiko wajib diisi." };
    if (!S(p.pemilik)) return { ok:false, msg:"Pemilik Risiko wajib diisi." };
    if (!S(p.opd))     return { ok:false, msg:"Sesi tidak valid, login ulang." };

    // p.tingkat: RSP (Strategis Pemda) / RSO (Strategis OPD) / ROO (Operasional OPD)
    var tingkat = S(p.tingkat);
    if (["RSP","RSO","ROO"].indexOf(tingkat) === -1) {
      // fallback dari field lama (jenis Strategis/Operasional) bila tingkat tidak dikirim
      tingkat = (S(p.jenis) === "Strategis") ? "RSO" : "ROO";
    }
    var jenis = (tingkat === "ROO") ? "Operasional" : "Strategis";

    // p.urusan: 01/02/03/04 sesuai Form 3.b Lampiran Perbup. Jika tidak
    // dikirim/format tidak valid, ambil urusan pertama yang relevan untuk
    // OPD ini. Normalisasi pad 2 digit dulu sebelum validasi, supaya input
    // seperti "4" (mis. dari dropdown yang sumbernya sel Number) tetap
    // dikenali sebagai "04", bukan keliru dianggap tidak valid.
    var urusan = S(p.urusan).replace(/\D/g, "").padStart(2, "0").slice(-2);
    if (["01","02","03","04"].indexOf(urusan) === -1) {
      var daftarUrusan = getUrusanOPD(S(p.opd));
      urusan = (daftarUrusan[0] && daftarUrusan[0].kode) || "04";
    }

    // Auto-generate kode jika kosong. Jika belum ada kode sebelumnya untuk
    // kombinasi Tingkat+Tahun+Urusan+OPD ini, generateKodeRisiko akan
    // return null — dalam kasus ini kode WAJIB diisi manual (kode pertama).
    var kode = S(p.kode);
    if (!kode) {
      lock.releaseLock();
      var kodeOtomatis = generateKodeRisiko(S(p.opd), tingkat, S(p.tahun||2026), urusan);
      lock.waitLock(30000);
      if (!kodeOtomatis) {
        var contohKode = tingkat + "." + String(p.tahun||2026).slice(-2) + "." + urusan + ".XX.01";
        return {
          ok:false,
          msg:"Belum ada Risiko " + tingkat + " urusan " + urusan + " sebelumnya untuk OPD ini di tahun " + S(p.tahun||2026) + ". " +
              "Silakan isi Kode Risiko PERTAMA secara manual (contoh: " + contohKode + "), " +
              "kode-kode berikutnya akan otomatis melanjutkan urutan dari kode ini."
        };
      }
      kode = kodeOtomatis;
    }

    var kunci = function(k) { return S(k).toUpperCase().replace(/\s+/g, ""); };
    var smCek = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MAS);
    if (RS(smCek, 8).some(function(r) { return NORM(r[1]) === NORM(p.opd) && S(r[2]) === S(p.tahun||2026) && kunci(r[7]) === kunci(kode); })) {
      return { ok:false, msg:"Kode Risiko " + kode + " sudah dipakai di tahun ini. Periksa apakah risiko sudah tersimpan, atau gunakan kode lain." };
    }

    var sasaran = S(p.sasaran);
    if (jenis === "Operasional" && S(p.nama_sub)) sasaran = S(p.nama_sub);

    var ts = TS();
    var id = "RSK-" + ts;
    var a  = HR(p.d, p.k);

    // Status_Siklus awal: jika skor sudah Rendah/Sangat Rendah (<=11 sesuai
    // selera risiko Perbup) sejak identifikasi, langsung "Diterima"; selain
    // itu "Dimitigasi" (perlu RTP & dipantau berkala).
    var statusSiklusAwal = (a.skor <= 11) ? "Diterima" : "Dimitigasi";

    sm.appendRow([
      id, S(p.opd), S(p.tahun||2026), jenis, sasaran, S(p.indikator),
      S(p.tahapan), kode, S(p.uraian), S(p.pemilik), S(p.sebab),
      S(p.sumber||"Internal"), S(p.cuc||"C"), S(p.dampak_akibat), S(p.pihak),
      N(p.d)||3, N(p.k)||3, a.skor, a.warna, a.prioritas, a.tingkat,
      S(p.id_sub), S(p.nama_sub), S(p.id_keg), S(p.nama_keg), S(p.id_prg), S(p.nama_prg),
      tingkat, urusan, statusSiklusAwal, 0, S(p.carry_dari_id||"")
    ]);
    // Paksa kolom Kode_Risiko (8), Tingkat_Kode (28), dan Kode_Urusan (29)
    // jadi Plain Text di baris yang baru ditulis, agar TIDAK PERNAH perlu
    // diubah manual lagi oleh user.
    var lastWrittenRow = sm.getLastRow();
    sm.getRange(lastWrittenRow, 8, 1, 1).setNumberFormat("@");
    sm.getRange(lastWrittenRow, 28, 1, 1).setNumberFormat("@");
    sm.getRange(lastWrittenRow, 29, 1, 1).setNumberFormat("@");

    // Entri Monitoring TETAP dibuat untuk SEMUA risiko (termasuk yang
    // langsung "Diterima") agar tercatat utuh di Risk Register sesuai
    // amanat Perbup — namun isinya disesuaikan dengan kenyataannya:
    //   - Risiko TIDAK prioritas (skor <=11, status "Diterima"): pengendalian
    //     yang ada (jika diisi) dinilai SUDAH CUKUP EFEKTIF, tidak perlu RTP
    //     baru. Status Efektivitas langsung "Sudah Dilaksanakan - Efektif".
    //   - Risiko PRIORITAS (skor >11, status "Dimitigasi"): RTP baru memang
    //     diperlukan, status tetap "Belum Dilaksanakan" seperti semula.
    var rtpAwal, statusMitigasiAwal, statusEfektivitasAwal, keteranganAwal;
    if (statusSiklusAwal === "Diterima") {
      rtpAwal = S(p.rtp) || "Tidak diperlukan RTP baru — pengendalian yang ada dinilai sudah cukup efektif";
      statusMitigasiAwal = "Selesai";
      statusEfektivitasAwal = "Sudah Dilaksanakan - Efektif";
      keteranganAwal = "Risiko tidak prioritas (skor " + a.skor + ", " + a.tingkat + "). " +
        "Pengendalian yang ada (" + (S(p.pengendalian) || "sebagaimana berjalan saat ini") + ") dinilai sudah memadai sesuai selera risiko Perbup, tidak memerlukan RTP tambahan.";
    } else {
      rtpAwal = S(p.rtp || "-");
      statusMitigasiAwal = "Belum Selesai";
      statusEfektivitasAwal = "Belum Dilaksanakan";
      keteranganAwal = "Data awal teridentifikasi";
    }

    pastikanKolom(sn, 29, "Link_Bukti_Dukung");
    sn.appendRow([
      "MON-"+(ts+1), id, S(p.opd), jenis, kode, S(p.uraian), S(p.pemilik),
      S(p.pengendalian||"-"), S(p.celah||"-"), rtpAwal, S(p.tahun||2026),
      N(p.d)||3, N(p.k)||3, a.skor, a.warna, a.tingkat, statusMitigasiAwal,
      keteranganAwal, new Date(),
      "Tidak Terjadi", "-", "-", "-", "-", statusEfektivitasAwal,
      (statusSiklusAwal === "Diterima" ? keteranganAwal : "RTP baru diidentifikasi, belum dilaksanakan"),
      S(p.penanggung_jawab_rtp) || S(p.pemilik) || "-",
      S(p.target_waktu_penyelesaian) || "-",
      S(p.link_bukti) || "-"
    ]);
    sn.getRange(sn.getLastRow(), 5, 1, 1).setNumberFormat("@"); // Kode_Risiko

    SpreadsheetApp.flush();
    return {
      ok:true, skor:a.skor, tingkat:a.tingkat, warna:a.warna, kode:kode,
      msg:"Risiko ["+kode+"] tersimpan. Skor: "+a.skor+" ("+a.tingkat+")"
    };
  } catch(e) {
    return { ok:false, msg:"Gagal simpan: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// LOAD DATA UTAMA
// ============================================================
function loadData(opd, role, tahun) {
  try {
    var ss  = SpreadsheetApp.getActiveSpreadsheet();
    var res = {
      ks: null,
      programHirarki: [],
      strategis:  [],
      operasional: [],
      prioritas:  [],
      rtp:        [],
      evaluasi:   [],
      tahunTersedia: [],
      stat: { total:0, merah:0, orange:0, kuning:0, hijau:0, biru:0 }
    };

    var myOpd = NORM(opd);
    var tahunFilter = S(tahun); // jika kosong, tidak ada filter tahun (tampilkan semua)

    // Konteks Strategis — struktur (Tujuan/Sasaran/IKU/Konteks) TIDAK
    // terikat tahun (satu OPD = satu struktur, dipakai lintas tahun dalam
    // periode Renstra yang sama). Target IKU & Target Sasaran memang per
    // tahun (lihat SH_TGT_KS). Di sini disambung jadi bentuk baris SAMA
    // seperti format lama (84 kolom) supaya kode frontend lama tetap jalan.
    // Slot IKU/Sasaran/Indikator yang "Tahun_Mulai"-nya lebih besar dari
    // tahunFilter disembunyikan (nama & target dikosongkan) — supaya IKU
    // baru yang ditambahkan tahun 2027 tidak ikut muncul saat OPD membuka
    // tahun 2026.
    var shks = ss.getSheetByName(SH_KS);
    if (shks) {
      var tgtKsMap = getTargetTahunanKSMap_(tahunFilter);
      var KOSONG35 = []; for (var _q=0; _q<35; _q++) KOSONG35.push("");
      function terapkanTahunMulai_(namaArr, tmArr, tgtArr2) {
        var namaOut = [], tgtOut = [];
        for (var _i = 0; _i < namaArr.length; _i++) {
          var tm = S((tmArr || [])[_i]);
          var belum = tahunFilter && tm && parseInt(tm) > parseInt(tahunFilter);
          namaOut.push(belum ? "" : S(namaArr[_i]));
          tgtOut.push(belum ? "" : S((tgtArr2 || [])[_i]));
        }
        return { nama: namaOut, tgt: tgtOut };
      }
      RS(shks, 88).forEach(function(r) {
        if (NORM(r[1]) !== myOpd) return;
        var tgt = tgtKsMap[S(r[0])] || KOSONG35; // [tgtIku1..10, tgtS1_1..tgtS5_5]
        var tgtIkuRaw = tgt.slice(0,10), tgtSasRaw = tgt.slice(10,35);

        var ikuHasil = terapkanTahunMulai_(r.slice(6,16), r.slice(48,58), tgtIkuRaw);
        var sasaranHasil = terapkanTahunMulai_(r.slice(18,23), r.slice(58,63), null);
        var indHasil = terapkanTahunMulai_(r.slice(23,48), r.slice(63,88), tgtSasRaw);

        // r struktur baru: [id,opd,periode,urusan,tujuan,sasaranRingkas,
        //   IKU1..10(6-15),konteks(16),timestamp(17),Sasaran1..5(18-22),
        //   IndS1_1..IndS5_5(23-47),TmIku(48-57),TmSasaran(58-62),TmInd(63-87)]
        var joined = [r[0], r[1], tahunFilter, r[2], r[3], r[4], r[5]]  // id,opd,tahun,periode,urusan,tujuan,sasaranRingkas
          .concat(ikuHasil.nama)   // IKU1..10 (yang belum berlaku dikosongkan)
          .concat(ikuHasil.tgt)    // Target IKU1..10
          .concat([r[16], r[17]])  // konteks, timestamp
          .concat(sasaranHasil.nama) // Sasaran1..5
          .concat(indHasil.nama)   // IndS1_1..IndS5_5
          .concat(indHasil.tgt);   // TgtS1_1..TgtS5_5
        res.ks = joined;
      });
    }

    // Hierarki Program — struktur (nama/kode) TIDAK terikat tahun, sedangkan
    // Target/Indikator memang per tahun (lihat SH_TGT). Di sini keduanya
    // "disambung" jadi baris berbentuk sama seperti format lama, supaya
    // seluruh kode frontend yang sudah ada (render, form edit, dsb) tetap
    // jalan tanpa perlu diubah. Target yang ditampilkan mengikuti
    // tahunFilter (tahun yang sedang aktif dipilih) — kalau OPD belum pernah
    // isi target untuk tahun itu, kolom Indikator/Target tampil kosong
    // (bukan hilang strukturnya) sampai diisi atau disalin dari tahun lain.
    //
    // "Tahun_Mulai" (kolom terakhir tiap struktur) menandai sejak tahun
    // berapa item itu mulai ada — item BARU yang ditambahkan tahun 2027
    // tidak akan ikut muncul kalau OPD membuka tahun 2026 (sebelum item
    // itu dibuat). Kosong = data lama, dianggap "berlaku dari dulu".
    var shp = ss.getSheetByName(SH_PRG);
    var shk = ss.getSheetByName(SH_KEG);
    var shs = ss.getSheetByName(SH_SUB);
    var tgtMap = getTargetTahunanMap_(tahunFilter);
    var KOSONG10 = []; for (var _k=0; _k<20; _k++) KOSONG10.push("");
    function belumBerlaku_(tahunMulai) {
      if (!tahunFilter || !S(tahunMulai)) return false;
      return parseInt(S(tahunMulai)) > parseInt(tahunFilter);
    }

    var programsRaw    = shp ? RS(shp, 5) : [];
    var kegiatanAllRaw = shk ? RS(shk, 6) : [];
    var subAllRaw      = shs ? RS(shs, 7) : [];

    programsRaw    = programsRaw.filter(function(r)    { return S(r[0]) && (role==="Admin" || NORM(r[1])===myOpd) && !belumBerlaku_(r[4]); });
    kegiatanAllRaw = kegiatanAllRaw.filter(function(r) { return S(r[0]) && (role==="Admin" || NORM(r[2])===myOpd) && !belumBerlaku_(r[5]); });
    subAllRaw      = subAllRaw.filter(function(r)      { return S(r[0]) && (role==="Admin" || NORM(r[3])===myOpd) && !belumBerlaku_(r[6]); });

    // Sambung ulang jadi bentuk lama: Program [id,opd,tahun,kode,nama,ind1..tgt10]
    var programs = programsRaw.map(function(r) {
      var tgt = tgtMap[S(r[0])+"|program"] || KOSONG10;
      return [r[0], r[1], tahunFilter, r[2], r[3]].concat(tgt);
    });
    // Kegiatan lama: [id,id_prg,opd,tahun,kode,nama,ind1..tgt5]
    var kegiatanAll = kegiatanAllRaw.map(function(r) {
      var tgt = (tgtMap[S(r[0])+"|kegiatan"] || KOSONG10).slice(0,10);
      return [r[0], r[1], r[2], tahunFilter, r[3], r[4]].concat(tgt);
    });
    // SubKeg lama: [id,id_keg,id_prg,opd,tahun,kode,nama,ind1..tgt5]
    var subAll = subAllRaw.map(function(r) {
      var tgt = (tgtMap[S(r[0])+"|subkegiatan"] || KOSONG10).slice(0,10);
      return [r[0], r[1], r[2], r[3], tahunFilter, r[4], r[5]].concat(tgt);
    });

    programs.forEach(function(prg) {
      var kegList = kegiatanAll.filter(function(k) { return S(k[1]) === S(prg[0]); });
      var kegWithSub = kegList.map(function(keg) {
        var subs = subAll.filter(function(s) { return S(s[1]) === S(keg[0]); });
        return { row: keg, subs: subs };
      });
      res.programHirarki.push({ row: prg, kegiatan: kegWithSub });
    });

    // Master Risiko — filter UTAMA: tahun yang dipilih, KECUALI risiko
    // berstatus "Diterima"/"Diterima (Residual Tinggi)" dari tahun manapun
    // tetap ditampilkan sebagai riwayat keberhasilan (tidak hilang saat
    // ganti tahun, karena capaian itu tetap relevan untuk dilihat OPD).
    var shm = ss.getSheetByName(SH_MAS);
    var tahunSet = {};
    if (shm) {
      RS(shm, 32).forEach(function(r) {
        if (!S(r[0])) return;
        if (role !== "Admin" && NORM(r[1]) !== myOpd) return;

        var thnBaris = S(r[2]);
        if (thnBaris) tahunSet[thnBaris] = true;

        var statusSiklus = S(r[29]) || "Dimitigasi";
        var statusDiterima = (statusSiklus === "Diterima" || statusSiklus === "Diterima (Residual Tinggi)");

        // Terapkan filter tahun HANYA jika tahunFilter diisi DAN baris ini
        // BUKAN status diterima (status diterima selalu lolos filter tahun).
        if (tahunFilter && !statusDiterima && thnBaris !== tahunFilter) return;

        var jenis = S(r[3]);
        var warna = S(r[18]).toLowerCase();
        var prior = S(r[19]);
        if (jenis === "Strategis") res.strategis.push(r);
        else                       res.operasional.push(r);
        if (prior === "Ya") res.prioritas.push(r);
        res.stat.total++;
        if      (warna === "merah")  res.stat.merah++;
        else if (warna === "orange") res.stat.orange++;
        else if (warna === "kuning") res.stat.kuning++;
        else if (warna === "hijau")  res.stat.hijau++;
        else                         res.stat.biru++;
      });
    }
    res.tahunTersedia = Object.keys(tahunSet).sort(function(a,b){ return N(b)-N(a); });

    // Monitoring RTP — ikut filter ID risiko yang sudah lolos di atas, supaya
    // konsisten satu sumber kebenaran (bukan filter tahun terpisah, karena
    // baris Monitoring tidak selalu punya kolom Tahun yang diisi konsisten).
    var idRisikoTampil = {};
    res.strategis.concat(res.operasional).forEach(function(r){ idRisikoTampil[S(r[0])] = true; });

    var shn = ss.getSheetByName(SH_MON);
    if (shn) {
      RS(shn, 29).forEach(function(r) {
        if (!S(r[0])) return;
        if (role !== "Admin" && NORM(r[2]) !== myOpd) return;
        if (tahunFilter && !idRisikoTampil[S(r[1])]) return;
        res.rtp.push(r);
      });
    }

    // Evaluasi — sama, ikut ID risiko yang sedang tampil.
    var she = ss.getSheetByName(SH_EVL);
    if (she) {
      RS(she, 26).forEach(function(r) {
        if (!S(r[0])) return;
        if (role !== "Admin" && NORM(r[2]) !== myOpd) return;
        if (tahunFilter && !idRisikoTampil[S(r[1])]) return;
        res.evaluasi.push(r);
      });
    }

    return res;

  } catch(e) {
    return {
      ok:false, msg: e.toString(),
      ks:null, programHirarki:[],
      strategis:[], operasional:[], prioritas:[], rtp:[], evaluasi:[], tahunTersedia:[],
      stat:{ total:0, merah:0, orange:0, kuning:0, hijau:0, biru:0 }
    };
  }
}

// ============================================================
// DAFTAR RISIKO UNTUK DROPDOWN EVALUASI
// ============================================================
// ============================================================
// DAFTAR TAHUN YANG PUNYA DATA RISIKO UNTUK OPD TERTENTU
// Dipakai mengisi dropdown pemilih tahun di topbar. Selalu menyertakan
// tahun berjalan (sekalipun belum ada data), supaya OPD bisa langsung
// mulai input risiko tahun ini tanpa harus ada data dulu.
// ============================================================
// Daftar tahun yang bisa dipilih di dropdown Tahun (topbar). SEBELUMNYA
// hanya menampilkan tahun yang SUDAH ADA datanya -- ini menyulitkan user
// untuk browsing/melihat risiko di tahun lain atau memulai Risk Register
// baru untuk tahun yang belum pernah diisi sama sekali. Sekarang selalu
// menyediakan rentang tahun yang wajar (tahun berjalan -3 s/d +2), DIGABUNG
// dengan tahun manapun yang kebetulan sudah punya data di luar rentang itu,
// supaya seluruh histori tetap bisa diakses. Setiap tahun juga disertai
// jumlah risiko yang sudah tercatat, supaya user tahu mana yang masih kosong.
function getDaftarTahunOPD(opd, role) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var myOpd = NORM(opd);
    var thnSkrg = new Date().getFullYear();
    var jumlahPerTahun = {};

    for (var y = thnSkrg - 3; y <= thnSkrg + 2; y++) jumlahPerTahun[String(y)] = 0;

    if (sm) {
      RS(sm, 32).forEach(function(r) {
        if (!S(r[0])) return;
        if (role !== "Admin" && NORM(r[1]) !== myOpd) return;
        var thn = S(r[2]);
        if (!thn) return;
        if (jumlahPerTahun[thn] === undefined) jumlahPerTahun[thn] = 0;
        jumlahPerTahun[thn]++;
      });
    }

    return Object.keys(jumlahPerTahun)
      .sort(function(a,b){ return N(b)-N(a); })
      .map(function(t){ return { tahun: t, jumlah: jumlahPerTahun[t] }; });
  } catch(e) {
    return [{ tahun: String(new Date().getFullYear()), jumlah: 0 }];
  }
}

// ============================================================
// FORM 8 — PENGKOMUNIKASIAN KEGIATAN PENGENDALIAN
// "Rencana dan Realisasi atas Pengkomunikasian atas Kegiatan
// Pengendalian yang Dibangun" sesuai Lampiran Perbup.
// ============================================================
function simpanKomunikasi(p) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KOM);
    if (!sh) return { ok:false, msg:"Sheet komunikasi tidak ada." };
    if (!S(p.kegiatan)) return { ok:false, msg:"Kegiatan Pengendalian wajib diisi." };
    pastikanKolom(sh, 14, "Link_Bukti_Dukung");
    var id = S(p.id) || ("KOM-" + TS());
    var row = [id, S(p.id_risiko), S(p.opd), S(p.tahun||2026), S(p.kode_risiko),
               S(p.kegiatan), S(p.media), S(p.penyedia), S(p.penerima),
               S(p.rencana_waktu), S(p.realisasi_waktu), S(p.keterangan), new Date(),
               S(p.link_bukti) || "-"];
    if (S(p.id)) {
      var rows = RS(sh, 1);
      for (var i = 0; i < rows.length; i++) {
        if (S(rows[i][0]) === S(p.id)) {
          sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
          SpreadsheetApp.flush();
          return { ok:true, msg:"Data komunikasi pengendalian diperbarui." };
        }
      }
    }
    sh.appendRow(row);
    sh.getRange(sh.getLastRow(), 5, 1, 1).setNumberFormat("@");
    SpreadsheetApp.flush();
    return { ok:true, msg:"Data komunikasi pengendalian disimpan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

function getDaftarKomunikasi(opd, tahun) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KOM);
    if (!sh) return [];
    var myOpd = NORM(opd);
    return RS(sh, 14).filter(function(r) {
      if (!S(r[0])) return false;
      if (NORM(r[2]) !== myOpd) return false;
      if (tahun && S(r[3]) !== S(tahun)) return false;
      return true;
    });
  } catch(e) { return []; }
}

function hapusEvaluasi(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_EVL);
    if (!sh) return { ok:false, msg:"Sheet evaluasi tidak ditemukan." };
    var rows = RS(sh, 1);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(id)) {
        sh.deleteRow(i + 2);
        SpreadsheetApp.flush();
        return { ok:true, msg:"Riwayat evaluasi berhasil dihapus." };
      }
    }
    return { ok:false, msg:"Data evaluasi tidak ditemukan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

function hapusKomunikasi(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_KOM);
    if (!sh) return { ok:false, msg:"Sheet tidak ditemukan." };
    var rows = RS(sh, 1);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(id)) {
        sh.deleteRow(i + 2);
        SpreadsheetApp.flush();
        return { ok:true, msg:"Data dihapus." };
      }
    }
    return { ok:false, msg:"Data tidak ditemukan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// FORM 9 — PEMANTAUAN KEGIATAN PENGENDALIAN
// "Rencana dan Realisasi atas Pengkomunikasian atas Kegiatan
// Pengendalian Intern yang Dibutuhkan" sesuai Lampiran Perbup.
// ============================================================
function simpanPemantauan(p) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_PMT);
    if (!sh) return { ok:false, msg:"Sheet pemantauan tidak ada." };
    if (!S(p.kegiatan)) return { ok:false, msg:"Kegiatan Pengendalian wajib diisi." };
    pastikanKolom(sh, 13, "Link_Bukti_Dukung");
    var id = S(p.id) || ("PMT-" + TS());
    var row = [id, S(p.id_risiko), S(p.opd), S(p.tahun||2026), S(p.kode_risiko),
               S(p.kegiatan), S(p.bentuk_metode), S(p.penanggung_jawab),
               S(p.rencana_waktu), S(p.realisasi_waktu), S(p.keterangan), new Date(),
               S(p.link_bukti) || "-"];
    if (S(p.id)) {
      var rows = RS(sh, 1);
      for (var i = 0; i < rows.length; i++) {
        if (S(rows[i][0]) === S(p.id)) {
          sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
          SpreadsheetApp.flush();
          return { ok:true, msg:"Data pemantauan pengendalian diperbarui." };
        }
      }
    }
    sh.appendRow(row);
    sh.getRange(sh.getLastRow(), 5, 1, 1).setNumberFormat("@");
    SpreadsheetApp.flush();
    return { ok:true, msg:"Data pemantauan pengendalian disimpan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

function getDaftarPemantauan(opd, tahun) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_PMT);
    if (!sh) return [];
    var myOpd = NORM(opd);
    return RS(sh, 13).filter(function(r) {
      if (!S(r[0])) return false;
      if (NORM(r[2]) !== myOpd) return false;
      if (tahun && S(r[3]) !== S(tahun)) return false;
      return true;
    });
  } catch(e) { return []; }
}

function hapusPemantauan(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_PMT);
    if (!sh) return { ok:false, msg:"Sheet tidak ditemukan." };
    var rows = RS(sh, 1);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(id)) {
        sh.deleteRow(i + 2);
        SpreadsheetApp.flush();
        return { ok:true, msg:"Data dihapus." };
      }
    }
    return { ok:false, msg:"Data tidak ditemukan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

function getDaftarRisiko(opd, role) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SH_MAS);
    if (!sh) return [];
    var myOpd = NORM(opd);

    // Peta RTP (Rencana Tindak Pengendalian) & Pengendalian yang Ada
    // terbaru per risiko, diambil dari MR_Monitoring, supaya bisa
    // langsung dipakai mengisi otomatis "Kegiatan Pengendalian" di
    // Form Komunikasi & Pemantauan Pengendalian saat risiko dipilih.
    var mapRtp = {}, mapPengAda = {};
    var sn = ss.getSheetByName(SH_MON);
    if (sn) {
      RS(sn, 29).forEach(function(m) {
        var idR = S(m[1]);
        if (idR) { mapRtp[idR] = S(m[9]) || ""; mapPengAda[idR] = S(m[7]) || ""; }
      });
    }

    return RS(sh, 32)
      .filter(function(r) {
        return S(r[0]) && (role==="Admin" || NORM(r[1])===myOpd);
      })
      .map(function(r) {
        var idR = S(r[0]);
        return {
          id:    idR,  opd:    S(r[1]), jenis: S(r[3]),
          kode:  S(r[7]),  uraian: S(r[8]), pemilik: S(r[9]),
          sebab: S(r[10]), sumber: S(r[11]), cuc:   S(r[12]),
          dampak_akibat: S(r[13]), pihak: S(r[14]),
          d:    N(r[15])||3, k: N(r[16])||3,
          skor: N(r[17]),  warna: S(r[18]), tingkat: S(r[20]),
          sasaran: S(r[4]), tingkatKode: S(r[27]), urusan: S(r[28]),
          tahun: S(r[2]), statusSiklus: S(r[29])||"Dimitigasi", jmlEvaluasi: N(r[30]),
          rtp: mapRtp[idR] || "", pengendalianAda: mapPengAda[idR] || ""
        };
      });
  } catch(e) { return []; }
}

// ============================================================
// CARRY-OVER RISIKO KE TAHUN BERIKUTNYA
// Mengambil SEMUA risiko pada tahun asal tertentu (untuk OPD yang
// login), TANPA memandang status siklusnya ("Dimitigasi", "Diterima",
// maupun "Diterima (Residual Tinggi)") — karena setiap tahun anggaran
// tetap wajib memiliki Risk Register sendiri sesuai ketentuan SPIP,
// sehingga seluruh risiko tahun asal perlu bisa dibawa/diperbarui ke
// tahun berikutnya, termasuk yang sudah "Diterima" (untuk dipantau
// ulang, siapa tahu levelnya berubah karena perubahan kondisi/kegiatan).
// Status siklus asal tetap ditampilkan agar OPD bisa menimbang mana
// yang benar-benar prioritas untuk dibawa.
// ============================================================
function getRisikoUntukCarryOver(opd, tahunAsal) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MAS);
    if (!sh) return [];
    var myOpd = NORM(opd);
    return RS(sh, 32)
      .filter(function(r) {
        return S(r[0]) && NORM(r[1]) === myOpd && S(r[2]) === S(tahunAsal);
      })
      .map(function(r) {
        return {
          id: S(r[0]), kode: S(r[7]), uraian: S(r[8]), pemilik: S(r[9]),
          sebab: S(r[10]), sumber: S(r[11]), cuc: S(r[12]),
          dampak_akibat: S(r[13]), pihak: S(r[14]),
          d: N(r[15])||3, k: N(r[16])||3, skor: N(r[17]), tingkat: S(r[20]),
          sasaran: S(r[4]), tingkatKode: S(r[27])||"ROO", urusan: S(r[28])||"04",
          id_sub: S(r[21]), nama_sub: S(r[22]), id_keg: S(r[23]), nama_keg: S(r[24]),
          id_prg: S(r[25]), nama_prg: S(r[26]), jmlEvaluasi: N(r[30]),
          statusSiklus: S(r[29]) || "Dimitigasi"
        };
      });
  } catch(e) { return []; }
}

// Menjalankan carry-over untuk daftar ID risiko terpilih: membuat baris
// baru di MR_Master untuk tahun tujuan, kode BARU (kosong agar diisi
// manual/otomatis seperti risiko baru biasa — TIDAK mewarisi kode lama
// karena urutan tahun berbeda), dengan Carry_Dari_ID menunjuk ke ID asal
// agar riwayat tetap bisa ditelusuri.
function jalankanCarryOver(opd, tahunTujuan, daftarIdRisiko) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var sn = ss.getSheetByName(SH_MON);
    if (!sm) { lock.releaseLock(); return { ok:false, msg:"Sheet master tidak ditemukan." }; }
    if (!daftarIdRisiko || !daftarIdRisiko.length) {
      lock.releaseLock();
      return { ok:false, msg:"Tidak ada risiko yang dipilih untuk di-carry-over." };
    }

    var rowsM = RS(sm, 32);
    var sukses = 0;

    // Hitung urutan TERTINGGI yang sudah dipakai di tahun tujuan, per
    // kombinasi Tingkat+Urusan+OPD, SEKALI di awal (bukan per-risiko),
    // lalu increment lokal selama loop. Ini menghindari:
    //  - kode duplikat antar risiko dalam satu batch carry-over yang sama
    //  - race condition dari lock release/acquire berulang per risiko
    //  - placeholder "XX" yang sebenarnya tidak perlu lagi karena kode
    //    OPD sekarang selalu pasti diketahui dari tabel resmi Perbup
    var counterMap = {}; // key: "TINGKAT.URUSAN.OPDCODE" -> urutan tertinggi saat ini

    function urutanTerkiniUntuk(tingkat, urusan, opdCode, thnStr) {
      var key = tingkat + "." + urusan + "." + opdCode;
      if (counterMap.hasOwnProperty(key)) return counterMap[key];
      var prefixCari = (tingkat + "." + thnStr + "." + urusan + "." + opdCode + ".").toUpperCase();
      var maxUrutan = 0;
      rowsM.forEach(function(r) {
        var kodeBaris = S(r[7]);
        if (!kodeBaris) return;
        var kodeNorm = kodeBaris.toUpperCase().replace(/\s+/g, "");
        if (kodeNorm.indexOf(prefixCari.replace(/\s+/g, "")) === 0) {
          var m = kodeNorm.match(/(\d+)$/);
          if (m) {
            var n = parseInt(m[1], 10);
            if (!isNaN(n) && n > maxUrutan) maxUrutan = n;
          }
        }
      });
      counterMap[key] = maxUrutan;
      return maxUrutan;
    }

    daftarIdRisiko.forEach(function(idAsal) {
      var src = null;
      for (var i = 0; i < rowsM.length; i++) {
        if (S(rowsM[i][0]) === S(idAsal)) { src = rowsM[i]; break; }
      }
      if (!src) return;
      if (rowsM.some(function(r) { return S(r[31]) === S(idAsal) && S(r[2]) === String(tahunTujuan); })) return; // sudah pernah disalin
      rowsM.push(["","",String(tahunTujuan),"","","","","","","","","","","","","","","","","","","","","","","","","","","","",S(idAsal)]);

      var tingkat = S(src[27]) || "ROO";
      // Kode urusan HARUS 2 digit (01-04). Jika sel sumber sempat tersimpan
      // sebagai Number (mis. dari baris lama sebelum kolom ini dipaksa Plain
      // Text), S() akan menghasilkan "4" bukan "04" — maka di sini dipaksa
      // pad ke 2 digit supaya format kode risiko selalu konsisten.
      var urusanMentah = S(src[28]) || "04";
      var urusan = urusanMentah.replace(/\D/g, "").padStart(2, "0").slice(-2);
      if (["01","02","03","04"].indexOf(urusan) === -1) urusan = "04";
      var opdCode = (tingkat === "RSP") ? "01" : getKodeOpdResmi(opd);
      var thnStr  = String(tahunTujuan).slice(-2);
      var key     = tingkat + "." + urusan + "." + opdCode;

      var urutanLama = urutanTerkiniUntuk(tingkat, urusan, opdCode, thnStr);
      var urutanBaru = urutanLama + 1;
      counterMap[key] = urutanBaru; // increment lokal untuk risiko berikutnya dalam batch ini
      var kodeBaru = tingkat + "." + thnStr + "." + urusan + "." + opdCode + "." + String(urutanBaru).padStart(2, "0");

      var id = "RSK-" + TS() + "-" + sukses;
      var newRow = src.slice(); // salin semua kolom dari baris asal
      newRow[0]  = id;                 // ID_Risiko baru
      newRow[2]  = String(tahunTujuan);// Tahun
      newRow[7]  = kodeBaru;           // Kode_Risiko baru, otomatis berurutan
      newRow[29] = "Dimitigasi";       // Status_Siklus direset (siklus baru dimulai)
      newRow[30] = 0;                  // Jumlah_Evaluasi direset
      newRow[31] = S(idAsal);          // Carry_Dari_ID -> jejak ke risiko asal

      sm.appendRow(newRow);
      var rowBaru = sm.getLastRow();
      sm.getRange(rowBaru, 8, 1, 1).setNumberFormat("@");
      sm.getRange(rowBaru, 28, 1, 1).setNumberFormat("@");
      sm.getRange(rowBaru, 29, 1, 1).setNumberFormat("@");

      // Buat entri Monitoring baru untuk risiko hasil carry-over.
      //
      // PRINSIP PENTING (sesuai arahan): RTP tahun lalu yang SUDAH
      // dijalankan (dan terbukti menurunkan skor, meski belum sampai di
      // bawah selera risiko -- mis. dari 25 ke 24) TIDAK diulang lagi
      // sebagai "RTP yang perlu dieksekusi". RTP itu sudah menjadi bagian
      // dari PENGENDALIAN YANG SUDAH ADA di tahun baru (digabung dengan
      // pengendalian awal yang sudah ada sebelumnya). Kolom "RTP" untuk
      // tahun baru justru dikosongkan dengan penanda jelas, supaya OPD
      // WAJIB mengidentifikasi RTP BARU lewat Evaluasi Risk Register agar
      // risiko benar-benar bisa turun sampai di bawah selera risiko.
      if (sn) {
        pastikanKolom(sn, 29, "Link_Bukti_Dukung");
        var rtpTerakhir = "-", pengAdaTerakhir = "-", celahTerakhir = "-", pjTerakhir = "-";
        var rowsN = RS(sn, 29);
        for (var j = 0; j < rowsN.length; j++) {
          if (S(rowsN[j][1]) === S(idAsal)) {
            rtpTerakhir = S(rowsN[j][9]) || "-";
            pengAdaTerakhir = S(rowsN[j][7]) || "-";
            celahTerakhir = S(rowsN[j][8]) || "-";
            pjTerakhir = S(rowsN[j][26]) || "-";
            break;
          }
        }

        var skorAkhirTahunLalu = N(src[17]) || 0;
        var pengAdaBaru = pengAdaTerakhir;
        if (rtpTerakhir && rtpTerakhir !== "-") {
          var jejakRtp = "RTP tahun " + S(src[2]) + " (skor akhir " + skorAkhirTahunLalu + "): \"" + rtpTerakhir + "\"";
          pengAdaBaru = (pengAdaTerakhir && pengAdaTerakhir !== "-")
            ? (pengAdaTerakhir + " || " + jejakRtp)
            : jejakRtp;
        }
        var celahBaru = "Skor residual dari tahun " + S(src[2]) + " (" + skorAkhirTahunLalu + ") masih di atas selera risiko. Perlu diidentifikasi RTP baru untuk menurunkan risiko sampai di bawah selera risiko.";
        var RTP_PLACEHOLDER_CARRYOVER = "(Belum diidentifikasi \u2014 perlu RTP baru, lakukan Evaluasi Risk Register)";

        sn.appendRow([
          "MON-" + TS() + "-" + sukses, id, S(opd), (tingkat==="ROO"?"Operasional":"Strategis"),
          kodeBaru, S(src[8]), S(src[9]), pengAdaBaru, celahBaru, RTP_PLACEHOLDER_CARRYOVER,
          String(tahunTujuan), N(src[15])||3, N(src[16])||3, N(src[17]), S(src[18]), S(src[20]),
          "Belum Selesai", "Carry-over dari tahun " + S(src[2]) + " (ID asal: " + idAsal + "). RTP tahun lalu sudah dipindahkan ke Pengendalian yang Ada.", new Date(),
          "Tidak Terjadi", "-", "-", "-", "-", "Belum Dilaksanakan", "Risiko carry-over, siklus mitigasi baru dimulai \u2014 RTP baru perlu diidentifikasi",
          pjTerakhir, "-", "-"
        ]);
      }

      sukses++;
    });

    SpreadsheetApp.flush();
    var msg = sukses + " risiko berhasil di-carry-over ke tahun " + tahunTujuan + " dengan kode baru otomatis berurutan.";
    return { ok:true, msg: msg, jumlah: sukses };
  } catch(e) {
    return { ok:false, msg:"Gagal carry-over: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}


// ============================================================
// Update status pelaksanaan RTP di lapangan dari modal "Update Pantauan
// Risiko". SENGAJA TIDAK menerima/mengubah Dampak, Kemungkinan, Skor,
// Warna, maupun Tingkat Risiko -- nilai risiko (D x K) hanya boleh
// berubah lewat proses Evaluasi Risk Register yang resmi (simpanEvaluasiRR).
// Ini menutup celah supaya skor tidak bisa "diturunkan diam-diam" hanya
// dengan memperbarui status pantauan biasa.
function updateMonitoring(idMon, status, catatan) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sn = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MON);
    if (!sn) return { ok:false, msg:"Sheet monitoring tidak ditemukan." };
    var ids = RS(sn, 1);

    // Status_Mitigasi (kolom 17, generik) dan Status_Efektivitas_RTP (kolom
    // 25, sesuai Form 10 Perbup) HARUS sinkron — keduanya bisa diubah dari
    // modal "Update Pantauan Risiko" ini ATAU dari Form 10, jadi disamakan
    // di sini supaya badge dan filter di seluruh aplikasi selalu konsisten.
    var statusEfektivitasValid = [
      "Belum Dilaksanakan",
      "Sudah Dilaksanakan - Efektif",
      "Sudah Dilaksanakan - Belum Efektif",
      "Sudah Dilaksanakan - Efektivitas Belum Dapat Diukur"
    ];
    var statusMasuk = S(status);
    var statusEfektivitasBaru = statusEfektivitasValid.indexOf(statusMasuk) >= 0
      ? statusMasuk
      : "Belum Dilaksanakan";

    for (var i = 0; i < ids.length; i++) {
      if (S(ids[i][0]) === S(idMon)) {
        var row = i + 2;
        sn.getRange(row, 17).setValue(statusMasuk);       // Status_Mitigasi
        sn.getRange(row, 18).setValue(S(catatan));         // Catatan
        sn.getRange(row, 19).setValue(new Date());         // Tgl_Update
        sn.getRange(row, 25).setValue(statusEfektivitasBaru); // Status_Efektivitas_RTP
        SpreadsheetApp.flush();
        return { ok:true, msg:"Status pelaksanaan RTP diperbarui. Skor risiko TIDAK berubah — untuk menilai ulang & menurunkan skor, gunakan menu Evaluasi Risk Register." };
      }
    }
    return { ok:false, msg:"ID Monitoring tidak ditemukan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// UPDATE PENCATATAN KEJADIAN RISIKO & STATUS EFEKTIVITAS RTP
// Sesuai Form 10 Lampiran Perbup ("Pencatatan Kejadian Risiko dan
// Pelaksanaan RTP"). Mencatat apakah risiko BENAR-BENAR TERJADI pada
// tahun berjalan (tanggal, sebab, dampak aktual) dan menilai apakah RTP
// yang sudah dilaksanakan TERBUKTI EFEKTIF di lapangan.
// Status_Efektivitas_RTP punya 4 pilihan baku:
//   - "Belum Dilaksanakan"              : RTP belum mulai dijalankan
//   - "Sudah Dilaksanakan - Efektif"    : dijalankan & terbukti menurunkan risiko
//   - "Sudah Dilaksanakan - Belum Efektif" : dijalankan tapi risiko tetap terjadi/tinggi
//   - "Sudah Dilaksanakan - Efektivitas Belum Dapat Diukur" : terlalu dini dinilai
// ============================================================
function updateKejadianRTP(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sn = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MON);
    if (!sn) return { ok:false, msg:"Sheet monitoring tidak ditemukan." };
    if (!S(p.id_mon)) return { ok:false, msg:"ID Monitoring tidak valid." };
    pastikanKolom(sn, 29, "Link_Bukti_Dukung");

    var statusValid = [
      "Belum Dilaksanakan",
      "Sudah Dilaksanakan - Efektif",
      "Sudah Dilaksanakan - Belum Efektif",
      "Sudah Dilaksanakan - Efektivitas Belum Dapat Diukur"
    ];
    var status = S(p.status_efektivitas);
    if (statusValid.indexOf(status) === -1) status = "Belum Dilaksanakan";

    var rows = RS(sn, 29);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(p.id_mon)) {
        var row = i + 2;
        sn.getRange(row, 20).setValue(S(p.tgl_kejadian) || "Tidak Terjadi"); // Tgl_Kejadian
        sn.getRange(row, 21).setValue(S(p.sebab_kejadian) || "-");          // Sebab_Kejadian
        sn.getRange(row, 22).setValue(S(p.dampak_kejadian) || "-");         // Dampak_Kejadian
        sn.getRange(row, 23).setValue(S(p.rencana_waktu) || "-");           // Rencana_Waktu_RTP
        sn.getRange(row, 24).setValue(S(p.realisasi_waktu) || "-");         // Realisasi_Waktu_RTP
        sn.getRange(row, 25).setValue(status);                              // Status_Efektivitas_RTP
        sn.getRange(row, 26).setValue(S(p.keterangan) || "-");              // Keterangan_Efektivitas
        sn.getRange(row, 19).setValue(new Date());                         // Tgl_Update
        if (p.penanggung_jawab_rtp !== undefined) sn.getRange(row, 27).setValue(S(p.penanggung_jawab_rtp) || "-"); // Penanggung_Jawab_RTP
        if (p.target_waktu_penyelesaian !== undefined) sn.getRange(row, 28).setValue(S(p.target_waktu_penyelesaian) || "-"); // Target_Waktu_Penyelesaian
        if (p.link_bukti !== undefined) sn.getRange(row, 29).setValue(S(p.link_bukti) || "-"); // Link_Bukti_Dukung

        // Status_Mitigasi (kolom 17) ikut diselaraskan dengan status efektivitas,
        // supaya tabel ringkasan lama tetap konsisten dengan pencatatan baru ini.
        // CATATAN PENTING: status "Efektif" di sini HANYA mencatat persepsi/
        // klaim pelaksana lapangan (Form 10) — TIDAK mengubah skor (D x K)
        // maupun status prioritas risiko di Form 7. Perubahan skor & turunnya
        // status prioritas HANYA sah melalui proses Evaluasi Risk Register
        // (simpanEvaluasiRR), yang menilai ulang D/K secara resmi. Ini
        // sengaja dipisahkan supaya klaim "efektif" semata tanpa penilaian
        // ulang tidak langsung menurunkan status risiko yang skornya
        // sebenarnya masih tinggi.
        var statusMitigasiBaru = (status === "Sudah Dilaksanakan - Efektif")
          ? "Selesai \u2014 Efektif" : "Berlanjut";
        if (status === "Belum Dilaksanakan") statusMitigasiBaru = "Belum Selesai";
        sn.getRange(row, 17).setValue(statusMitigasiBaru);

        SpreadsheetApp.flush();
        return {
          ok:true,
          status: status,
          idRisiko: S(rows[i][1]),
          kode: S(rows[i][4]),
          uraian: S(rows[i][5]),
          rtpSaatIni: S(rows[i][9]),
          msg:"Pencatatan kejadian risiko & status efektivitas RTP berhasil diperbarui."
        };
      }
    }
    return { ok:false, msg:"ID Monitoring tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// UPDATE CEPAT: PEMILIK/PENANGGUNG JAWAB & TARGET WAKTU PENYELESAIAN
// Sesuai Form 7 Lampiran Perbup ("RTP atas Pengendalian yang sudah ada").
// Dipisah dari updateKejadianRTP supaya bisa diedit cepat langsung dari
// tabel tanpa harus buka modal Form 10 yang lengkap.
// ============================================================
function updatePenanggungJawabRTP(idMon, penanggungJawab, targetWaktu) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sn = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MON);
    if (!sn) return { ok:false, msg:"Sheet monitoring tidak ditemukan." };
    var rows = RS(sn, 29);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(idMon)) {
        var row = i + 2;
        sn.getRange(row, 27).setValue(S(penanggungJawab) || "-");
        sn.getRange(row, 28).setValue(S(targetWaktu) || "-");
        SpreadsheetApp.flush();
        return { ok:true, msg:"Penanggung Jawab & Target Waktu Penyelesaian diperbarui." };
      }
    }
    return { ok:false, msg:"ID Monitoring tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// SIMPAN EVALUASI RR
// ============================================================
// ============================================================
// SIMPAN EVALUASI RTP — INTI SIKLUS PENGELOLAAN RISIKO
// Alur: Identifikasi -> Mitigasi (RTP) -> Evaluasi -> 3 kemungkinan:
//   a) EFEKTIF, skor turun ke Rendah/Sangat Rendah (<=11) -> status
//      MR_Master diubah jadi "Diterima" (risiko residual, sesuai
//      selera risiko Perbup, tidak perlu RTP lagi).
//   b) EFEKTIF SEBAGIAN, skor turun tapi masih >11 -> tetap
//      "Dimitigasi", RTP baru menggantikan RTP lama di MR_Monitoring,
//      siklus berlanjut (pantau lagi periode berikutnya).
//   c) TIDAK EFEKTIF, skor tetap/naik -> tetap "Dimitigasi", RTP WAJIB
//      diganti (kolom rtp_baru berisi RTP pengganti), OPD yang
//      memutuskan strategi penggantian RTP sepenuhnya.
// Setiap evaluasi menambah Jumlah_Evaluasi di MR_Master sebagai
// jejak berapa kali risiko ini sudah direview.
// ============================================================
// ============================================================
// RIWAYAT LINTAS TAHUN (Cross-Year History)
// Mengikuti jejak Carry_Dari_ID (kolom 32/index 31 di MR_Master) untuk
// merangkai SELURUH riwayat sebuah risiko dari tahun ke tahun -- termasuk
// setiap siklus Evaluasi Risk Register di masing-masing tahun -- menjadi
// satu linimasa utuh. Ini memastikan histori (mis. skor 25 -> 24 -> ...)
// TETAP bisa ditelusuri walau risiko sudah beberapa kali di-carry-over
// ke tahun-tahun berikutnya dengan ID_Risiko yang baru setiap tahunnya.
// ============================================================
function getRiwayatLintasTahun(idRisiko) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var se = ss.getSheetByName(SH_EVL);
    if (!sm) return [];
    var rowsM = RS(sm, 32);
    var rowsE = se ? RS(se, 26) : [];

    var byId = {};
    rowsM.forEach(function(r){ byId[S(r[0])] = r; });
    if (!byId[S(idRisiko)]) return [];

    // Telusuri MUNDUR ke akar rantai (risiko paling awal sebelum carry-over pertama)
    var rootId = S(idRisiko);
    var guard = 0;
    while (byId[rootId] && S(byId[rootId][31]) && byId[S(byId[rootId][31])] && guard < 50) {
      rootId = S(byId[rootId][31]);
      guard++;
    }

    // Dari akar, telusuri MAJU: kumpulkan semua ID yang carry_dari_id-nya
    // menunjuk balik ke rantai ini (bisa lebih dari satu tahun ke depan)
    var chain = [rootId];
    var changed = true, guard2 = 0;
    while (changed && guard2 < 50) {
      changed = false; guard2++;
      rowsM.forEach(function(r) {
        var id = S(r[0]);
        var dari = S(r[31]);
        if (dari && chain.indexOf(dari) !== -1 && chain.indexOf(id) === -1) {
          chain.push(id);
          changed = true;
        }
      });
    }

    return chain
      .filter(function(id){ return byId[id]; })
      .sort(function(a,b){ return N(byId[a][2]) - N(byId[b][2]); })
      .map(function(id) {
        var r = byId[id];
        var evalTahunIni = rowsE.filter(function(e){ return S(e[1]) === id; })
          .sort(function(a,b){ return new Date(a[25]) - new Date(b[25]); })
          .map(function(e) {
            return {
              jenisEval: S(e[3]), skorLama: N(e[14]), rtpLama: S(e[16]),
              alasan: S(e[17]), skorBaru: N(e[20]), tingkatBaru: S(e[22]),
              rtpBaru: S(e[23]), status: S(e[24]), tgl: S(e[25])
            };
          });
        return {
          id: id, kode: S(r[7]), tahun: S(r[2]), uraian: S(r[8]),
          skorAwal: N(r[17]), tingkatAwal: S(r[20]), warnaAwal: S(r[18]),
          statusSiklus: S(r[29]) || "Dimitigasi", isCurrent: id === S(idRisiko),
          evaluasi: evalTahunIni
        };
      });
  } catch(e) { return []; }
}

function simpanEvaluasiRR(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var se = ss.getSheetByName(SH_EVL);
    var sm = ss.getSheetByName(SH_MAS);
    var sn = ss.getSheetByName(SH_MON);
    if (!se || !sm) return { ok:false, msg:"Sheet evaluasi/master tidak ditemukan." };
    if (!S(p.kode))    return { ok:false, msg:"Kode Risiko wajib diisi." };
    if (!S(p.uraian))  return { ok:false, msg:"Uraian Risiko wajib diisi." };

    var jEval = S(p.jenis_eval) || "Evaluasi_RTP";

    // ---- Kasus: Risiko Baru ditemukan saat evaluasi (bukan siklus existing) ----
    if (jEval === "Risiko_Baru") {
      if (!S(p.rtp_baru)) { return { ok:false, msg:"RTP Baru wajib diisi." }; }
      var ts0 = TS();
      var aB0 = HR(p.d_baru, p.k_baru);
      se.appendRow([
        "EVL-"+ts0, S(p.id_risiko), S(p.opd), jEval, S(p.kode), S(p.uraian),
        S(p.pemilik), S(p.sebab), S(p.sumber), S(p.cuc), S(p.dampak_akibat), S(p.pihak),
        N(p.d_lama)||0, N(p.k_lama)||0, N(p.skor_lama)||0, S(p.zona_lama), S(p.rtp_lama), S(p.alasan),
        N(p.d_baru)||3, N(p.k_baru)||3, aB0.skor, aB0.warna, aB0.tingkat, S(p.rtp_baru),
        "Selesai", new Date()
      ]);
      lock.releaseLock();
      var hasilBaru = simpanRisiko({
        opd: p.opd, tahun: p.tahun || new Date().getFullYear(),
        tingkat: S(p.tingkat_risiko)||"ROO", urusan: S(p.urusan||""),
        kode: p.kode, uraian: p.uraian, pemilik: p.pemilik,
        sasaran: p.sasaran||"", indikator:"", tahapan:"",
        sebab: p.sebab||"", sumber: p.sumber||"Internal", cuc: p.cuc||"C",
        dampak_akibat: p.dampak_akibat||"", pihak: p.pihak||"",
        d: p.d_baru, k: p.k_baru, pengendalian:"-", celah:"-", rtp: p.rtp_baru
      });
      if (!hasilBaru.ok) return hasilBaru;
      SpreadsheetApp.flush();
      return { ok:true, msg:"Risiko Baru ["+S(p.kode)+"] ditambahkan ke register. Skor: "+aB0.skor+" ("+aB0.tingkat+")" };
    }

    // ---- Kasus: Evaluasi RTP atas risiko yang sudah ada (siklus utama) ----
    if (!S(p.rtp_baru)) return { ok:false, msg:"RTP Baru/Lanjutan wajib diisi (boleh sama dengan RTP lama jika dinilai masih relevan)." };
    if (!S(p.id_risiko)) return { ok:false, msg:"ID Risiko tidak valid — pilih risiko dari daftar terlebih dahulu." };

    var ts   = TS();
    var aB   = HR(p.d_baru, p.k_baru);
    var aLama = N(p.skor_lama) || 0;

    // Tentukan hasil evaluasi berdasarkan perbandingan skor lama vs baru
    var hasilEvaluasi, statusBaru, keteranganHasil;
    if (aB.skor <= 11) {
      // Skor turun ke Rendah/Sangat Rendah -> sesuai selera risiko Perbup,
      // risiko residual ini DITERIMA, tidak perlu mitigasi lebih lanjut.
      hasilEvaluasi = "Efektif - Diterima";
      statusBaru = "Diterima";
      keteranganHasil = "RTP efektif menurunkan risiko ke level " + aB.tingkat + " (skor " + aB.skor + "). " +
                         "Risiko residual diterima sesuai selera risiko, tidak memerlukan RTP lanjutan.";
    } else if (aB.skor < aLama) {
      // Skor turun tapi belum masuk level diterima -> RTP cukup efektif,
      // tapi siklus mitigasi perlu berlanjut.
      hasilEvaluasi = "Efektif Sebagian";
      statusBaru = "Dimitigasi";
      keteranganHasil = "RTP menurunkan skor dari " + aLama + " ke " + aB.skor + ", namun masih di level " + aB.tingkat + ". " +
                         "Mitigasi berlanjut dengan RTP yang sama/disempurnakan.";
    } else {
      // Skor tetap atau naik -> RTP TIDAK efektif, OPD wajib mengganti
      // strategi RTP (keputusan sepenuhnya di tangan OPD).
      hasilEvaluasi = "Tidak Efektif - RTP Diganti";
      statusBaru = "Dimitigasi";
      keteranganHasil = "RTP sebelumnya TIDAK efektif (skor " + aLama + " -> " + aB.skor + ", tetap/naik). " +
                         "RTP diganti dengan strategi baru, siklus mitigasi diulang.";
    }

    se.appendRow([
      "EVL-"+ts, S(p.id_risiko), S(p.opd), jEval, S(p.kode), S(p.uraian),
      S(p.pemilik), S(p.sebab), S(p.sumber), S(p.cuc), S(p.dampak_akibat), S(p.pihak),
      N(p.d_lama)||0, N(p.k_lama)||0, aLama, S(p.zona_lama), S(p.rtp_lama), hasilEvaluasi,
      N(p.d_baru)||3, N(p.k_baru)||3, aB.skor, aB.warna, aB.tingkat, S(p.rtp_baru),
      "Selesai", new Date()
    ]);

    // ---- Update MR_Master: skor terbaru, status siklus, jumlah evaluasi ----
    var rowsM = RS(sm, 32);
    for (var i = 0; i < rowsM.length; i++) {
      if (S(rowsM[i][0]) === S(p.id_risiko)) {
        var rowIdx = i + 2;
        sm.getRange(rowIdx, 16).setValue(N(p.d_baru)||3);   // Skala_D
        sm.getRange(rowIdx, 17).setValue(N(p.k_baru)||3);   // Skala_K
        sm.getRange(rowIdx, 18).setValue(aB.skor);          // Skor_Risiko
        sm.getRange(rowIdx, 19).setValue(aB.warna);         // Warna_Zona
        sm.getRange(rowIdx, 20).setValue(aB.skor>11?"Ya":"Tidak"); // Status_Prioritas
        sm.getRange(rowIdx, 21).setValue(aB.tingkat);        // Tingkat_Risiko
        sm.getRange(rowIdx, 30).setValue(statusBaru);        // Status_Siklus
        var jmlEvalLama = N(rowsM[i][30]) || 0;
        sm.getRange(rowIdx, 31).setValue(jmlEvalLama + 1);   // Jumlah_Evaluasi
        break;
      }
    }

    // ---- Update MR_Monitoring: ganti RTP aktif & catat status terbaru ----
    if (sn) {
      pastikanKolom(sn, 29, "Link_Bukti_Dukung");
      var rowsN = RS(sn, 29);
      for (var j = 0; j < rowsN.length; j++) {
        if (S(rowsN[j][1]) === S(p.id_risiko)) {
          var rN = j + 2;
          var pengAdaLama = S(rowsN[j][7]) || "-";
          var rtpLamaAktif = S(rowsN[j][9]) || S(p.rtp_lama) || "-";

          if (hasilEvaluasi === "Tidak Efektif - RTP Diganti") {
            // ---- JEJAK RTP TIDAK EFEKTIF ----
            // Sesuai permintaan: RTP yang dinilai tidak efektif TIDAK dibuang
            // begitu saja, tapi jejaknya digabungkan ke kolom "Pengendalian
            // yang Ada" (Uraian Pengendalian Ada/Existing Control), digabung
            // dengan pengendalian awal yang sudah ada sebelumnya. Sehingga
            // pada siklus RTP yang baru muncul, riwayat percobaan sebelumnya
            // tetap terlihat & tidak hilang (jejak audit tetap utuh).
            var jejak = "RTP sebelumnya (dinilai TIDAK efektif pada evaluasi ke-" +
                        ((N(rowsM[i] ? rowsM[i][30] : 0)||0) + 1) + "): \"" + rtpLamaAktif + "\"" +
                        (S(p.alasan) ? " — Alasan: " + S(p.alasan) : "");
            var pengAdaGabungan = (pengAdaLama && pengAdaLama !== "-")
              ? (pengAdaLama + " || " + jejak)
              : jejak;
            sn.getRange(rN, 8).setValue(pengAdaGabungan);      // Pengendalian_Ada (gabungan + jejak)
            sn.getRange(rN, 9).setValue("RTP sebelumnya tidak efektif, wajib diganti strategi baru"); // Celah_Kelemahan
          }

          sn.getRange(rN, 10).setValue(S(p.rtp_baru));       // Rencana_RTP (diganti/lanjutan)
          sn.getRange(rN, 12).setValue(N(p.d_baru)||3);
          sn.getRange(rN, 13).setValue(N(p.k_baru)||3);
          sn.getRange(rN, 14).setValue(aB.skor);
          sn.getRange(rN, 15).setValue(aB.warna);
          sn.getRange(rN, 16).setValue(aB.tingkat);
          sn.getRange(rN, 17).setValue(statusBaru === "Diterima" ? "Selesai \u2014 Efektif" : "Berlanjut");
          sn.getRange(rN, 18).setValue(keteranganHasil);
          sn.getRange(rN, 19).setValue(new Date());

          // Status Efektivitas RTP (Form 10) ikut direset mengikuti hasil
          // evaluasi, supaya tampilan Form 7/Form 10 langsung konsisten
          // tanpa harus dicatat manual ulang lewat Form 10:
          //  - Diterima            -> langsung ditandai "Efektif"
          //  - Efektif Sebagian / Tidak Efektif -> RTP BARU dimulai dari
          //    "Belum Dilaksanakan" lagi (siklus baru), catatan kejadian
          //    & bukti dukung siklus lama direset karena sudah tidak
          //    relevan dengan RTP yang baru ini.
          if (statusBaru === "Diterima") {
            sn.getRange(rN, 25).setValue("Sudah Dilaksanakan - Efektif");
          } else {
            sn.getRange(rN, 20).setValue("Tidak Terjadi");
            sn.getRange(rN, 21).setValue("-");
            sn.getRange(rN, 22).setValue("-");
            sn.getRange(rN, 23).setValue("-");
            sn.getRange(rN, 24).setValue("-");
            sn.getRange(rN, 25).setValue("Belum Dilaksanakan");
            sn.getRange(rN, 26).setValue("RTP baru dimulai — " + keteranganHasil);
            sn.getRange(rN, 29).setValue("-"); // Link_Bukti_Dukung direset untuk siklus RTP baru
          }
          break;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      ok:true,
      hasil: hasilEvaluasi,
      statusBaru: statusBaru,
      skorBaru: aB.skor,
      tingkatBaru: aB.tingkat,
      msg: "Evaluasi disimpan — " + hasilEvaluasi + ". " + keteranganHasil
    };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// TERIMA RISIKO RESIDUAL TINGGI
// Untuk kasus: SEMUA opsi pengendalian yang realistis sudah dijalankan
// (RTP sudah dievaluasi, mungkin sudah diganti beberapa kali), namun
// skor risiko TETAP di level Sedang/Tinggi/Sangat Tinggi (>11). Berbeda
// dari status "Diterima" biasa (skor turun ke <=11 sesuai selera risiko
// Perbup), status ini adalah PENGECUALIAN yang harus didokumentasikan
// dengan justifikasi tertulis — karena Perbup mewajibkan risiko Sedang
// s/d Sangat Tinggi untuk DITANGANI, bukan diterima begitu saja.
// Keputusan sepenuhnya di tangan OPD (dicatat siapa & kapan), namun
// jejak keputusan tetap tersimpan utuh untuk keperluan reviu Inspektorat.
// ============================================================
function terimaResidualTinggi(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var sn = ss.getSheetByName(SH_MON);
    var se = ss.getSheetByName(SH_EVL);
    if (!sm) return { ok:false, msg:"Sheet master tidak ditemukan." };
    if (!S(p.id_risiko)) return { ok:false, msg:"ID Risiko tidak valid." };
    if (!S(p.justifikasi) || S(p.justifikasi).length < 20) {
      return { ok:false, msg:"Justifikasi wajib diisi dengan jelas (minimal 20 karakter) — jelaskan opsi pengendalian apa saja yang sudah dicoba dan mengapa skor tidak dapat diturunkan lebih lanjut." };
    }
    if (!S(p.penanggung_jawab)) return { ok:false, msg:"Penanggung Jawab Keputusan wajib diisi." };

    var rowsM = RS(sm, 32);
    var src = null, rowIdx = -1;
    for (var i = 0; i < rowsM.length; i++) {
      if (S(rowsM[i][0]) === S(p.id_risiko)) { src = rowsM[i]; rowIdx = i + 2; break; }
    }
    if (!src) return { ok:false, msg:"Risiko tidak ditemukan." };

    var skorSaatIni = N(src[17]);
    var tingkatSaatIni = S(src[20]);

    // Update status siklus di MR_Master
    sm.getRange(rowIdx, 30).setValue("Diterima (Residual Tinggi)"); // Status_Siklus

    // Catat sebagai entri Evaluasi (jejak audit, jenis khusus)
    if (se) {
      se.appendRow([
        "EVL-"+TS(), S(p.id_risiko), S(p.opd), "Penerimaan_Residual_Tinggi", S(src[7]), S(src[8]),
        S(src[9]), S(src[10]), S(src[11]), S(src[12]), S(src[13]), S(src[14]),
        N(src[15]), N(src[16]), skorSaatIni, S(src[18]), "(RTP terakhir, lihat Monitoring)", S(p.justifikasi),
        N(src[15]), N(src[16]), skorSaatIni, S(src[18]), tingkatSaatIni,
        "Diterima sebagai risiko residual oleh: " + S(p.penanggung_jawab),
        "Selesai - Diterima (Eksepsi)", new Date()
      ]);
    }

    // Update Monitoring jadi "Selesai - Diterima (Residual Tinggi)" dengan catatan justifikasi
    if (sn) {
      var rowsN = RS(sn, 28);
      for (var j = 0; j < rowsN.length; j++) {
        if (S(rowsN[j][1]) === S(p.id_risiko)) {
          var rN = j + 2;
          sn.getRange(rN, 17).setValue("Selesai - Diterima (Residual Tinggi)");
          sn.getRange(rN, 18).setValue(
            "EKSEPSI: Risiko diterima pada skor " + skorSaatIni + " (" + tingkatSaatIni + ") oleh " +
            S(p.penanggung_jawab) + " pada " + new Date().toLocaleDateString("id-ID", { timeZone: "Asia/Makassar" }) +
            ". Justifikasi: " + S(p.justifikasi)
          );
          sn.getRange(rN, 19).setValue(new Date());
          break;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: "Risiko [" + S(src[7]) + "] ditandai sebagai DITERIMA (Residual Tinggi) pada skor " + skorSaatIni +
           " (" + tingkatSaatIni + "). Keputusan tercatat oleh " + S(p.penanggung_jawab) + " dan dapat direviu kapan saja."
    };
  } catch(e) {
    return { ok:false, msg:"Gagal: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// Membatalkan status "Diterima (Residual Tinggi)" — mengembalikan risiko
// ke status "Dimitigasi" jika ternyata perlu dikaji ulang/ada RTP baru
// yang ingin dicoba lagi. Dipakai bila keputusan eksepsi perlu direvisi.
function batalkanResidualTinggi(idRisiko) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sm = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MAS);
    if (!sm) return { ok:false, msg:"Sheet master tidak ditemukan." };
    var rows = RS(sm, 32);
    for (var i = 0; i < rows.length; i++) {
      if (S(rows[i][0]) === S(idRisiko)) {
        sm.getRange(i + 2, 30).setValue("Dimitigasi");
        SpreadsheetApp.flush();
        return { ok:true, msg:"Status dikembalikan ke 'Dimitigasi'. Risiko ini perlu RTP/evaluasi lanjutan kembali." };
      }
    }
    return { ok:false, msg:"Risiko tidak ditemukan." };
  } catch(e) {
    return { ok:false, msg:e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// UPDATE STATUS EVALUASI
// ============================================================
function updateStatusEval(idEval, status) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var se = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_EVL);
    if (!se) return { ok:false, msg:"Sheet tidak ditemukan." };
    var ids = RS(se, 1);
    for (var i = 0; i < ids.length; i++) {
      if (S(ids[i][0]) === S(idEval)) {
        se.getRange(i + 2, 25).setValue(S(status));
        SpreadsheetApp.flush();
        return { ok:true, msg:"Status diperbarui: " + status };
      }
    }
    return { ok:false, msg:"ID tidak ditemukan." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// HAPUS RISIKO
// ============================================================
function hapusRisiko(idRisiko) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    if (sm && sm.getLastRow() > 1) {
      var rows = RS(sm, 1);
      for (var i = rows.length - 1; i >= 0; i--) {
        if (S(rows[i][0]) === S(idRisiko)) sm.deleteRow(i + 2);
      }
    }
    // Hapus juga seluruh jejak terkait risiko ini di sheet lain, supaya
    // tidak ada data yatim (Komunikasi/Pemantauan yang menunjuk ke
    // risiko yang sudah tidak ada lagi di Risk Register).
    [SH_MON, SH_EVL, SH_KOM, SH_PMT].forEach(function(name) {
      var sh = ss.getSheetByName(name);
      if (!sh || sh.getLastRow() < 2) return;
      var col = RS(sh, 2);
      for (var i = col.length - 1; i >= 0; i--) {
        if (S(col[i][1]) === S(idRisiko)) sh.deleteRow(i + 2);
      }
    });
    SpreadsheetApp.flush();
    return { ok:true, msg:"Data risiko beserta seluruh data terkait (RTP, evaluasi, komunikasi, pemantauan) berhasil dihapus." };
  } catch(e) { return { ok:false, msg:e.toString() }; }
  finally { lock.releaseLock(); }
}

// ============================================================
// FITUR: RADAR RISIKO MANGKRAK (STALE RISK DETECTION)
// Tujuan: BUKAN alat approval/gatekeeping OPD, melainkan alat bantu
// pengingat & pengawasan non-blocking. Risiko dianggap "mangkrak" jika
// sudah melewati X hari sejak update terakhir di MR_Monitoring (RTP/
// Form 7) TANPA ada aktivitas pemantauan baru. OPD tetap bebas
// mengelola isi risikonya sendiri — fitur ini hanya menandai supaya
// tidak terlewat, baik oleh OPD sendiri maupun oleh Inspektorat.
// ============================================================
var BATAS_HARI_MANGKRAK_DEFAULT = 90; // ~3 bulan tanpa pemantauan dianggap mangkrak

// RS() memaksa SEMUA sel (termasuk Date) menjadi string via S(), yang untuk
// objek Date memanggil toLocaleDateString("id-ID") -> format "d/m/yyyy"
// (mis. "14/8/2026"). new Date("14/8/2026") TIDAK bisa diandalkan (mesin JS
// umumnya membaca format m/d/yyyy), jadi tanggal hasil RS() harus di-parse
// manual sesuai format id-ID ini.
function _parseTglID_(str) {
  var s = S(str);
  if (!s) return null;
  var parts = s.split("/");
  if (parts.length !== 3) return null;
  var d = parseInt(parts[0], 10), m = parseInt(parts[1], 10), y = parseInt(parts[2], 10);
  if (isNaN(d) || isNaN(m) || isNaN(y)) return null;
  var dt = new Date(y, m - 1, d);
  return isNaN(dt.getTime()) ? null : dt;
}

function getRisikoMangkrak(opd, role, tahun, batasHari) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sm = ss.getSheetByName(SH_MAS);
    var son = ss.getSheetByName(SH_MON);
    if (!sm) return { ok:false, msg:"Sheet Master tidak ditemukan." };

    var batas   = N(batasHari) || BATAS_HARI_MANGKRAK_DEFAULT;
    var myOpd   = NORM(opd);
    var tahunS  = S(tahun);
    var now     = new Date();
    var tz      = Session.getScriptTimeZone();

    var masterRows = sm.getLastRow() > 1 ? RS(sm, 27) : [];
    // Peta risiko yang relevan (sesuai tahun & role/opd)
    var riskMap = {};
    masterRows.forEach(function(r) {
      if (!S(r[0])) return;
      if (S(r[2]) !== tahunS) return;
      if (role !== "Admin" && NORM(r[1]) !== myOpd) return;
      riskMap[S(r[0])] = {
        id: S(r[0]), opd: S(r[1]), kode: S(r[7]), uraian: S(r[8]),
        pemilik: S(r[9]), skor: N(r[17]), warna: S(r[18]), tingkat: S(r[20])
      };
    });

    // Update terakhir per risiko, diambil dari kolom TglUpdate (index 18) di MR_Monitoring
    var lastUpdateMap = {};
    if (son && son.getLastRow() > 1) {
      RS(son, 19).forEach(function(r) {
        var idR = S(r[1]);
        if (!riskMap[idR]) return;
        var d = _parseTglID_(r[18]);
        if (!d) return;
        if (!lastUpdateMap[idR] || d > lastUpdateMap[idR]) lastUpdateMap[idR] = d;
      });
    }

    var hasil = [];
    Object.keys(riskMap).forEach(function(idR) {
      var rk = riskMap[idR];
      var lastD = lastUpdateMap[idR] || null;
      var hari = lastD ? Math.floor((now - lastD) / 86400000) : null;
      var statusMangkrak = (hari === null) ? "Belum Pernah Dipantau" : (hari >= batas ? "Mangkrak" : null);
      if (statusMangkrak) {
        hasil.push({
          id: rk.id, opd: rk.opd, kode: rk.kode, uraian: rk.uraian,
          pemilik: rk.pemilik, skor: rk.skor, warna: rk.warna, tingkat: rk.tingkat,
          hariSejakUpdate: hari, status: statusMangkrak,
          tglUpdateTerakhir: lastD ? Utilities.formatDate(lastD, tz, "dd/MM/yyyy") : "-"
        });
      }
    });

    // Urutkan: yang paling lama tidak dipantau di atas
    hasil.sort(function(a, b) {
      var ah = (a.hariSejakUpdate === null) ? 999999 : a.hariSejakUpdate;
      var bh = (b.hariSejakUpdate === null) ? 999999 : b.hariSejakUpdate;
      return bh - ah;
    });

    return { ok:true, batasHari: batas, total: hasil.length, data: hasil };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// ============================================================
// FITUR: SKOR MATURITAS / KELENGKAPAN REGISTER RISIKO PER OPD
// Bukan penilaian BENAR/SALAH isi risiko (itu wewenang OPD sebagai
// risk owner), melainkan checklist KELENGKAPAN PROSES pengelolaan
// risiko sesuai siklus Perbup MR: apakah tiap tahapan siklus sudah
// dijalankan. Cocok dipakai selaras dengan Penilaian Mandiri SPIP.
// ============================================================
var BOBOT_MATURITAS = {
  konteksStrategis:     10,
  konteksOperasional:   10,
  identifikasiRisiko:   20,
  pengendalianRTP:      20,
  pemantauanAktif:      15,
  evaluasiRR:           15,
  komunikasiPemantauan: 10
};

function _predikatMaturitas(skor) {
  if (skor >= 85) return { predikat: "Sangat Baik", warna: "hijau" };
  if (skor >= 70) return { predikat: "Baik",         warna: "biru"  };
  if (skor >= 55) return { predikat: "Cukup",         warna: "kuning" };
  return             { predikat: "Kurang",        warna: "merah" };
}

// Hitung skor maturitas 1 OPD memakai data mentah yang sudah dibaca (dataCache),
// supaya saat dipanggil untuk SEMUA OPD sheet cukup dibaca sekali saja.
function _hitungMaturitasOPD(opd, tahun, dataCache) {
  var myOpd  = NORM(opd);
  var tahunS = S(tahun);
  var now    = new Date();
  var batas  = BATAS_HARI_MANGKRAK_DEFAULT;

  var detail = {};

  // 1) Konteks Strategis — ada struktur Konteks (Tujuan Strategis) untuk OPD ini
  var adaKonteksStrategis = dataCache.konteks.some(function(r) { return NORM(r[1]) === myOpd && S(r[4]); });
  detail.konteksStrategis = { ok: adaKonteksStrategis, ket: adaKonteksStrategis ? "Sudah diisi" : "Belum diisi" };

  // 2) Konteks Operasional — ada Program/Kegiatan/Sub Kegiatan tahun berjalan untuk OPD ini
  var adaKonteksOperasional = dataCache.program.some(function(r) { return NORM(r[1]) === myOpd && S(r[0]); }); // struktur program tidak terikat tahun
  detail.konteksOperasional = { ok: adaKonteksOperasional, ket: adaKonteksOperasional ? "Sudah diisi" : "Belum diisi" };

  // 3) Identifikasi Risiko — ada risiko tercatat di Register tahun berjalan
  var risikoOpd = dataCache.master.filter(function(r) { return NORM(r[1]) === myOpd && S(r[2]) === tahunS; });
  var totalRisiko = risikoOpd.length;
  detail.identifikasiRisiko = { ok: totalRisiko > 0, ket: totalRisiko + " risiko tercatat" };
  var idRisikoSet = {};
  risikoOpd.forEach(function(r) { idRisikoSet[S(r[0])] = true; });

  // Data Monitoring milik risiko-risiko OPD ini
  var monOpd = dataCache.monitoring.filter(function(r) { return idRisikoSet[S(r[1])]; });
  var idPunyaRTP = {}, lastUpdatePerRisiko = {};
  monOpd.forEach(function(r) {
    var idR = S(r[1]);
    if (S(r[9])) idPunyaRTP[idR] = true; // kolom RTP terisi
    var d = _parseTglID_(r[18]);
    if (d) {
      if (!lastUpdatePerRisiko[idR] || d > lastUpdatePerRisiko[idR]) lastUpdatePerRisiko[idR] = d;
    }
  });
  var jmlPunyaRTP = Object.keys(idPunyaRTP).length;

  // 4) Pengendalian (RTP) — persentase risiko yang sudah punya RTP
  var pctRTP = totalRisiko > 0 ? (jmlPunyaRTP / totalRisiko) : 0;
  detail.pengendalianRTP = { ok: pctRTP >= 0.8, pct: Math.round(pctRTP * 100), ket: jmlPunyaRTP + " dari " + totalRisiko + " risiko punya RTP" };

  // 5) Pemantauan aktif — dari risiko yang sudah punya RTP, berapa % yang update
  //    terakhirnya masih dalam batas waktu (tidak mangkrak)
  var jmlAktif = 0;
  Object.keys(idPunyaRTP).forEach(function(idR) {
    var lastD = lastUpdatePerRisiko[idR];
    var hari = lastD ? Math.floor((now - lastD) / 86400000) : 999999;
    if (hari < batas) jmlAktif++;
  });
  var pctAktif = jmlPunyaRTP > 0 ? (jmlAktif / jmlPunyaRTP) : 0;
  detail.pemantauanAktif = { ok: pctAktif >= 0.8, pct: Math.round(pctAktif * 100), ket: jmlAktif + " dari " + jmlPunyaRTP + " risiko dengan RTP masih dipantau aktif" };

  // 6) Evaluasi Risk Register — pernah dilakukan evaluasi untuk risiko OPD ini
  var adaEvaluasi = dataCache.evaluasi.some(function(r) { return idRisikoSet[S(r[1])]; });
  detail.evaluasiRR = { ok: adaEvaluasi, ket: adaEvaluasi ? "Sudah pernah dievaluasi" : "Belum pernah dievaluasi" };

  // 7) Komunikasi & Pemantauan Kegiatan Pengendalian (Form 8 & 9) tahun berjalan
  var adaKom = dataCache.komunikasi.some(function(r) { return NORM(r[2]) === myOpd && S(r[3]) === tahunS; });
  var adaPmt = dataCache.pemantauan.some(function(r) { return NORM(r[2]) === myOpd && S(r[3]) === tahunS; });
  var okKomPmt = adaKom && adaPmt;
  detail.komunikasiPemantauan = { ok: okKomPmt, ket: (adaKom ? "Form 8 ada" : "Form 8 kosong") + ", " + (adaPmt ? "Form 9 ada" : "Form 9 kosong") };

  // Skor total berbobot
  var skor = 0;
  Object.keys(BOBOT_MATURITAS).forEach(function(k) {
    var d = detail[k];
    var bobot = BOBOT_MATURITAS[k];
    var capaian = (typeof d.pct === "number") ? (d.pct / 100) : (d.ok ? 1 : 0);
    skor += bobot * capaian;
  });
  skor = Math.round(skor * 10) / 10;

  var pr = _predikatMaturitas(skor);
  return {
    opd: opd, tahun: tahunS, skor: skor, predikat: pr.predikat, warna: pr.warna,
    totalRisiko: totalRisiko, detail: detail
  };
}

function _bacaDataCacheMaturitas_(tahun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shKS  = ss.getSheetByName(SH_KS);
  var shPrg = ss.getSheetByName(SH_PRG);
  var shMas = ss.getSheetByName(SH_MAS);
  var shMon = ss.getSheetByName(SH_MON);
  var shEvl = ss.getSheetByName(SH_EVL);
  var shKom = ss.getSheetByName(SH_KOM);
  var shPmt = ss.getSheetByName(SH_PMT);
  return {
    konteks:    (shKS  && shKS.getLastRow()  > 1) ? RS(shKS, 6)   : [],
    program:    (shPrg && shPrg.getLastRow() > 1) ? RS(shPrg, 3)  : [],
    master:     (shMas && shMas.getLastRow() > 1) ? RS(shMas, 27) : [],
    monitoring: (shMon && shMon.getLastRow() > 1) ? RS(shMon, 19) : [],
    evaluasi:   (shEvl && shEvl.getLastRow() > 1) ? RS(shEvl, 26) : [],
    komunikasi: (shKom && shKom.getLastRow() > 1) ? RS(shKom, 14) : [],
    pemantauan: (shPmt && shPmt.getLastRow() > 1) ? RS(shPmt, 13) : []
  };
}

// Dipanggil dari sisi OPD: skor maturitas OPD dirinya sendiri
function getMaturitasOPD(opd, tahun) {
  try {
    var cache = _bacaDataCacheMaturitas_(tahun);
    return { ok:true, data: _hitungMaturitasOPD(opd, tahun, cache) };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// Dipanggil dari sisi Admin: skor maturitas SEMUA OPD, diranking dari terendah
// (supaya OPD yang paling perlu didampingi terlihat lebih dulu)
function getMaturitasSemuaOPD(tahun) {
  try {
    var daftarOpd = getDaftarOPD(); // fungsi existing: daftar nama OPD resmi
    var cache = _bacaDataCacheMaturitas_(tahun);
    var hasil = daftarOpd.map(function(opd) { return _hitungMaturitasOPD(opd, tahun, cache); });
    hasil.sort(function(a, b) { return a.skor - b.skor; });
    var rata = hasil.length ? (hasil.reduce(function(s, r) { return s + r.skor; }, 0) / hasil.length) : 0;
    return { ok:true, rataRata: Math.round(rata * 10) / 10, data: hasil };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// ============================================================
// IMPORT PROGRAM/KEGIATAN/SUB KEGIATAN DARI OPD_DATA (master APBD 2026)
// Dipanggil oleh OPD saat pertama kali membuka Konteks Operasional,
// atau oleh Admin untuk memuat ulang/menambah OPD tertentu.
// Tidak menduplikasi: skip jika Program dengan kode yang sama untuk
// OPD tsb sudah ada.
// ============================================================
function importProgramDariMaster(opd, tahun) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss  = SpreadsheetApp.getActiveSpreadsheet();
    var shp = ss.getSheetByName(SH_PRG);
    var shk = ss.getSheetByName(SH_KEG);
    var shs = ss.getSheetByName(SH_SUB);
    if (!shp || !shk || !shs) return { ok:false, msg:"Sheet program/kegiatan/sub belum dibuat." };

    var data = getOpdMasterData(opd);
    if (!data) return { ok:false, msg:"Data master untuk OPD '" + opd + "' tidak ditemukan. Periksa kembali nama OPD pada akun Anda di sheet MR_Users — kemungkinan ada perbedaan penulisan dengan data master APBD 2026." };

    // Gunakan nama OPD persis seperti di akun login, agar konsisten dengan
    // baris-baris lain di MR_Program/MR_Kegiatan/MR_SubKeg untuk OPD ini.
    var opdTulis = opd;

    // Struktur (nama/kode) TIDAK terikat tahun, jadi pengecekan duplikat
    // di sini juga tidak perlu memandang tahun — begitu kode Program/
    // Kegiatan/Sub Kegiatan pernah diimpor, tidak akan digandakan lagi
    // di tahun manapun. Kalau ada perubahan nomenklatur APBD tahun
    // berikutnya, itu ditangani lewat edit manual di menu Konteks
    // Operasional, bukan lewat impor ulang.
    var existingPrgRows = RS(shp, 4).filter(function(r) { return NORM(r[1]) === NORM(opd); });
    var existingPrgCodes = {};
    existingPrgRows.forEach(function(r) { existingPrgCodes[S(r[2])] = S(r[0]); });

    var existingKegRows = RS(shk, 5).filter(function(r) { return NORM(r[2]) === NORM(opd); });
    var existingKegCodes = {};
    existingKegRows.forEach(function(r) { existingKegCodes[S(r[3])] = S(r[0]); });

    var existingSubRows = RS(shs, 6).filter(function(r) { return NORM(r[3]) === NORM(opd); });
    var existingSubCodes = {};
    existingSubRows.forEach(function(r) { existingSubCodes[S(r[4])] = true; });

    var tsBase = TS();
    var counter = 0;
    var countPrg = 0, countKeg = 0, countSub = 0;

    var newPrgRows = [], newKegRows = [], newSubRows = [];

    data.program.forEach(function(prg) {
      var idPrg = existingPrgCodes[prg.kode];
      if (!idPrg) {
        idPrg = "PRG-" + tsBase + "-" + (counter++);
        newPrgRows.push([idPrg, opdTulis, prg.kode, prg.nama]);
        existingPrgCodes[prg.kode] = idPrg;
        countPrg++;
      }

      (prg.kegiatan || []).forEach(function(keg) {
        var idKeg = existingKegCodes[keg.kode];
        if (!idKeg) {
          idKeg = "KEG-" + tsBase + "-" + (counter++);
          newKegRows.push([idKeg, idPrg, opdTulis, keg.kode, keg.nama]);
          existingKegCodes[keg.kode] = idKeg;
          countKeg++;
        }

        (keg.sub || []).forEach(function(sub) {
          if (existingSubCodes[sub.kode]) return; // skip duplikat
          var idSub = "SUB-" + tsBase + "-" + (counter++);
          newSubRows.push([idSub, idKeg, idPrg, opdTulis, sub.kode, sub.nama]);
          existingSubCodes[sub.kode] = true;
          countSub++;
        });
      });
    });

    if (newPrgRows.length) shp.getRange(shp.getLastRow()+1, 1, newPrgRows.length, 4).setValues(newPrgRows);
    if (newKegRows.length) shk.getRange(shk.getLastRow()+1, 1, newKegRows.length, 5).setValues(newKegRows);
    if (newSubRows.length) shs.getRange(shs.getLastRow()+1, 1, newSubRows.length, 6).setValues(newSubRows);

    SpreadsheetApp.flush();
    return {
      ok:true,
      msg:"Import selesai: " + countPrg + " Program, " + countKeg + " Kegiatan, " + countSub + " Sub Kegiatan ditambahkan dari Master APBD 2026. Struktur ini otomatis tersedia untuk tahun manapun — target/indikatornya diisi terpisah per tahun di form masing-masing.",
      countPrg:countPrg, countKeg:countKeg, countSub:countSub
    };
  } catch(e) {
    return { ok:false, msg:"Gagal import: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// Cek apakah OPD tertentu punya data master tersedia untuk diimport
function cekMasterTersedia(opd) {
  return !!getOpdMasterData(opd);
}

// Daftar nama OPD yang ada di OPD_DATA (untuk verifikasi/Admin)
function getDaftarOpdMaster() {
  return Object.keys(OPD_DATA);
}

// ============================================================
// DEBUG
// ============================================================
function debugCekData() {
  var ss   = SpreadsheetApp.getActiveSpreadsheet();
  var info = [];
  var sheets = [SH_USR, SH_PRG, SH_KEG, SH_SUB, SH_KS, SH_MAS, SH_MON, SH_EVL, SH_KOD];
  sheets.forEach(function(n) {
    var sh = ss.getSheetByName(n);
    if (!sh) { info.push(n + " : TIDAK ADA"); return; }
    var last = sh.getLastRow();
    info.push(n + " : " + (last - 1) + " baris, " + sh.getLastColumn() + " kolom");
    if (last > 1) {
      var r = sh.getRange(2, 1, 1, Math.min(sh.getLastColumn(), 5)).getValues()[0];
      info.push("  sample: " + r.map(function(v){ return '"' + String(v).substring(0,25) + '"'; }).join(", "));
    }
  });
  var result = info.join("\n");
  Logger.log(result);
  return result;
}

// Migrasi data lama (jalankan sekali jika ada data di MR_Master_Risiko versi lama)
function migrasiDatabaseLama() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetNamaLama = [
    "MR_Master_Risiko", "MR_Monitoring_RTP", "MR_Evaluasi_RR",
    "MR_Konteks_Strat", "MR_Konteks_Ops", "MR_Program",
    "MR_Kegiatan", "MR_SubKegiatan", "MR_Users"
  ];
  var namaBaruMap = {
    "MR_Master_Risiko": SH_MAS,
    "MR_Monitoring_RTP": SH_MON,
    "MR_Evaluasi_RR": SH_EVL,
    "MR_Konteks_Strat": SH_KS,
    "MR_Users": SH_USR
  };
  var info = [];
  sheetNamaLama.forEach(function(nama) {
    var sh = ss.getSheetByName(nama);
    if (!sh) return;
    var targetNama = namaBaruMap[nama];
    if (!targetNama) return;
    var target = ss.getSheetByName(targetNama);
    if (!target) return;
    if (sh.getLastRow() < 2) return;
    var data = sh.getRange(2, 1, sh.getLastRow()-1, sh.getLastColumn()).getValues();
    data.forEach(function(row) {
      if (S(row[0])) target.appendRow(row);
    });
    info.push("Migrated " + nama + " -> " + targetNama + ": " + data.length + " rows");
  });
  SpreadsheetApp.flush();
  Logger.log(info.join("\n"));
  return info.join("\n") || "Tidak ada data untuk dimigrasikan.";
}

// ============================================================
// KODE URUSAN PEMERINTAHAN PER OPD (sesuai Form 3.b Lampiran Perbup MR
// Mabar 2024), dipetakan dari kodefikasi 8-kategori Permendagri 90/2019
// (kolom KODE_URUSAN di Rekap APBD 2026) ke 4 kategori kode risiko:
//   01 = Urusan Wajib Pelayanan Dasar
//   02 = Urusan Wajib Bukan Pelayanan Dasar
//   03 = Urusan Pilihan
//   04 = Urusan Pemerintah Fungsi Penunjang (termasuk unsur pendukung,
//        penunjang, pengawasan, kewilayahan, dan pemerintahan umum)
// Sebagian OPD punya >1 urusan (array berisi lebih dari 1 kode); OPD
// memilih urusan yang relevan saat membuat Kode Risiko.
// ============================================================
// ============================================================
// KODE NOMOR URUT OPD RESMI — sesuai Form 3.b Lampiran Perbup MR Mabar
// 2024 ("Nomor urut entitas terdiri dari 2 angka"). Tabel TETAP, tidak
// dihitung dinamis dari urutan baris MR_Users, supaya kode yang
// di-generate sistem SELALU konsisten dengan kode yang diketik manual
// oleh OPD (yang merujuk Perbup ini), baik untuk yang pertama maupun
// berikutnya.
//   01 = Pemda (dipakai khusus untuk kode RSP, bukan entitas OPD)
//   02-44 = sesuai urutan resmi Perbup
//   45 = Rumah Sakit Umum Daerah Komodo (di luar Perbup, BLUD dengan
//        tata kelola risiko sendiri — ditambahkan agar tidak hilang)
//   17 = null (duplikat penomoran di dokumen Perbup asli dengan 15,
//        sengaja tidak dipetakan ke OPD manapun untuk menghindari
//        kerancuan; OPD terkait tetap memakai kode 15/16 yang benar)
// ============================================================
var KODE_OPD_RESMI = {
  "01": "Pemda",
  "02": "Sekretariat Daerah",
  "03": "Sekretariat DPRD",
  "04": "Inspektorat",
  "05": "Dinas Pendidikan, Kepemudaan dan Olahraga",
  "06": "Dinas Kesehatan",
  "07": "Dinas Sumber Daya Air, Bina Marga dan Bina Konstruksi",
  "08": "Dinas Perhubungan",
  "09": "Dinas Cipta Karya,  Tata Ruang, Perumahan dan Kawasan Permukiman",
  "10": "Dinas Lingkungan Hidup dan Pertanahan",
  "11": "Dinas Pengendalian Penduduk dan Keluarga Berencana",
  "12": "Dinas Sosial, Pemberdayaan Perempuan dan Perlidungan Anak",
  "13": "Satuan Polisi Pamong Praja",
  "14": "Dinas Kependudukan dan Pencatatan Sipil",
  "15": "Dinas Ketahanan Pangan dan Perikanan",
  "16": "Dinas Tanaman Pangan, Hortikultura dan Perkebunan",
  "17": null, // duplikat di tabel Perbup, tidak dipetakan
  "18": "Dinas Pariwisata, Ekonomi Kreatif dan Kebudayaan",
  "19": "Dinas Pemberdayaan Masyarakat dan Desa",
  "20": "Dinas Penanaman Modal dan Pelayanan Terpadu Satu Pintu",
  "21": "Dinas Tenaga Kerja, Transmigrasi, Koperasi dan UKM",
  "22": "Dinas Kearsipan dan Perpustakaan",
  "23": "Dinas Komunikasi dan Informatika",
  "24": "Dinas Peternakan dan Kesehatan Hewan",
  "25": "Dinas Perdagangan dan Perindustrian",
  "26": "Badan Perencanaan Pembangunan Daerah",
  "27": "Badan Riset dan Inovasi Daerah",
  "28": "Badan Keuangan dan Aset Daerah",
  "29": "Badan Pendapatan Daerah",
  "30": "Badan Kepegawaian dan Pengembangan Sumber Daya Manusia Daerah",
  "31": "Badan Kesatuan Bangsa dan Politik",
  "32": "Badan Penanggulangan Bencana Daerah",
  "33": "Kecamatan Komodo",
  "34": "Kecamatan Sano Nggoang",
  "35": "Kecamatan Mbeliling",
  "36": "Kecamatan Welak",
  "37": "Kecamatan Lembor",
  "38": "Kecamatan Lembor Selatan",
  "39": "Kecamatan Ndoso",
  "40": "Kecamatan Kuwus",
  "41": "Kecamatan Kuwus Barat",
  "42": "Kecamatan Pacar",
  "43": "Kecamatan Macang Pacar",
  "44": "Kecamatan Boleng",
  "45": "Rumah Sakit Umum Daerah Komodo",
};

// Reverse lookup: nama OPD (ternormalisasi) -> kode 2 digit resminya.
// Dibangun sekali saat dibutuhkan (lazy), dipakai oleh generateKodeRisiko
// supaya SETIAP pemanggilan menghasilkan kode OPD yang identik, tidak
// peduli urutan baris di MR_Users berubah atau tidak.
var _KODE_OPD_NORM_INDEX = null;
function _buildKodeOpdNormIndex() {
  if (_KODE_OPD_NORM_INDEX) return _KODE_OPD_NORM_INDEX;
  _KODE_OPD_NORM_INDEX = {};
  for (var kode in KODE_OPD_RESMI) {
    var nama = KODE_OPD_RESMI[kode];
    if (nama) _KODE_OPD_NORM_INDEX[NORM(nama)] = kode;
  }
  return _KODE_OPD_NORM_INDEX;
}

// Mengembalikan kode OPD 2-digit resmi untuk nama OPD tertentu, dengan
// pencocokan toleran (spasi/kapitalisasi). Mengembalikan "00" jika OPD
// tidak ditemukan di tabel resmi (fallback aman, tidak pernah error).
function getKodeOpdResmi(opd) {
  var idx = _buildKodeOpdNormIndex();
  return idx[NORM(opd)] || "00";
}

var OPD_URUSAN = {
  "Rumah Sakit Umum Daerah Komodo": ["01"],
  "Dinas Pendidikan, Kepemudaan dan Olahraga": ["01","02"],
  "Dinas Kesehatan": ["01"],
  "Dinas Sumber Daya Air, Bina Marga dan Bina Konstruksi": ["01"],
  "Dinas Cipta Karya,  Tata Ruang, Perumahan dan Kawasan Permukiman": ["01"],
  "Satuan Polisi Pamong Praja": ["01"],
  "Badan Penanggulangan Bencana Daerah": ["01"],
  "Dinas Sosial, Pemberdayaan Perempuan dan Perlidungan Anak": ["01","02"],
  "Dinas Tenaga Kerja, Transmigrasi, Koperasi dan UKM": ["02","03"],
  "Dinas Ketahanan Pangan dan Perikanan": ["02","03"],
  "Dinas Lingkungan Hidup dan Pertanahan": ["02"],
  "Dinas Kependudukan dan Pencatatan Sipil": ["02"],
  "Dinas Pemberdayaan Masyarakat dan Desa": ["02"],
  "Dinas Pengendalian Penduduk dan Keluarga Berencana": ["02"],
  "Dinas Perhubungan": ["02"],
  "Dinas Komunikasi dan Informatika": ["02"],
  "Dinas Penanaman Modal dan Pelayanan Terpadu Satu Pintu": ["02"],
  "Dinas Kearsipan dan Perpustakaan": ["02"],
  "Dinas Pariwisata, Ekonomi Kreatif dan Kebudayaan": ["02","03"],
  "Dinas Tanaman Pangan, Hortikultura dan Perkebunan": ["03"],
  "Dinas Peternakan dan Kesehatan Hewan": ["03"],
  "Dinas Perdagangan dan Perindustrian": ["03"],
  "Sekretariat Daerah": ["04"],
  "Sekretariat DPRD": ["04"],
  "Badan Perencanaan Pembangunan Daerah": ["04"],
  "Badan Keuangan dan Aset Daerah": ["04"],
  "Badan Pendapatan Daerah": ["04"],
  "Badan Kepegawaian dan Pengembangan Sumber Daya Manusia Daerah": ["04"],
  "Badan Riset dan Inovasi Daerah": ["04"],
  "Inspektorat": ["04"],
  "Kecamatan Komodo": ["04"],
  "Kecamatan Boleng": ["04"],
  "Kecamatan Mbeliling": ["04"],
  "Kecamatan Sano Nggoang": ["04"],
  "Kecamatan Lembor": ["04"],
  "Kecamatan Welak": ["04"],
  "Kecamatan Lembor Selatan": ["04"],
  "Kecamatan Kuwus": ["04"],
  "Kecamatan Macang Pacar": ["04"],
  "Kecamatan Ndoso": ["04"],
  "Kecamatan Kuwus Barat": ["04"],
  "Kecamatan Pacar": ["04"],
  "Badan Kesatuan Bangsa dan Politik": ["04"],
};

// ============================================================
// DATA MASTER PROGRAM/KEGIATAN/SUB KEGIATAN APBD 2026
// Sumber: Rekap_Ver4_Pergeseran_Anggaran_APBD_2026.xlsx (42 OPD)
// Digunakan oleh importProgramDariMaster()
// ============================================================
var OPD_DATA = {
  "Dinas Pendidikan, Kepemudaan dan Olahraga": {
    "program": [
      {"kode":"1.01.02","nama":"PROGRAM PENGELOLAAN PENDIDIKAN","kegiatan":[
        {"kode":"1.01.02.2.01","nama":"Pengelolaan Pendidikan Sekolah Dasar","sub":[
          {"kode":"1.01.02.2.01.0003","nama":"Pembangunan Ruang Guru/Kepala Sekolah/TU"},{"kode":"1.01.02.2.01.0004","nama":"Pembangunan Ruang Unit Kesehatan Sekolah"},{"kode":"1.01.02.2.01.0005","nama":"Pembangunan Perpustakaan Sekolah"},{"kode":"1.01.02.2.01.0006","nama":"Pembangunan Sarana, Prasarana dan Utilitas Sekolah"},{"kode":"1.01.02.2.01.0014","nama":"Pengadaan Mebel Sekolah"},{"kode":"1.01.02.2.01.0025","nama":"Pembinaan Minat, Bakat dan Kreativitas Siswa"},{"kode":"1.01.02.2.01.0028","nama":"Pembinaan Kelembagaan dan Manajemen Sekolah"},{"kode":"1.01.02.2.01.0030","nama":"Peningkatan Kapasitas Pengelolaan Dana BOS Sekolah Dasar"},{"kode":"1.01.02.2.01.0031","nama":"Pembangunan Laboratorium Sekolah Dasar"},{"kode":"1.01.02.2.01.0036","nama":"Pengembangan konten digital untuk pendidikan"},{"kode":"1.01.02.2.01.0038","nama":"Koordinasi, Perencanaan, Supervisi dan Evaluasi Layanan di Bidang Pendidikan"},{"kode":"1.01.02.2.01.0039","nama":"Sosialisasi dan Advokasi Kebijakan Bidang Pendidikan"},{"kode":"1.01.02.2.01.0045","nama":"Perlengkapan Dasar Buku Teks dan Non Teks Peserta Didik"},{"kode":"1.01.02.2.01.0046","nama":"Pengadaan Perlengkapan Peserta Didik"},{"kode":"1.01.02.2.01.0047","nama":"Pembangunan Ruang Kelas Baru"},{"kode":"1.01.02.2.01.0049","nama":"Bimbingan Teknis, Pelatihan, dan/atau Magang/PKL untuk Peningkatan Kapasitas Bidang Pendidikan"},{"kode":"1.01.02.2.01.0050","nama":"Penyelenggaraan Proses Belajar Bagi Peserta Didik"},{"kode":"1.01.02.2.01.0051","nama":"Rehabilitasi Sedang/Berat Ruang Kelas Sekolah"},{"kode":"1.01.02.2.01.0054","nama":"Penyediaan Biaya Personil Peserta Didik Sekolah Dasar"},{"kode":"1.01.02.2.01.0055","nama":"Pengadaan Alat Praktik dan Peraga Peserta Didik"}
        ]},
        {"kode":"1.01.02.2.02","nama":"Pengelolaan Pendidikan Sekolah Menengah Pertama","sub":[
          {"kode":"1.01.02.2.02.0001","nama":"Pembangunan Unit Sekolah Baru (USB)"},{"kode":"1.01.02.2.02.0003","nama":"Pembangunan Ruang Guru/Kepala Sekolah/TU"},{"kode":"1.01.02.2.02.0004","nama":"Pembangunan Ruang Unit Kesehatan Sekolah"},{"kode":"1.01.02.2.02.0005","nama":"Pembangunan Perpustakaan Sekolah"},{"kode":"1.01.02.2.02.0006","nama":"Pembangunan Laboratorium"},{"kode":"1.01.02.2.02.0012","nama":"Pembangunan Sarana, Prasarana dan Utilitas Sekolah"},{"kode":"1.01.02.2.02.0014","nama":"Rehabilitasi Sedang/Berat Ruang Kelas Sekolah"},{"kode":"1.01.02.2.02.0025","nama":"Pengadaan Mebel Sekolah"},{"kode":"1.01.02.2.02.0032","nama":"Penyediaan Biaya Personil Peserta Didik Sekolah Menengah Pertama"},{"kode":"1.01.02.2.02.0038","nama":"Pembinaan Minat, Bakat dan Kreativitas Siswa"},{"kode":"1.01.02.2.02.0041","nama":"Pembinaan Kelembagaan dan Manajemen Sekolah"},{"kode":"1.01.02.2.02.0043","nama":"Peningkatan Kapasitas Pengelolaan Dana BOS Sekolah Menengah Pertama"},{"kode":"1.01.02.2.02.0051","nama":"Koordinasi, Perencanaan, Supervisi dan Evaluasi Layanan di Bidang Pendidikan"},{"kode":"1.01.02.2.02.0052","nama":"Sosialisasi dan Advokasi Kebijakan Bidang Pendidikan"},{"kode":"1.01.02.2.02.0058","nama":"Penyelenggaraan Proses Belajar bagi Peserta Didik"},{"kode":"1.01.02.2.02.0059","nama":"Pembangunan Ruang Kelas Baru"},{"kode":"1.01.02.2.02.0060","nama":"Bimbingan Teknis, Pelatihan, dan/atau Magang/PKL untuk Peningkatan Kapasitas Bidang Pendidikan"},{"kode":"1.01.02.2.02.0061","nama":"Perlengkapan Dasar Buku Teks dan Non Teks Peserta Didik"},{"kode":"1.01.02.2.02.0062","nama":"Pengadaan Perlengkapan Peserta Didik"},{"kode":"1.01.02.2.02.0067","nama":"Pengadaan Alat Praktik dan Peraga Peserta Didik"}
        ]},
        {"kode":"1.01.02.2.03","nama":"Pengelolaan Pendidikan Anak Usia Dini (PAUD)","sub":[
          {"kode":"1.01.02.2.03.0002","nama":"Pembangunan Sarana, Prasarana dan Utilitas PAUD"},{"kode":"1.01.02.2.03.0011","nama":"Penyediaan Biaya Personil Peserta Didik PAUD"},{"kode":"1.01.02.2.03.0017","nama":"Pembinaan Kelembagaan dan Manajemen PAUD"},{"kode":"1.01.02.2.03.0018","nama":"Pengelolaan Dana BOP PAUD"},{"kode":"1.01.02.2.03.0019","nama":"Peningkatan Kapasitas Pengelolaan Dana BOP PAUD"},{"kode":"1.01.02.2.03.0025","nama":"Koordinasi, Perencanaan, Supervisi dan Evaluasi Layanan di Bidang Pendidikan"},{"kode":"1.01.02.2.03.0026","nama":"Sosialisasi dan Advokasi Kebijakan Bidang Pendidikan"},{"kode":"1.01.02.2.03.0030","nama":"Pembangunan Ruang Kelas Baru"},{"kode":"1.01.02.2.03.0035","nama":"Perlengkapan Dasar Buku Teks dan Non Teks Peserta Didik"},{"kode":"1.01.02.2.03.0041","nama":"Pengadaan Perlengkapan Peserta Didik"},{"kode":"1.01.02.2.03.0046","nama":"Pengadaan Alat Praktik dan Peraga  Peserta Didik PAUD"},{"kode":"1.01.02.2.03.0051","nama":"Rehabilitasi Sedang/Berat Ruang Kelas Sekolah"},{"kode":"1.01.02.2.03.0007","nama":"Pengadaan Mebel PAUD"},{"kode":"1.01.02.2.03.0016","nama":"Pengembangan Karir Pendidik dan Tenaga Kependidikan pada Satuan Pendidikan PAUD"},{"kode":"1.01.02.2.03.0047","nama":"Penyelenggaraan Proses Belajar PAUD"}
        ]},
        {"kode":"1.01.02.2.04","nama":"Pengelolaan Pendidikan Nonformal/Kesetaraan","sub":[
          {"kode":"1.01.02.2.04.0010","nama":"Penyediaan Biaya Personil Peserta Didik Nonformal/Kesetaraan"},{"kode":"1.01.02.2.04.0016","nama":"Pembinaan Kelembagaan dan Manajemen Sekolah Nonformal/Kesetaraan"},{"kode":"1.01.02.2.04.0046","nama":"Penyelenggaraan Proses Belajar bagi Peserta Didik"},{"kode":"1.01.02.2.04.0015","nama":"Pengembangan Karir Pendidik dan Tenaga Kependidikan pada Satuan Pendidikan Nonformal/Kesetaraan"},{"kode":"1.01.02.2.04.0055","nama":"Pengadaan Alat Praktik dan Peraga Peserta Didik Nonformal / Kesetaraan"}
        ]},
      ]},
      {"kode":"1.01.03","nama":"PROGRAM PENGEMBANGAN KURIKULUM","kegiatan":[
        {"kode":"1.01.03.2.01","nama":"Penetapan Kurikulum Muatan Lokal Pendidikan Dasar","sub":[
          {"kode":"1.01.03.2.01.0003","nama":"Penyediaan Buku Teks Pelajaran Muatan Lokal Pendidikan Dasar"},{"kode":"1.01.03.2.01.0006","nama":"Penyusunan model-model pembelajaran inovatif Pendidikan Dasar"}
        ]},
        {"kode":"1.01.03.2.02","nama":"Penetapan Kurikulum Muatan Lokal Pendidikan Anak Usia Dini dan Pendidikan Nonformal","sub":[
          {"kode":"1.01.03.2.02.0003","nama":"Penyediaan Buku Teks Pelajaran Muatan Lokal Pendidikan Anak Usia Dini dan Pendidikan Nonformal"},{"kode":"1.01.03.2.02.0005","nama":"Penyusunan model-model pembelajaran inovatif Pendidikan Anak Usia Dini dan Pendidikan Nonformal"}
        ]},
      ]},
      {"kode":"1.01.04","nama":"PROGRAM PENDIDIK DAN TENAGA KEPENDIDIKAN","kegiatan":[
        {"kode":"1.01.04.2.01","nama":"Pemerataan Kuantitas dan Kualitas Pendidik dan Tenaga Kependidikan bagi Satuan Pendidikan Dasar, PAUD, dan Pendidikan Nonformal/Kesetaraan","sub":[
          {"kode":"1.01.04.2.01.0001","nama":"Perhitungan dan Pemetaan Pendidik dan Tenaga Kependidikan Satuan Pendidikan Dasar, PAUD, dan Pendidikan Nonformal/Kesetaraan"},{"kode":"1.01.04.2.01.0002","nama":"Penataan Pendistribusian Pendidik dan Tenaga Kependidikan bagi Satuan Pendidikan Dasar, PAUD, dan Pendidikan Nonformal/Kesetaraan"}
        ]},
      ]},
      {"kode":"1.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.01.01.2.01.0006","nama":"Koordinasi dan Penyusunan Laporan Capaian Kinerja dan Ikhtisar Realisasi Kinerja SKPD"},{"kode":"1.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"1.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"1.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.01.01.2.03.0004","nama":"Pembinaan, Pengawasan, dan Pengendalian Barang Milik Daerah pada SKPD"},{"kode":"1.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"1.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"1.01.01.2.05.0004","nama":"Koordinasi dan Pelaksanaan Sistem Informasi Kepegawaian"},{"kode":"1.01.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"}
        ]},
        {"kode":"1.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"1.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"1.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"1.01.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"1.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.01.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"1.01.01.2.07.0010","nama":"Pengadaan Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"},{"kode":"1.01.01.2.07.0011","nama":"Pengadaan Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"1.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"1.01.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"1.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"1.01.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"},{"kode":"1.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"}
        ]},
      ]},
      {"kode":"2.19.02","nama":"PROGRAM PENGEMBANGAN KAPASITAS DAYA SAING KEPEMUDAAN","kegiatan":[
        {"kode":"2.19.02.2.01","nama":"Penyadaran, Pemberdayaan, dan Pengembangan Pemuda dan Kepemudaan Terhadap Pemuda Pelopor Kabupaten/Kota, Wirausaha Muda Pemula, dan Pemuda Kader Kabupaten/Kota","sub":[
          {"kode":"2.19.02.2.01.0011","nama":"Koordinasi, Sinkronisasi, dan Penyelenggaraan Pengembangan Kewirausahaan Pemuda Bagi Wirausaha pemula Tingkat Kabupaten/kota"},{"kode":"2.19.02.2.01.0015","nama":"Koordinasi, Sinkronisasi dan Penyelenggaraan Pengembangan Kepeloporan Pemuda bagi Pemuda Pelopor Tingkat Kabupaten/kota"}
        ]},
        {"kode":"2.19.02.2.02","nama":"Pemberdayaan dan Pengembangan Organisasi Kepemudaan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.19.02.2.02.0003","nama":"Koordinasi, sinkronisasi, dan penyelenggaran pengembangan organisasi kepemudaan tingkat kabupaten/kota"}
        ]},
      ]},
      {"kode":"2.19.03","nama":"PROGRAM PENGEMBANGAN KAPASITAS DAYA SAING KEOLAHRAGAAN","kegiatan":[
        {"kode":"2.19.03.2.02","nama":"Penyelenggaraan Kejuaraan Olahraga Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.19.03.2.02.0004","nama":"Penyelenggaraan Kejuaraan Olahraga Multi Event dan Single Event  Tingkat Kabupaten/Kota"},{"kode":"2.19.03.2.02.0006","nama":"Keikutsertaan anggota kontingen kabupaten/kota dalam Penyelenggaraan pekan dan kejuaraan olahraga"}
        ]},
        {"kode":"2.19.03.2.03","nama":"Pembinaan dan Pengembangan Olahraga Prestasi Tingkat Daerah Provinsi","sub":[
          {"kode":"2.19.03.2.03.0006","nama":"Seleksi Atlet Daerah"},{"kode":"2.19.03.2.03.0007","nama":"Pemberian Penghargaan olahraga bagi yang berprestasi dan/atau berjasa dalam memajukan Olahraga"}
        ]},
        {"kode":"2.19.03.2.04","nama":"Pembinaan dan Pengembangan Organisasi Olahraga","sub":[
          {"kode":"2.19.03.2.04.0006","nama":"Peningkatan Kerja Sama Organisasi Keolahragaan Kabupaten/Kota dengan Lembaga Terkait"}
        ]},
        {"kode":"2.19.03.2.05","nama":"Pembinaan dan Pengembangan Olahraga Rekreasi","sub":[
          {"kode":"2.19.03.2.05.0009","nama":"Penyediaan prasarana dan sarana olahraga rekreasi melalui perencanaan, pengadaan, pemanfaatan, pemeliharaan, pengembangan, dan pengawasan"}
        ]},
      ]},
      {"kode":"2.19.04","nama":"PROGRAM PENGEMBANGAN KAPASITAS KEPRAMUKAAN","kegiatan":[
        {"kode":"2.19.04.2.01","nama":"Pembinaan dan Pengembangan Organisasi Kepramukaan","sub":[
          {"kode":"2.19.04.2.01.0003","nama":"Pengembangan Kapasitas SDM Kepramukaan Tingkat Daerah"}
        ]},
      ]},
    ]
  },
  "Dinas Kesehatan": {
    "program": [
      {"kode":"1.02.02","nama":"PROGRAM PEMENUHAN UPAYA KESEHATAN PERORANGAN DAN UPAYA KESEHATAN MASYARAKAT","kegiatan":[
        {"kode":"1.02.02.2.01","nama":"Penyediaan Fasilitas Pelayanan Kesehatan untuk UKM dan UKP Kewenangan Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.02.2.01.0001","nama":"Pembangunan Rumah Sakit beserta Sarana dan Prasarana Pendukungnya"},{"kode":"1.02.02.2.01.0002","nama":"Pembangunan Puskesmas"},{"kode":"1.02.02.2.01.0003","nama":"Pembangunan Fasilitas Kesehatan Lainnya"},{"kode":"1.02.02.2.01.0004","nama":"Pembangunan Rumah Dinas Tenaga Kesehatan"},{"kode":"1.02.02.2.01.0009","nama":"Rehabilitasi dan Pemeliharaan Puskesmas"},{"kode":"1.02.02.2.01.0010","nama":"Rehabilitasi dan Pemeliharaan Fasilitas Kesehatan Lainnya"},{"kode":"1.02.02.2.01.0014","nama":"Pengadaan Alat Kesehatan/Alat Penunjang Medik Fasilitas Pelayanan Kesehatan"},{"kode":"1.02.02.2.01.0020","nama":"Pemeliharaan Rutin dan Berkala Alat Kesehatan/Alat Penunjang Medik Fasilitas Pelayanan Kesehatan"},{"kode":"1.02.02.2.01.0023","nama":"Pengadaan Obat, Bahan Habis Pakai, Bahan Medis Habis Pakai,, Vaksin, Makanan dan Minuman di Fasilitas Kesehatan"},{"kode":"1.02.02.2.01.0026","nama":"Distribusi  Alat Kesehatan, Obat, Bahan Habis Pakai, Bahan Medis Habis Pakai, Vaksin, Makanan dan Minuman ke Fasilitas Kesehatan"},{"kode":"1.02.02.2.01.0007","nama":"Pengembangan Fasilitas Kesehatan Lainnya"},{"kode":"1.02.02.2.01.0008","nama":"Rehabilitasi dan Pemeliharaan Rumah Sakit"}
        ]},
        {"kode":"1.02.02.2.02","nama":"Penyediaan Layanan Kesehatan untuk UKM dan UKP Rujukan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.02.2.02.0001","nama":"Pengelolaan Pelayanan Kesehatan Ibu Hamil"},{"kode":"1.02.02.2.02.0002","nama":"Pengelolaan Pelayanan Kesehatan Ibu Bersalin"},{"kode":"1.02.02.2.02.0003","nama":"Pengelolaan Pelayanan Kesehatan Bayi Baru Lahir"},{"kode":"1.02.02.2.02.0004","nama":"Pengelolaan Pelayanan Kesehatan Balita"},{"kode":"1.02.02.2.02.0005","nama":"Pengelolaan Pelayanan Kesehatan pada Usia Pendidikan Dasar"},{"kode":"1.02.02.2.02.0006","nama":"Pengelolaan Pelayanan Kesehatan pada Usia Produktif"},{"kode":"1.02.02.2.02.0007","nama":"Pengelolaan Pelayanan Kesehatan pada Usia Lanjut"},{"kode":"1.02.02.2.02.0008","nama":"Pengelolaan Pelayanan Kesehatan Penderita Hipertensi"},{"kode":"1.02.02.2.02.0009","nama":"Pengelolaan Pelayanan Kesehatan Penderita Diabetes Melitus"},{"kode":"1.02.02.2.02.0010","nama":"Pengelolaan Pelayanan Kesehatan Orang dengan Gangguan Jiwa Berat"},{"kode":"1.02.02.2.02.0011","nama":"Pengelolaan Pelayanan Kesehatan Orang Terduga Tuberkulosis"},{"kode":"1.02.02.2.02.0012","nama":"Pengelolaan Pelayanan Kesehatan Orang dengan Risiko Terinfeksi HIV"},{"kode":"1.02.02.2.02.0015","nama":"Pengelolaan Pelayanan Kesehatan Gizi Masyarakat"},{"kode":"1.02.02.2.02.0016","nama":"Pengelolaan Pelayanan Kesehatan Kerja dan Olahraga"},{"kode":"1.02.02.2.02.0017","nama":"Pengelolaan Pelayanan Kesehatan Lingkungan"},{"kode":"1.02.02.2.02.0019","nama":"Pengelolaan Pelayanan Kesehatan Tradisional, Akupuntur, Asuhan Mandiri, dan Tradisional Lainnya"},{"kode":"1.02.02.2.02.0020","nama":"Pengelolaan Surveilans Kesehatan"},{"kode":"1.02.02.2.02.0021","nama":"Pengelolaan Pelayanan Kesehatan Orang dengan Masalah Kesehatan Jiwa (ODMK)"},{"kode":"1.02.02.2.02.0025","nama":"Pelayanan Kesehatan Penyakit Menular dan Tidak Menular"},{"kode":"1.02.02.2.02.0026","nama":"Pengelolaan Jaminan Kesehatan Masyarakat"},{"kode":"1.02.02.2.02.0029","nama":"Penyelenggaraan Kabupaten/Kota Sehat"},{"kode":"1.02.02.2.02.0030","nama":"Penyediaan Telemedicine di Fasilitas Pelayanan Kesehatan"},{"kode":"1.02.02.2.02.0033","nama":"Operasional Pelayanan Puskesmas"},{"kode":"1.02.02.2.02.0034","nama":"Operasional Pelayanan Fasilitas Kesehatan Lainnya"},{"kode":"1.02.02.2.02.0035","nama":"Pelaksanaan Akreditasi Fasilitas Kesehatan di Kabupaten/Kota"},{"kode":"1.02.02.2.02.0042","nama":"Pengelolaan pelayanan kesehatan Malaria"},{"kode":"1.02.02.2.02.0045","nama":"Koordinasi dan Sinkronisasi  Penerapan SPM Bidang Kesehatan  Kabupaten/Kota"},{"kode":"1.02.02.2.02.0050","nama":"Pengelolaan Pelayanan Kesehatan Haji"},{"kode":"1.02.02.2.02.0018","nama":"Pengelolaan Pelayanan Promosi Kesehatan"},{"kode":"1.02.02.2.02.0032","nama":"Operasional Pelayanan Rumah Sakit"}
        ]},
        {"kode":"1.02.02.2.03","nama":"Penyelenggaraan Sistem Informasi Kesehatan Secara Terintegrasi","sub":[
          {"kode":"1.02.02.2.03.0002","nama":"Pengelolaan Sistem Informasi Kesehatan"}
        ]},
        {"kode":"1.02.02.2.04","nama":"Penerbitan Izin Rumah Sakit Kelas C, D dan Fasilitas Pelayanan Kesehatan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.02.2.04.0003","nama":"Peningkatan Mutu Pelayanan Fasilitas Kesehatan"},{"kode":"1.02.02.2.04.0004","nama":"Penyiapan Perumusan dan Pelaksanaan Pelayanan Kesehatan Rujukan"}
        ]},
      ]},
      {"kode":"1.02.03","nama":"PROGRAM PENINGKATAN KAPASITAS SUMBER DAYA MANUSIA KESEHATAN","kegiatan":[
        {"kode":"1.02.03.2.01","nama":"Pemberian Izin Praktik Tenaga Kesehatan di Wilayah Kabupaten/Kota","sub":[
          {"kode":"1.02.03.2.01.0002","nama":"Pembinaan dan Pengawasan Tenaga Kesehatan serta Tindak Lanjut Perizinan Praktik Tenaga Kesehatan"}
        ]},
        {"kode":"1.02.03.2.02","nama":"Perencanaan Kebutuhan dan Pendayagunaan Sumber Daya Manusia Kesehatan untuk UKP dan UKM di Wilayah Kabupaten/Kota","sub":[
          {"kode":"1.02.03.2.02.0002","nama":"Pemenuhan Kebutuhan Sumber Daya Manusia Kesehatan Sesuai Standar"},{"kode":"1.02.03.2.02.0003","nama":"Pembinaan dan Pengawasan Sumber Daya Manusia Kesehatan"}
        ]},
        {"kode":"1.02.03.2.03","nama":"Pengembangan Mutu dan Peningkatan Kompetensi Teknis Sumber Daya Manusia Kesehatan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.03.2.03.0001","nama":"Pengembangan Mutu dan Peningkatan Kompetensi Teknis Sumber Daya Manusia Kesehatan Tingkat Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.02.04","nama":"PROGRAM SEDIAAN FARMASI, ALAT KESEHATAN DAN MAKANAN MINUMAN","kegiatan":[
        {"kode":"1.02.04.2.01","nama":"Pemberian Izin Apotek, Toko Obat, Toko Alat Kesehatan dan Optikal, Usaha Mikro Obat Tradisional (UMOT)","sub":[
          {"kode":"1.02.04.2.01.0001","nama":"Pengendalian dan Pengawasan serta Tindak Lanjut Pengawasan Perizinan Apotek, Toko Obat, Toko Alat Kesehatan, dan Optikal, Usaha Mikro Obat Tradisional (UMOT)"}
        ]},
        {"kode":"1.02.04.2.03","nama":"Penerbitan Sertifikat Produksi Pangan Industri Rumah Tangga dan Nomor P-IRT sebagai Izin Produksi, untuk Produk Makanan Minuman Tertentu yang Dapat Diproduksi oleh Industri Rumah Tangga","sub":[
          {"kode":"1.02.04.2.03.0001","nama":"Pengendalian dan Pengawasan serta Tindak Lanjut Pengawasan Sertifikat Produksi Pangan Industri Rumah Tangga dan Nomor P-IRT sebagai Izin Produksi, untuk Produk Makanan Minuman Tertentu yang Dapat Diproduksi oleh Industri Rumah Tangga"}
        ]},
        {"kode":"1.02.04.2.06","nama":"Pemeriksaan dan Tindak Lanjut Hasil Pemeriksaan Post Market pada Produksi dan Produk Makanan Minuman Industri Rumah Tangga","sub":[
          {"kode":"1.02.04.2.06.0001","nama":"Pemeriksaan Post Market pada Produk Makanan-Minuman Industri Rumah Tangga yang Beredar dan Pengawasan serta Tindak Lanjut Pengawasan"}
        ]},
      ]},
      {"kode":"1.02.05","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT BIDANG KESEHATAN","kegiatan":[
        {"kode":"1.02.05.2.01","nama":"Advokasi, Pemberdayaan, Kemitraan, Peningkatan Peran serta Masyarakat dan Lintas Sektor Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.05.2.01.0001","nama":"Peningkatan Upaya Promosi Kesehatan, Advokasi, Kemitraan dan Pemberdayaan Masyarakat"}
        ]},
        {"kode":"1.02.05.2.02","nama":"Pelaksanaan Sehat dalam rangka Promotif Preventif Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.05.2.02.0001","nama":"Penyelenggaraan Promosi Kesehatan dan Gerakan Hidup Bersih dan Sehat"}
        ]},
      ]},
      {"kode":"1.02.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.02.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.02.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.02.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.02.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.02.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.02.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"1.02.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.02.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"1.02.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.02.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"1.02.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.02.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.02.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.02.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"1.02.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"},{"kode":"1.02.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.02.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"}
        ]},
        {"kode":"1.02.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.02.01.2.07.0010","nama":"Pengadaan Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"},{"kode":"1.02.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"1.02.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"1.02.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.02.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.02.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"1.02.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.02.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.02.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Sumber Daya Air, Bina Marga dan Bina Konstruksi": {
    "program": [
      {"kode":"1.03.02","nama":"PROGRAM PENGELOLAAN SUMBER DAYA AIR (SDA)","kegiatan":[
        {"kode":"1.03.02.2.01","nama":"Pengelolaan SDA dan Bangunan Pengaman Pantai pada Wilayah Sungai (WS) dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.02.2.01.0080","nama":"Operasi dan Pemeliharaan Tanggul dan Tebing Sungai"},{"kode":"1.03.02.2.01.0093","nama":"Normalisasi/Restorasi Sungai"},{"kode":"1.03.02.2.01.0105","nama":"Rehabilitasi Seawall dan Bangunan Pengaman Pantai Lainnya"}
        ]},
        {"kode":"1.03.02.2.02","nama":"Pengembangan dan Pengelolaan Sistem Irigasi Primer dan Sekunder pada Daerah Irigasi yang Luasnya di Bawah 1000 Ha dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.02.2.02.0008","nama":"Peningkatan Jaringan Irigasi Permukaan"},{"kode":"1.03.02.2.02.0014","nama":"Rehabilitasi Jaringan Irigasi Permukaan"},{"kode":"1.03.02.2.02.0021","nama":"Operasi dan Pemeliharaan Jaringan Irigasi Permukaan"}
        ]},
      ]},
      {"kode":"1.03.10","nama":"PROGRAM PENYELENGGARAAN JALAN","kegiatan":[
        {"kode":"1.03.10.2.01","nama":"Penyelenggaraan Jalan Kabupaten/Kota","sub":[
          {"kode":"1.03.10.2.01.0029","nama":"Penyusunan Rencana, Kebijakan, Strategi dan Teknis Pengembangan Jaringan Jalan serta Perencanaan Teknis Penyelenggaraan Jalan dan Jembatan"},{"kode":"1.03.10.2.01.0043","nama":"Survey Kondisi Jalan/Jembatan"},{"kode":"1.03.10.2.01.0051","nama":"Pemeliharaan Rutin Jalan"},{"kode":"1.03.10.2.01.0052","nama":"Pemantauan dan Evaluasi Penyelenggaraan Jalan Kewenangan Kabupaten/Kota dan Desa"},{"kode":"1.03.10.2.01.0053","nama":"Pembangunan Jalan"},{"kode":"1.03.10.2.01.0055","nama":"Rehabilitasi Jalan"},{"kode":"1.03.10.2.01.0056","nama":"Pemeliharaan Berkala Jalan"},{"kode":"1.03.10.2.01.0058","nama":"Rehabilitasi Jembatan"},{"kode":"1.03.10.2.01.0059","nama":"Rekonstruksi Jalan"},{"kode":"1.03.10.2.01.0060","nama":"Pengawasan Penyelenggaraan Jalan Kewenangan Kabupaten/Kota dan Desa"},{"kode":"1.03.10.2.01.0061","nama":"Pemeliharaan Berkala Jembatan"},{"kode":"1.03.10.2.01.0067","nama":"Pemeliharaan Rutin Jembatan"},{"kode":"1.03.10.2.01.0069","nama":"Pembangunan Jembatan"}
        ]},
      ]},
      {"kode":"1.03.11","nama":"PROGRAM PENGEMBANGAN JASA KONSTRUKSI","kegiatan":[
        {"kode":"1.03.11.2.01","nama":"Penyelenggaraan Pelatihan Tenaga Terampil Konstruksi","sub":[
          {"kode":"1.03.11.2.01.0016","nama":"Pelatihan Tenaga Kerja Konstruksi Kualifikasi Jabatan Operator, Teknisi atau Analis"}
        ]},
        {"kode":"1.03.11.2.02","nama":"Penyelenggaraan Sistem Informasi Jasa Konstruksi Cakupan Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.11.2.02.0012","nama":"Penyediaan Perangkat Pendukung Layanan Informasi Jasa Konstruksi"},{"kode":"1.03.11.2.02.0015","nama":"Operasionalisasi Layanan Informasi Jasa Konstruksi"}
        ]},
        {"kode":"1.03.11.2.04","nama":"Pengawasan Tertib Usaha, Tertib Penyelenggaraan dan Tertib Pemanfaatan Jasa Konstruksi","sub":[
          {"kode":"1.03.11.2.04.0004","nama":"Pengawasan dan Evaluasi Tertib Penyelenggaraan Jasa Konstruksi Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.03.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.03.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.03.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.03.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.03.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.03.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.03.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"1.03.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.03.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
        {"kode":"1.03.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.03.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.03.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.03.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.03.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"1.03.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.03.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"1.03.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.03.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"1.03.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"1.03.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.03.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.03.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"1.03.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.03.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"1.03.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"1.03.01.2.09.0010","nama":"Pemeliharaan/Rehabilitasi Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Cipta Karya,  Tata Ruang, Perumahan dan Kawasan Permukiman": {
    "program": [
      {"kode":"1.03.03","nama":"PROGRAM PENGELOLAAN DAN PENGEMBANGAN SISTEM PENYEDIAAN AIR MINUM","kegiatan":[
        {"kode":"1.03.03.2.01","nama":"Pengelolaan dan Pengembangan Sistem Penyediaan Air Minum (SPAM) di Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.03.2.01.0025","nama":"Penyusunan Rencana, Kebijakan, Strategi dan Teknis Sistem Penyediaan Air Minum (SPAM)"},{"kode":"1.03.03.2.01.0028","nama":"Pembangunan Sistem Penyediaan Air Minum (SPAM) Jaringan Perpipaan"},{"kode":"1.03.03.2.01.0031","nama":"Optimalisasi Sistem Penyediaan Air Minum (SPAM) Jaringan Perpipaan"},{"kode":"1.03.03.2.01.0034","nama":"Peningkatan Kapasitas Kelembagaan dan Pelaksana Penyelenggara Sistem Penyediaan Air Minum (SPAM)"}
        ]},
      ]},
      {"kode":"1.03.05","nama":"PROGRAM PENGELOLAAN DAN PENGEMBANGAN SISTEM AIR LIMBAH","kegiatan":[
        {"kode":"1.03.05.2.01","nama":"Pengelolaan dan Pengembangan Sistem Air Limbah Domestik dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.05.2.01.0023","nama":"Pembangunan Sistem Pengelolaan Air Limbah Domestik (SPALD) Terpusat Skala Permukiman Berbasis Masyarakat"},{"kode":"1.03.05.2.01.0033","nama":"Penyediaan Jasa Penyedotan Lumpur Tinja"},{"kode":"1.03.05.2.01.0037","nama":"Penyediaan Sarana Pengangkutan Lumpur Tinja"},{"kode":"1.03.05.2.01.0038","nama":"Operasi dan Pemeliharaan Sistem Pengelolaan Air Limbah Domestik (SPALD)"},{"kode":"1.03.05.2.01.0044","nama":"Penyediaan Unit pengolahan setempat"}
        ]},
      ]},
      {"kode":"1.03.06","nama":"PROGRAM PENGELOLAAN DAN PENGEMBANGAN SISTEM DRAINASE","kegiatan":[
        {"kode":"1.03.06.2.01","nama":"Pengelolaan dan Pengembangan Sistem Drainase yang Terhubung Langsung dengan Sungai dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.06.2.01.0029","nama":"Pembangunan Sistem Drainase Perkotaan"}
        ]},
      ]},
      {"kode":"1.03.07","nama":"PROGRAM PENGEMBANGAN PERMUKIMAN","kegiatan":[
        {"kode":"1.03.07.2.01","nama":"Penyelenggaraan Infrastruktur pada Permukiman di Kawasan Strategis Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.07.2.01.0006","nama":"Penyediaan Jasa Penyedotan Lumpur Tinja di Kawasan Strategis Kabupaten/Kota"},{"kode":"1.03.07.2.01.0033","nama":"Penyediaan Sub Sistem Pengolahan Setempat di Kawasan Strategis Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.03.08","nama":"PROGRAM PENATAAN BANGUNAN GEDUNG","kegiatan":[
        {"kode":"1.03.08.2.01","nama":"Penyelenggaraan Bangunan Gedung di Wilayah Daerah Kabupaten/Kota, Pemberian Izin Mendirikan Bangunan (IMB) dan Sertifikat Laik Fungsi Bangunan Gedung","sub":[
          {"kode":"1.03.08.2.01.0020","nama":"Bantuan Teknis Pembangunan Bangunan Gedung Negara untuk Kepentingan Strategis Kabupaten/Kota"},{"kode":"1.03.08.2.01.0023","nama":"Penyelenggaraan Penerbitan Persetujuan Bangunan Gedung (PBG), Sertifikat Laik Fungsi (SLF), Surat Bukti Kepemilikan Bangunan Gedung (SBKBG),  Rencana Teknis Pembongkaran Bangunan Gedung (RTB),  Tim Profesi Ahli (TPA), Tim Penilai Teknis (TPT), Penilik, dan Pendataan Bangunan Gedung melalui SIMBG"}
        ]},
      ]},
      {"kode":"1.03.12","nama":"PROGRAM PENYELENGGARAAN PENATAAN RUANG","kegiatan":[
        {"kode":"1.03.12.2.01","nama":"Penetapan Rencana Tata Ruang Wilayah (RTRW) dan Rencana Rinci Tata Ruang (RRTR) Kabupaten/Kota","sub":[
          {"kode":"1.03.12.2.01.0003","nama":"Penetapan Kebijakan dalam rangka Pelaksanaan Penataan Ruang"},{"kode":"1.03.12.2.01.0007","nama":"Penyebarluasan Informasi Penataan Ruang"},{"kode":"1.03.12.2.01.0013","nama":"Sosialisasi Kebijakan dan Peraturan Perundang-Undangan Bidang Penataan Ruang"}
        ]},
        {"kode":"1.03.12.2.02","nama":"Koordinasi dan Sinkronisasi Perencanaan Tata Ruang Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.12.2.02.0004","nama":"Penyusunan Peta Dasar"},{"kode":"1.03.12.2.02.0006","nama":"Peningkatan kompetensi SDM bidang penataan ruang"}
        ]},
        {"kode":"1.03.12.2.03","nama":"Koordinasi dan Sinkronisasi Pemanfaatan Ruang Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.12.2.03.0003","nama":"Koordinasi Penyelenggaraan Penataan Ruang"},{"kode":"1.03.12.2.03.0004","nama":"Pelaksanaan Persetujuan Kesesuaian Kegiatan Pemanfaatan Ruang"},{"kode":"1.03.12.2.03.0005","nama":"Pelaksanaan Sinkronisasi Program Pemanfaatan Ruang"},{"kode":"1.03.12.2.03.0007","nama":"Sistem informasi dan komunikasi penataan ruang"}
        ]},
        {"kode":"1.03.12.2.04","nama":"Koordinasi dan Sinkronisasi Pengendalian Pemanfaatan Ruang Daerah Kabupaten/Kota","sub":[
          {"kode":"1.03.12.2.04.0008","nama":"Penilaian Pelaksanaan Kesesuaian Kegiatan Pemanfaatan Ruang dan/atau pernyataan mandiri pelaku UMK"},{"kode":"1.03.12.2.04.0009","nama":"Operasionalisasi Tugas dan Fungsi Forum Penataan Ruang"},{"kode":"1.03.12.2.04.0012","nama":"Penilaian Perwujudan RTR"}
        ]},
      ]},
      {"kode":"1.03.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.03.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.03.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.03.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.03.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.03.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.03.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"1.03.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.03.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
        {"kode":"1.03.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"},{"kode":"1.03.01.2.05.0011","nama":"Bimbingan Teknis Implementasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"1.03.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.03.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"1.03.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.03.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.03.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.03.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"1.03.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.03.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"1.03.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.03.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"1.03.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.03.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"1.03.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.03.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.03.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"1.03.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.03.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.03.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"1.03.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"}
        ]},
      ]},
      {"kode":"1.04.02","nama":"PROGRAM PENGEMBANGAN PERUMAHAN","kegiatan":[
        {"kode":"1.04.02.2.01","nama":"Pendataan Penyediaan dan Rehabilitasi Rumah Korban Bencana atau Relokasi Program Kabupaten/Kota","sub":[
          {"kode":"1.04.02.2.01.0009","nama":"Identifikasi Perumahan di Lokasi Rawan Bencana Kabupaten/Kota"}
        ]},
        {"kode":"1.04.02.2.03","nama":"Pembangunan dan Rehabilitasi Rumah Korban Bencana atau Relokasi Program Kabupaten/Kota","sub":[
          {"kode":"1.04.02.2.03.0001","nama":"Rehabilitasi Rumah bagi Korban Bencana"},{"kode":"1.04.02.2.03.0004","nama":"Pembangunan Rumah bagi Korban Bencana"}
        ]},
      ]},
      {"kode":"1.04.03","nama":"PROGRAM KAWASAN PERMUKIMAN","kegiatan":[
        {"kode":"1.04.03.2.02","nama":"Penataan dan Peningkatan Kualitas Kawasan Permukiman Kumuh dengan Luas di Bawah 10 (Sepuluh) Ha","sub":[
          {"kode":"1.04.03.2.02.0008","nama":"Penyusunan/Review/Legalisasi Kebijakan Bidang PKP"}
        ]},
        {"kode":"1.04.03.2.03","nama":"Peningkatan Kualitas Kawasan Permukiman Kumuh dengan Luas di Bawah 10 (Sepuluh) Ha","sub":[
          {"kode":"1.04.03.2.03.0002","nama":"Perbaikan Rumah Tidak Layak Huni"}
        ]},
      ]},
      {"kode":"1.04.05","nama":"PROGRAM PENINGKATAN PRASARANA, SARANA DAN UTILITAS UMUM (PSU)","kegiatan":[
        {"kode":"1.04.05.2.01","nama":"Urusan Penyelenggaraan PSU Perumahan","sub":[
          {"kode":"1.04.05.2.01.0001","nama":"Perencanaan Penyediaan PSU Perumahan"},{"kode":"1.04.05.2.01.0012","nama":"Penyediaan Prasarana, Sarana, dan Utilitas Umum di Perumahan"}
        ]},
      ]},
    ]
  },
  "Satuan Polisi Pamong Praja": {
    "program": [
      {"kode":"1.05.02","nama":"PROGRAM PENINGKATAN KETENTERAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"1.05.02.2.01","nama":"Penanganan Gangguan Ketenteraman dan Ketertiban Umum dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"1.05.02.2.01.0004","nama":"Pemberdayaan Perlindungan Masyarakat dalam rangka Ketentraman dan Ketertiban Umum"},{"kode":"1.05.02.2.01.0006","nama":"Kerja Sama antar Lembaga dan Kemitraan dalam Teknik Pencegahan dan Penanganan Gangguan Ketentraman dan Ketertiban Umum"},{"kode":"1.05.02.2.01.0010","nama":"Peningkatan Kapasitas SDM Satuan Polisi Pamong Praja melalui Pendidikan dan Pelatihan Dasar Pol PPngsional Pol PP dan Uji Kompetensi bagi Pejabat Fungsional"},{"kode":"1.05.02.2.01.0015","nama":"Pencegahan Gangguan Ketenteraman dan Ketertiban Umum Melalui Deteksi Dini dan Cegah Dini, Pembinaan dan Penyuluhan, Pelaksanaan Patroli, Pengamanan, dan Pengawalan"}
        ]},
        {"kode":"1.05.02.2.02","nama":"Penegakan Peraturan Daerah Kabupaten/Kota dan Peraturan Bupati/Wali Kota","sub":[
          {"kode":"1.05.02.2.02.0012","nama":"Pengawasan Atas Kepatuhan Terhadap Pelaksanaan Peraturan Daerah dan Peraturan Kepala Daerah"}
        ]},
        {"kode":"1.05.02.2.03","nama":"Pembinaan Penyidik Pegawai Negeri Sipil (PPNS) Kabupaten/Kota","sub":[
          {"kode":"1.05.02.2.03.0006","nama":"Pengembangan Kapasitas dan Karier PPNS"}
        ]},
      ]},
      {"kode":"1.05.04","nama":"PROGRAM PENCEGAHAN, PENANGGULANGAN, PENYELAMATAN KEBAKARAN DAN PENYELAMATAN NON KEBAKARAN","kegiatan":[
        {"kode":"1.05.04.2.01","nama":"Pencegahan, Pengendalian, Pemadaman, Penyelamatan, dan Penanganan Bahan Berbahaya dan Beracun Kebakaran dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"1.05.04.2.01.0001","nama":"Pencegahan Kebakaran dalam Daerah Kabupaten/Kota"},{"kode":"1.05.04.2.01.0017","nama":"Pengadaan Sarana dan Prasarana Pencegahan, Penanggulangan Kebakaran dan Alat Pelindung Diri"},{"kode":"1.05.04.2.01.0026","nama":"Pemadaman dan Pengendalian Kebakaran dalam Daerah Kabupaten/Kota"}
        ]},
        {"kode":"1.05.04.2.04","nama":"Pemberdayaan Masyarakat dalam Pencegahan Kebakaran","sub":[
          {"kode":"1.05.04.2.04.0001","nama":"Pemberdayaan Masyarakat dalam Pencegahan dan Penanggulangan Kebakaran Melalui Sosialisasi dan Edukasi Masyarakat"}
        ]},
      ]},
      {"kode":"1.05.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.05.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.05.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"1.05.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.05.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.05.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"1.05.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.05.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.05.0009","nama":"Pendidikan dan Pelatihan Pegawai Berdasarkan Tugas dan Fungsi"}
        ]},
        {"kode":"1.05.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"1.05.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.05.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"1.05.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.05.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.05.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"1.05.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.05.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.05.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"1.05.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.05.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.05.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"1.05.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"}
        ]},
        {"kode":"1.05.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.05.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.05.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"1.05.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Badan Penanggulangan Bencana Daerah": {
    "program": [
      {"kode":"1.05.03","nama":"PROGRAM PENANGGULANGAN BENCANA","kegiatan":[
        {"kode":"1.05.03.2.01","nama":"Pelayanan Informasi Rawan Bencana Kabupaten/Kota","sub":[
          {"kode":"1.05.03.2.01.0007","nama":"Sosialisasi, Komunikasi, Informasi dan Edukasi (KIE) Rawan Bencana Kabupaten/Kota (Per Jenis Ancaman Bencana)"},{"kode":"1.05.03.2.01.0008","nama":"Penyusunan Kajian Risiko Bencana Kabupaten/Kota"}
        ]},
        {"kode":"1.05.03.2.02","nama":"Pelayanan Pencegahan dan Kesiapsiagaan Terhadap Bencana","sub":[
          {"kode":"1.05.03.2.02.0020","nama":"Penguatan Kapasitas Kawasan untuk Pencegahan dan Kesiapsiagaan Bencana"},{"kode":"1.05.03.2.02.0021","nama":"Pengembangan Kapasitas Tim Reaksi Cepat (TRC) Bencana Kabupaten/Kota"},{"kode":"1.05.03.2.02.0027","nama":"Penyusunan Rencana Penanggulangan Bencana Kabupaten/Kota"},{"kode":"1.05.03.2.02.0028","nama":"Pelatihan Pencegahan dan Mitigasi Bencana Kabupaten/Kota"}
        ]},
        {"kode":"1.05.03.2.03","nama":"Pelayanan Penyelamatan dan Evakuasi Korban Bencana","sub":[
          {"kode":"1.05.03.2.03.0001","nama":"Respon Cepat Kejadian Luar Biasa Penyakit/Wabah Zoonosis Prioritas"},{"kode":"1.05.03.2.03.0002","nama":"Respon Cepat Darurat Bencana Kabupaten/Kota"},{"kode":"1.05.03.2.03.0003","nama":"Pencarian, Pertolongan dan Evakuasi Korban Bencana Kabupaten/Kota"},{"kode":"1.05.03.2.03.0009","nama":"Penyediaan Logistik Penyelamatan dan Evakuasi Korban Bencana Kabupaten/Kota"},{"kode":"1.05.03.2.03.0012","nama":"Aktivasi Sistem Komando Penanganan Darurat Bencana"}
        ]},
        {"kode":"1.05.03.2.04","nama":"Penataan Sistem Dasar Penanggulangan Bencana","sub":[
          {"kode":"1.05.03.2.04.0010","nama":"Koordinasi penanganan Pascabencana Kabupaten/Kota"},{"kode":"1.05.03.2.04.0015","nama":"Penyusunan Kajian Kebutuhan Pascabencana (JITUPASNA) dan Rencana Rehabilitasi dan Rekontruksi Pascabencana (R3P) Kab/Kota"},{"kode":"1.05.03.2.04.0016","nama":"Penyusunan Rencana Aksi Penerapan Standar Pelayanan Minimal (SPM) Sub Urusan Bencana Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.05.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.05.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.05.01.2.01.0002","nama":"Koordinasi dan Penyusunan Dokumen RKA-SKPD"},{"kode":"1.05.01.2.01.0003","nama":"Koordinasi dan Penyusunan Dokumen Perubahan RKA-SKPD"},{"kode":"1.05.01.2.01.0004","nama":"Koordinasi dan Penyusunan DPA-SKPD"},{"kode":"1.05.01.2.01.0005","nama":"Koordinasi dan Penyusunan Perubahan DPA- SKPD"},{"kode":"1.05.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.05.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.05.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.05.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.05.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"}
        ]},
        {"kode":"1.05.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.05.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"}
        ]},
        {"kode":"1.05.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.05.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.05.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.05.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.05.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.05.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.05.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"1.05.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.05.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.05.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"1.05.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"1.05.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"1.05.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.05.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.05.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"1.05.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.05.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"1.05.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Sosial, Pemberdayaan Perempuan dan Perlidungan Anak": {
    "program": [
      {"kode":"1.06.02","nama":"PROGRAM PEMBERDAYAAN SOSIAL","kegiatan":[
        {"kode":"1.06.02.2.01","nama":"Pemberdayaan Sosial Komunitas Adat Terpencil (KAT)","sub":[
          {"kode":"1.06.02.2.01.0002","nama":"Peningkatan Kapasitas dan Pendampingan KAT"},{"kode":"1.06.02.2.01.0004","nama":"Fasilitasi Pemberdayaan Sosial KAT yang terpadu dan berkelanjutan"}
        ]},
        {"kode":"1.06.02.2.03","nama":"Pengembangan Potensi Sumber Kesejahteraan Sosial Daerah Kabupaten/Kota","sub":[
          {"kode":"1.06.02.2.03.0003","nama":"Peningkatan Kemampuan Potensi Sumber Kesejahteraan Sosial Keluarga Kewenangan Kabupaten/Kota"},{"kode":"1.06.02.2.03.0004","nama":"Peningkatan Kemampuan Potensi Sumber Kesejahteraan Sosial Kelembagaan Masyarakat Kewenangan Kabupaten/Kota"},{"kode":"1.06.02.2.03.0011","nama":"Pengenalan, Penanaman dan Penghayatan Nilai-Nilai Kepahlawanan, Keperintisan, Kesetiakawanan dan Restorasi Sosial"},{"kode":"1.06.02.2.03.0012","nama":"Peningkatan Kemampuan Sumber Daya Manusia dan Penguatan Lembaga Konsultasi Kesejahteraan Keluarga (LK3)"},{"kode":"1.06.02.2.03.0013","nama":"Fasilitasi Pengembangan Pusat Kesejahteraan Sosial (Puskesos) Kewenangan Kabupaten/Kota"},{"kode":"1.06.02.2.03.0014","nama":"Peningkatan Kemampuan Potensi Sumber Kesejahteraan Sosial Perseorangan Kewenangan Kabupaten/Kota"},{"kode":"1.06.02.2.03.0015","nama":"Fasilitasi Pengembangan Potensi Sumber Kesejahteraan Sosial Daerah di Kabupaten/Kota melalui Pemberdayaan Ekonomi"},{"kode":"1.06.02.2.03.0017","nama":"Pembinaan Teknis Sumber Daya Manusia Sumber Kesejahteraan Sosial Daerah Kabupaten/Kota"}
        ]},
        {"kode":"1.06.02.4.04","nama":"Pendataan SDM Kesejahteraan Sosial","sub":[
          
        ]},
      ]},
      {"kode":"1.06.03","nama":"PROGRAM PENANGANAN WARGA NEGARA MIGRAN KORBAN TINDAK KEKERASAN","kegiatan":[
        {"kode":"1.06.03.2.01","nama":"Pemulangan Warga Negara Migran Korban Tindak Kekerasan dari Titik Debarkasi di Daerah Kabupaten/Kota untuk Dipulangkan ke Desa/Kelurahan Asal","sub":[
          {"kode":"1.06.03.2.01.0003","nama":"Fasilitasi Pemulangan Warga Negara Migran Korban Tindak Kekerasan Dalam dan Luar Negeri dari Titik Debarkasi di Daerah Kabupaten/Kota untuk dipulangkan ke Desa/Kelurahan Asal"}
        ]},
      ]},
      {"kode":"1.06.04","nama":"PROGRAM REHABILITASI SOSIAL","kegiatan":[
        {"kode":"1.06.04.2.01","nama":"Rehabilitasi Sosial Dasar Penyandang Disabilitas Terlantar, Anak Terlantar, Lanjut Usia Terlantar, serta Gelandangan Pengemis di Luar Panti Sosial","sub":[
          {"kode":"1.06.04.2.01.0001","nama":"Penyediaan Permakanan"},{"kode":"1.06.04.2.01.0002","nama":"Penyediaan Sandang"},{"kode":"1.06.04.2.01.0003","nama":"Penyediaan Alat Bantu"},{"kode":"1.06.04.2.01.0004","nama":"Pemberian Pelayanan Reunifikasi Keluarga"},{"kode":"1.06.04.2.01.0005","nama":"Pemberian Bimbingan Fisik, Mental, Spiritual, dan Sosial"},{"kode":"1.06.04.2.01.0006","nama":"Pemberian Bimbingan Sosial kepada Keluarga Penyandang Disabilitas Terlantar, Anak Terlantar, Lanjut Usia Terlantar, serta Gelandangan Pengemis dan Masyarakat"},{"kode":"1.06.04.2.01.0008","nama":"Pemberian Akses ke Layanan Pendidikan dan Kesehatan Dasar"},{"kode":"1.06.04.2.01.0009","nama":"Pemberian Layanan Data dan Pengaduan"},{"kode":"1.06.04.2.01.0010","nama":"Pemberian Layanan Kedaruratan"},{"kode":"1.06.04.2.01.0012","nama":"Pemberian Layanan Rujukan"},{"kode":"1.06.04.2.01.0014","nama":"Fasilitasi Pembuatan Dokumen Kependudukan bagi Penyandang Disabilitas Terlantar, Anak Terlantar, Lanjut Usia Terlantar, Gelandangan dan Pengemis Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"1.06.04.2.02","nama":"Rehabilitasi Sosial Penyandang Masalah Kesejahteraan Sosial (PMKS) Lainnya Bukan Korban HIV/AIDS dan NAPZA di Luar Panti Sosial","sub":[
          {"kode":"1.06.04.2.02.0006","nama":"Penyediaan Perbekalan Kesehatan di Luar Panti"},{"kode":"1.06.04.2.02.0007","nama":"Pemberian Bimbingan Fisik, Mental, Spiritual, dan Sosial"},{"kode":"1.06.04.2.02.0009","nama":"Fasilitasi Pembuatan Nomor Induk Kependudukan, Akta Kelahiran, Surat Nikah, dan Kartu Identitas Anak"},{"kode":"1.06.04.2.02.0014","nama":"Kerja Sama antar Lembaga dan Kemitraan dalam Pelaksanaan Rehabilitasi Sosial Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.06.05","nama":"PROGRAM PERLINDUNGAN DAN JAMINAN SOSIAL","kegiatan":[
        {"kode":"1.06.05.2.01","nama":"Pemeliharaan Anak-Anak Terlantar","sub":[
          {"kode":"1.06.05.2.01.0002","nama":"Rujukan Anak-Anak Terlantar"}
        ]},
        {"kode":"1.06.05.2.02","nama":"Pengelolaan Data Fakir Miskin Cakupan Daerah Kabupaten/Kota","sub":[
          {"kode":"1.06.05.2.02.0004","nama":"Fasilitasi Bantuan Pengembangan Ekonomi Masyarakat"},{"kode":"1.06.05.2.02.0006","nama":"Fasilitasi Bantuan Sosial Kesejahteraan Keluarga"},{"kode":"1.06.05.2.02.0008","nama":"Pengelolaan Data Fakir Miskin Cakupan Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.06.06","nama":"PROGRAM PENANGANAN BENCANA","kegiatan":[
        {"kode":"1.06.06.2.01","nama":"Perlindungan Sosial Korban Bencana Alam dan Sosial Kabupaten/Kota","sub":[
          {"kode":"1.06.06.2.01.0001","nama":"Penyediaan Makanan"},{"kode":"1.06.06.2.01.0002","nama":"Penyediaan Sandang"}
        ]},
        {"kode":"1.06.06.2.02","nama":"Penyelenggaraan Pemberdayaan Masyarakat Terhadap Kesiapsiagaan Bencana Kabupaten/Kota","sub":[
          {"kode":"1.06.06.2.02.0002","nama":"Koordinasi, Sosialisasi dan Pelaksanaan Taruna Siaga Bencana"},{"kode":"1.06.06.2.02.0003","nama":"Peningkatan Kapasitas Relawan Taruna Siaga Bencana Tingkat Muda"}
        ]},
      ]},
      {"kode":"1.06.07","nama":"PROGRAM PENGELOLAAN TAMAN MAKAM PAHLAWAN","kegiatan":[
        {"kode":"1.06.07.2.01","nama":"Pemeliharaan Taman Makam Pahlawan Nasional Kabupaten/Kota","sub":[
          {"kode":"1.06.07.2.01.0002","nama":"Pemeliharaan Taman Makam Pahlawan Nasional Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.06.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.06.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.06.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.06.01.2.01.0002","nama":"Koordinasi dan Penyusunan Dokumen RKA-SKPD"},{"kode":"1.06.01.2.01.0003","nama":"Koordinasi dan Penyusunan Dokumen Perubahan RKA-SKPD"},{"kode":"1.06.01.2.01.0004","nama":"Koordinasi dan Penyusunan DPA-SKPD"},{"kode":"1.06.01.2.01.0005","nama":"Koordinasi dan Penyusunan Perubahan DPA- SKPD"},{"kode":"1.06.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.06.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.06.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.06.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.06.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.06.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"1.06.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.06.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.06.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"1.06.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"1.06.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.06.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"1.06.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.06.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.06.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.06.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.06.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.06.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"1.06.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.06.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"1.06.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.06.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.06.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"1.06.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.06.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"1.06.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
      {"kode":"2.08.02","nama":"PROGRAM PENGARUSUTAMAAN GENDER DAN PEMBERDAYAAN PEREMPUAN","kegiatan":[
        {"kode":"2.08.02.2.01","nama":"Pelembagaan Pengarusutamaan Gender (PUG) pada Lembaga Pemerintah Kewenangan Kabupaten/Kota","sub":[
          {"kode":"2.08.02.2.01.0001","nama":"Koordinasi dan Sinkronisasi Perumusan Kebijakan Pelaksanaan PUG"},{"kode":"2.08.02.2.01.0007","nama":"Koordinasi dan Sinkronisasi Pelaksanaan PUG Kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.01.0010","nama":"Penyusunan Kebijakan Penyelenggaraan PUG Kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.01.0011","nama":"Pendampingan Penyelenggaraan PUG Kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.01.0012","nama":"Monitoring, Evaluasi, dan Pelaporan penyelenggaraan PUG kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.01.0013","nama":"Advokasi dan sosialisasi penyelenggaraan PUG kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.08.02.2.02","nama":"Pemberdayaan Perempuan Bidang Politik, Hukum, Sosial, dan Ekonomi pada Organisasi Kemasyarakatan Kewenangan Kabupaten/Kota","sub":[
          {"kode":"2.08.02.2.02.0003","nama":"Advokasi Kebijakan dan Pendampingan Peningkatan Partisipasi Perempuan dalam Politik, Hukum, Sosial dan Ekonomi"},{"kode":"2.08.02.2.02.0006","nama":"Pendampinganlembaga masyarakat pemberdayaan perempuan di bidang politik, atau hukum, atau sosial, dan atau ekonomi Kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.02.0007","nama":"Monitoring, Evaluasi, dan Pelaporan Pemberdayaan Perempuan Kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.02.0008","nama":"Sosialisasi Peningkatan Partisipasi Perempuan di Bidang Politik, Hukum, Sosial dan Ekonomi Kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.02.0009","nama":"Peningkatan kapasitas SDM pemberdayaan perempuan  di bidang politik, atau hukum, atau sosial, dan atau ekonomi Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.08.02.2.03","nama":"Penguatan dan Pengembangan Lembaga Penyedia Layanan Pemberdayaan Perempuan Kewenangan Kabupaten/Kota","sub":[
          {"kode":"2.08.02.2.03.0008","nama":"penguatan kerjasama antar lembaga penyedia layanan pemberdayaan perempuan kewenangan Kabupaten/Kota"},{"kode":"2.08.02.2.03.0009","nama":"monitoring evaluasi dan pelaporan penguatan dan pengembangan lembaga penyedia layanan pemberdayaan perempuan kewenangan Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.08.03","nama":"PROGRAM PERLINDUNGAN PEREMPUAN","kegiatan":[
        {"kode":"2.08.03.2.01","nama":"Pencegahan Kekerasan Terhadap Perempuan Lingkup Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.03.2.01.0004","nama":"Kerjasama para pihak dalam pencegahan KtP Kewenangan Kabupaten/Kota"},{"kode":"2.08.03.2.01.0006","nama":"Advokasi dan sosialisasi pencegahan KtP dan TPPO kepada pengambil kebijakan dan pemangku kepentingan Kewenangan Kabupaten/Kota"},{"kode":"2.08.03.2.01.0007","nama":"Penyusunan kebijakan pencegahan KtP dan TPPO (Strada, RAD) Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.08.03.2.02","nama":"Penyediaan Layanan Rujukan Lanjutan bagi Perempuan Korban Kekerasan yang Memerlukan Koordinasi Kewenangan Kabupaten/Kota","sub":[
          {"kode":"2.08.03.2.02.0003","nama":"&layanan kesehatan yang tidak dijamin BPJS, Jamkesda, dan sumber pendanaan lainnya bagi Perempuan Korban Kekerasan Tingkat  Kabupaten/Kota&"},{"kode":"2.08.03.2.02.0005","nama":"layanan pendampingan tenaga ahli bagi Perempuan Korban Kekerasan Tingkat Kabupaten/Kota"},{"kode":"2.08.03.2.02.0006","nama":"layanan rumah perlindungan bagi Perempuan Korban Kekerasan Tingkat   Kabupaten/Kota"},{"kode":"2.08.03.2.02.0007","nama":"layanan medikolegal bagi Perempuan Korban Kekerasan Tingka Kabupaten/Kota"},{"kode":"2.08.03.2.02.0008","nama":"Layanan  Pengaduan atau Penjangkauan bagi Perempuan Korban Kekerasan Tingkat Kabupaten/Kota"},{"kode":"2.08.03.2.02.0009","nama":"Layanan pendampingan korban bagi Perempuan Korban Kekerasan Tingkat Kabupaten/Kota"}
        ]},
        {"kode":"2.08.03.2.03","nama":"Penguatan dan Pengembangan Lembaga Penyedia Layanan Perlindungan Perempuan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.03.2.03.0007","nama":"pendampingan penguatan dan pengembangan Lembaga Penyedia Layanan Perlindungan Perempuan  kewenangan Kabupaten/Kota"},{"kode":"2.08.03.2.03.0008","nama":"Peningkatan Kapasitas Lembaga Penyedia Layanan Perlindungan Perempuan Kewenangan Kabupaten/Kota"},{"kode":"2.08.03.2.03.0009","nama":"Penguatan kerjasama  Antar Lembaga Penyedia Layanan Perlindungan Perempuan Kewenangan Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.08.04","nama":"PROGRAM PENINGKATAN KUALITAS KELUARGA","kegiatan":[
        {"kode":"2.08.04.2.01","nama":"Peningkatan Kualitas Keluarga dalam Mewujudkan Kesetaraan Gender (KG) dan Hak Anak Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.04.2.01.0005","nama":"Penyusunan Kebijakan mengenai peningkatan kualitas keluarga  Kewenangan Kabupaten/Kota"},{"kode":"2.08.04.2.01.0007","nama":"monitoring evaluasi dan pelaporan dalam peningkatan kualitas keluarga untuk Mewujudkan KG dan Perlindungan Anak Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.08.04.2.02","nama":"Penguatan dan Pengembangan Lembaga Penyedia Layanan Peningkatan Kualitas Keluarga dalam Mewujudkan KG dan Hak Anak yang Wilayah Kerjanya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.04.2.02.0004","nama":"monitoring evaluasi dan pelaporan Lembaga Penyedia Layanan Peningkatan Kualitas Keluarga Kewenangan Kabupaten/Kota"},{"kode":"2.08.04.2.02.0005","nama":"pendampingan Lembaga Penyedia Layanan Peningkatan Kualitas Keluarga Kewenangan Kabupaten/Kota"},{"kode":"2.08.04.2.02.0006","nama":"penguatan kerjasama antar Lembaga Penyedia Layanan Peningkatan Kualitas Keluarga Kewenangan Kabupaten/Kota"},{"kode":"2.08.04.2.02.0008","nama":"Advokasi dan Sosialisasi Pengembangan Lembaga Penyedia Layanan Peningkatan Kualitas Keluarga Kewenangan Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.08.05","nama":"PROGRAM PENGELOLAAN SISTEM DATA GENDER DAN ANAK","kegiatan":[
        {"kode":"2.08.05.2.01","nama":"Pengumpulan, Pengolahan Analisis dan Penyajian Data Gender dan Anak Dalam Kelembagaan Data di Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.05.2.01.0003","nama":"Penyediaan, Penyajian, dan Pemanfaatan Data Gender dan Anak Kabupaten/Kota"},{"kode":"2.08.05.2.01.0004","nama":"Advokasi dan penguatan jejaring lintas sektor dalam penyediaan data gender dan anak"},{"kode":"2.08.05.2.01.0005","nama":"Penguatan dan peningkatan kualitas data kekerasan terhadap perempuan dan anak hasil pencatatan dan pelaporan melalui Simfoni PPA"}
        ]},
      ]},
      {"kode":"2.08.06","nama":"PROGRAM PEMENUHAN HAK ANAK (PHA)","kegiatan":[
        {"kode":"2.08.06.2.01","nama":"Pelembagaan PHA pada Lembaga Pemerintah, Nonpemerintah, dan Dunia Usaha Kewenangan Kabupaten/Kota","sub":[
          {"kode":"2.08.06.2.01.0003","nama":"Advokasi dan sosialisasi Pelaksanaan Kebijakan Pemenuhan Hak Anak pada Lembaga Pemerintah, Non Pemerintah, Media dan Dunia Usaha Kewenangan  Kabupaten/Kota"},{"kode":"2.08.06.2.01.0004","nama":"Bimbingan Teknis Pelaksanaan Kebijakan Pemenuhan Hak Anak pada Lembaga Pemerintah, Non Pemerintah, Media dan Dunia Usaha Kewenangan Kabupaten/Kota"},{"kode":"2.08.06.2.01.0005","nama":"Pendampingan Penyelenggaraan Pelaksanaan Kebijakan Pemenuhan Hak Anak pada Lembaga Pemerintah, Non Pemerintah, Media dan Dunia Usaha Kewenangan Kabupaten/Kota"},{"kode":"2.08.06.2.01.0006","nama":"Monitoring, Evaluasi, dan Pelaporan Pelaksanaan Kebijakan Pemenuhan Hak Anak pada Lembaga Pemerintah, Non Pemerintah, Media dan Dunia Usaha Kewenangan Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.08.07","nama":"PROGRAM PERLINDUNGAN KHUSUS ANAK","kegiatan":[
        {"kode":"2.08.07.2.01","nama":"Pencegahan Kekerasan Terhadap Anak yang Melibatkan para Pihak Lingkup Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.07.2.01.0006","nama":"koordinasi dan sinkronisasi pencegahan kekerasan terhadap anak kewenangan kabupaten/kota"},{"kode":"2.08.07.2.01.0007","nama":"Advokasi dan sosialisasi pencegahan KtA kepada pengambil kebijakan dan pemangku kepentingan Kewenangan Kabupaten/Kota"},{"kode":"2.08.07.2.01.0009","nama":"Kerjasama para pihak dalam pencegahan KtA Kewenangan Kabupaten/Kota"},{"kode":"2.08.07.2.01.0010","nama":"Peningkatan kapasitas kepada SDM yang terkait langsung pencegahan KtA Kewenangan Kabupaten/Kota"},{"kode":"2.08.07.2.01.0011","nama":"Penyusunan kebijakan pencegahan KtA (Strada, RAD) Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.08.07.2.02","nama":"Penyediaan Layanan bagi Anak yang Memerlukan Perlindungan Khusus yang Memerlukan Koordinasi Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.07.2.02.0008","nama":"Layanan  Pengaduan atau Penjangkauan bagi Anak  Korban Kekerasan Tingkat  Kabupaten/Kota"},{"kode":"2.08.07.2.02.0009","nama":"layanan pendampingan tenaga ahli bagi Anak Korban Kekerasan Tingkat Kabupaten/Kota"},{"kode":"2.08.07.2.02.0010","nama":"layanan medikolegal bagi Anak Korban Kekerasan Tingkat Kabupaten/Kota"},{"kode":"2.08.07.2.02.0012","nama":"layanan rumah perlindungan bagi Anak Korban Kekerasan Tingkat   Kabupaten/Kota"},{"kode":"2.08.07.2.02.0013","nama":"Layanan pendampingan korban bagi Anak Korban Kekerasan Tingkat  Kabupaten/Kota"},{"kode":"2.08.07.2.02.0014","nama":"layanan kesehatan yang tidak dijamin BPJS, Jamkesda, dan sumber pendanaan lainnya bagi Anak Korban Kekerasan Tingkat Kabupaten/Kota"}
        ]},
        {"kode":"2.08.07.2.03","nama":"Penguatan dan Pengembangan Lembaga Penyedia Layanan bagi Anak yang Memerlukan Perlindungan Khusus Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.08.07.2.03.0007","nama":"Pengembangan KIE (komunikasi, informasi, dan edukasi) perlindungan khusus anak tingkat daerah kabupaten/kota"},{"kode":"2.08.07.2.03.0012","nama":"penguatan kerjasama antar lembaga penyedia layanan bagi Anak yang Memerlukan Perlindungan Khusus Tingkat Daerah Kabupaten/Kota"},{"kode":"2.08.07.2.03.0013","nama":"Peningkatan Kapasitas lembaga penyedia layanan bagi Anak yang Memerlukan Perlindungan Khusus Tingkat Daerah Kabupaten/Kotai"},{"kode":"2.08.07.2.03.0014","nama":"pendampingan penguatan dan pengembangan lembaga penyedia layanan bagi Anak yang Memerlukan Perlindungan Khusus Tingkat Daerah Kabupaten/Kota"}
        ]},
      ]},
    ]
  },
  "Dinas Tenaga Kerja, Transmigrasi, Koperasi dan UKM": {
    "program": [
      {"kode":"2.07.02","nama":"PROGRAM PERENCANAAN TENAGA KERJA","kegiatan":[
        {"kode":"2.07.02.2.01","nama":"Penyusunan Rencana Tenaga Kerja (RTK)","sub":[
          {"kode":"2.07.02.2.01.0001","nama":"Penyusunan Rencana Tenaga Kerja Makro"}
        ]},
      ]},
      {"kode":"2.07.03","nama":"PROGRAM PELATIHAN KERJA DAN PRODUKTIVITAS TENAGA KERJA","kegiatan":[
        {"kode":"2.07.03.2.01","nama":"Pelaksanaan Pelatihan berdasarkan Unit Kompetensi","sub":[
          {"kode":"2.07.03.2.01.0001","nama":"Proses Pelaksanaan Pendidikan dan Pelatihan Keterampilan bagi Pencari Kerja berdasarkan Klaster Kompetensi"},{"kode":"2.07.03.2.01.0002","nama":"Koordinasi Lintas Lembaga dan Kerja Sama dengan Sektor Swasta untuk Penyediaan Instruktur serta Sarana dan Prasarana Lembaga Pelatihan Kerja"},{"kode":"2.07.03.2.01.0003","nama":"Pengadaan Sarana Pelatihan Kerja Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.07.04","nama":"PROGRAM PENEMPATAN TENAGA KERJA","kegiatan":[
        {"kode":"2.07.04.2.01","nama":"Pelayanan antar Kerja di Daerah Kabupaten/Kota","sub":[
          {"kode":"2.07.04.2.01.0004","nama":"Penyelenggaraan Unit Layanan Disabilitas Ketenagakerjaan"}
        ]},
        {"kode":"2.07.04.2.03","nama":"Pengelolaan Informasi Pasar Kerja","sub":[
          {"kode":"2.07.04.2.03.0001","nama":"Pemeliharaan dan Operasional Aplikasi Informasi Pasar Kerja Online"},{"kode":"2.07.04.2.03.0003","nama":"Job Fair/Bursa Kerja"}
        ]},
        {"kode":"2.07.04.2.04","nama":"Pelindungan PMI (Pra dan Purna Penempatan) di Daerah Kabupaten/Kota","sub":[
          {"kode":"2.07.04.2.04.0001","nama":"Peningkatan Pelindungan dan Kompetensi Calon Pekerja Migran Indonesia (PMI)/Pekerja Migran Indonesia (PMI)"}
        ]},
      ]},
      {"kode":"2.07.05","nama":"PROGRAM HUBUNGAN INDUSTRIAL","kegiatan":[
        {"kode":"2.07.05.2.01","nama":"Pengesahan Peraturan Perusahaan dan Pendaftaran Perjanjian Kerja Bersama untuk Perusahaan yang Hanya Beroperasi dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"2.07.05.2.01.0001","nama":"Pengesahan Peraturan Perusahaan bagi Perusahaan"},{"kode":"2.07.05.2.01.0003","nama":"Penyelenggaraan Pendataan dan Informasi Sarana Hubungan Industrial dan Jaminan Sosial Tenaga Kerja serta Pengupahan"}
        ]},
        {"kode":"2.07.05.2.02","nama":"Pencegahan dan Penyelesaian Perselisihan Hubungan Industrial, Mogok Kerja dan Penutupan Perusahaan di Daerah Kabupaten/Kota","sub":[
          {"kode":"2.07.05.2.02.0001","nama":"Pencegahan Perselisihan Hubungan Industrial, Mogok Kerja, dan Penutupan Perusahaan yang Berakibat/Berdampak pada Kepentingan di 1 (Satu) Daerah Kabupaten/Kota"},{"kode":"2.07.05.2.02.0005","nama":"Pengembangan Pelaksanaan Jaminan Sosial Tenaga Kerja dan Fasilitas Kesejahteraan Pekerja"}
        ]},
      ]},
      {"kode":"2.07.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.07.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.07.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.07.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.07.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.07.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.07.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.07.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.07.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"2.07.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.07.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.07.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"2.07.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
        {"kode":"2.07.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.07.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"2.07.01.2.05.0009","nama":"Pendidikan dan Pelatihan Pegawai Berdasarkan Tugas dan Fungsi"}
        ]},
        {"kode":"2.07.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.07.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"2.07.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.07.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.07.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.07.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"2.07.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.07.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"2.07.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.07.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.07.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.07.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"2.07.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.07.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.07.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.07.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.07.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.07.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"2.07.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"}
        ]},
      ]},
      {"kode":"2.17.03","nama":"PROGRAM PENGAWASAN DAN PEMERIKSAAN KOPERASI","kegiatan":[
        {"kode":"2.17.03.2.01","nama":"Pemeriksaan dan Pengawasan Koperasi, Koperasi Simpan Pinjam/Unit Simpan Pinjam Koperasi yang Wilayah Keanggotaannya dalam Daerah Kabupaten/ Kota","sub":[
          {"kode":"2.17.03.2.01.0004","nama":"Pelaksanaan Proses Pemeriksaan dan Pengawasan Koperasi yang Wilayah Keanggotaannya Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.17.04","nama":"PROGRAM PENILAIAN KESEHATAN KSP/USP KOPERASI","kegiatan":[
        {"kode":"2.17.04.2.01","nama":"Penilaian Kesehatan Koperasi Simpan Pinjam/Unit Simpan Pinjam Koperasi yang Wilayah Keanggotaanya dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"2.17.04.2.01.0003","nama":"Penilaian Kesehatan Koperasi Meliputi Tata Kelola, Profil Risiko, Kinerja Keuangan, dan Permodalan"}
        ]},
      ]},
      {"kode":"2.17.05","nama":"PROGRAM PENDIDIKAN DAN LATIHAN PERKOPERASIAN","kegiatan":[
        {"kode":"2.17.05.2.01","nama":"Pendidikan dan Latihan Perkoperasian Bagi Koperasi yang Wilayah Keanggotaan dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.17.05.2.01.0001","nama":"Peningkatan Pemahaman dan Pengetahuan Perkoperasian serta Kapasitas dan Kompetensi SDM Koperasi"}
        ]},
      ]},
      {"kode":"2.17.06","nama":"PROGRAM PEMBERDAYAAN DAN PERLINDUNGAN KOPERASI","kegiatan":[
        {"kode":"2.17.06.2.01","nama":"Pemberdayaan dan Perlindungan Koperasi yang Keanggotaannya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.17.06.2.01.0005","nama":"Peningkatan Produktivitas, Nilai Tambah, Akses Pasar, Akses Pembiayaan, Penguatan Kelembagaan, Penataan Manajemen, Standarisasi, dan Restrukturisasi Usaha"}
        ]},
      ]},
      {"kode":"2.17.07","nama":"PROGRAM PEMBERDAYAAN USAHA MENENGAH, USAHA KECIL, DAN USAHA MIKRO (UMKM)","kegiatan":[
        {"kode":"2.17.07.2.01","nama":"Pemberdayaan Usaha Mikro yang Dilakukan Melalui Pendataan, Kemitraan, Kemudahan Perizinan, Penguatan Kelembagaan dan Koordinasi dengan Para Pemangku Kepentingan","sub":[
          {"kode":"2.17.07.2.01.0002","nama":"Pemberdayaan Melalui Kemitraan Usaha Mikro"},{"kode":"2.17.07.2.01.0004","nama":"Pemberdayaan Kelembagaan Potensi dan Pengembangan Usaha Mikro"},{"kode":"2.17.07.2.01.0014","nama":"Penyusunan Basis Data Usaha Mikro"}
        ]},
      ]},
      {"kode":"2.17.08","nama":"PROGRAM PENGEMBANGAN UMKM","kegiatan":[
        {"kode":"2.17.08.2.01","nama":"Pengembangan Usaha Mikro dengan Orientasi Peningkatan Skala Usaha Menjadi Usaha Kecil","sub":[
          {"kode":"2.17.08.2.01.0002","nama":"Pengembangan Usaha Mikro"},{"kode":"2.17.08.2.01.0003","nama":"Penumbuhan dan Pengembangan Kewirausahaan"},{"kode":"2.17.08.2.01.0005","nama":"Fasilitasi Inkubator Usaha Mikro"}
        ]},
      ]},
      {"kode":"3.32.02","nama":"PROGRAM PERENCANAAN KAWASAN TRANSMIGRASI","kegiatan":[
        {"kode":"3.32.02.2.01","nama":"Pencadangan Tanah untuk Kawasan Transmigrasi","sub":[
          {"kode":"3.32.02.2.01.0004","nama":"Penatausahaan Pencadangan Tanah untuk Kawasan Transmigrasi"}
        ]},
      ]},
      {"kode":"3.32.03","nama":"PROGRAM PEMBANGUNAN KAWASAN TRANSMIGRASI","kegiatan":[
        {"kode":"3.32.03.2.01","nama":"Penataan Persebaran Penduduk yang Berasal dari 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"3.32.03.2.01.0001","nama":"Koordinasi dan Sinkronisasi Kerja Sama Pembangunan Transmigrasi yang Berasal dari 1 (Satu) Daerah Kabupaten/Kota"},{"kode":"3.32.03.2.01.0006","nama":"Pelatihan Transmigrasi"}
        ]},
      ]},
      {"kode":"3.32.04","nama":"PROGRAM PENGEMBANGAN KAWASAN TRANSMIGRASI","kegiatan":[
        {"kode":"3.32.04.2.01","nama":"Pengembangan Satuan Permukiman pada Tahap Kemandirian","sub":[
          {"kode":"3.32.04.2.01.0002","nama":"Penguatan Infrastruktur Sosial, Ekonomi dan Kelembagaan dalam rangka Kemandirian Satuan Pemukiman"}
        ]},
      ]},
    ]
  },
  "Dinas Ketahanan Pangan dan Perikanan": {
    "program": [
      {"kode":"2.09.02","nama":"PROGRAM PENGELOLAAN SUMBER DAYA EKONOMI UNTUK KEDAULATAN dan KEMANDIRIAN PANGAN","kegiatan":[
        {"kode":"2.09.02.2.01","nama":"Penyediaan Infrastruktur dan Seluruh Pendukung Kemandirian Pangan sesuai Kewenangan Daerah Kabupaten/Kota","sub":[
          {"kode":"2.09.02.2.01.0006","nama":"Penyediaan Infrastruktur Cadangan Pangan Pemerintah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.09.03","nama":"PROGRAM PENINGKATAN DIVERSIFIKASI DAN KETAHANAN PANGAN MASYARAKAT","kegiatan":[
        {"kode":"2.09.03.2.01","nama":"Penyediaan dan Penyaluran Pangan Pokok atau Pangan Lainnya sesuai dengan Kebutuhan Daerah Kabupaten/Kota dalam rangka Stabilisasi Pasokan dan Harga Pangan","sub":[
          {"kode":"2.09.03.2.01.0003","nama":"Koordinasi, Sinkronisasi dan Pelaksanaan Distribusi Pangan Pokok dan Pangan Lainnya"},{"kode":"2.09.03.2.01.0008","nama":"Stabilisasi Pasokan dan Harga Pangan Tingkat Produsen dan Konsumen di Kabupaten/Kota"},{"kode":"2.09.03.2.01.0009","nama":"Pengembangan usaha pengolahan Pangan Berbasis Sumber Daya Lokal"},{"kode":"2.09.03.2.01.0016","nama":"Penyusunan Neraca Bahan Makanan (NBM)"}
        ]},
        {"kode":"2.09.03.2.02","nama":"Pengelolaan dan Keseimbangan Cadangan Pangan Kabupaten/Kota","sub":[
          {"kode":"2.09.03.2.02.0003","nama":"Pengadaan Cadangan Pangan Pemerintah Kabupaten/Kota"},{"kode":"2.09.03.2.02.0006","nama":"Pengelolaan Cadangan Pangan Pemerintah Kab/Kota"}
        ]},
        {"kode":"2.09.03.2.04","nama":"Pelaksanaan Pencapaian Target Konsumsi Pangan Perkapita/Tahun sesuai dengan Angka Kecukupan Gizi","sub":[
          {"kode":"2.09.03.2.04.0002","nama":"Pemberdayaan Masyarakat dalam Penganekaragaman Konsumsi Pangan Berbasis Sumber Daya Lokal"},{"kode":"2.09.03.2.04.0003","nama":"Koordinasi dan Sinkronisasi Pemantauan dan Evaluasi Konsumsi per Kapita per Tahun"}
        ]},
      ]},
      {"kode":"2.09.04","nama":"PROGRAM PENANGANAN KERAWANAN PANGAN","kegiatan":[
        {"kode":"2.09.04.2.01","nama":"Penyusunan Peta Kerentanan dan Ketahanan Pangan Kecamatan","sub":[
          {"kode":"2.09.04.2.01.0001","nama":"Penyusunan, Pemutakhiran dan Analisis Peta Ketahanan dan Kerentanan Pangan"}
        ]},
        {"kode":"2.09.04.2.02","nama":"Penanganan Kerawanan Pangan Kewenangan Kabupaten/Kota","sub":[
          {"kode":"2.09.04.2.02.0003","nama":"Koordinasi dan Sinkronisasi Penanganan Kerawanan Pangan dan Gizi Kabupaten/Kota"},{"kode":"2.09.04.2.02.0005","nama":"Penyusunan Peta Situasi Kewaspadaan Pangan dan Gizi Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.09.05","nama":"PROGRAM PENGAWASAN KEAMANAN PANGAN","kegiatan":[
        {"kode":"2.09.05.2.01","nama":"Pelaksanaan Pengawasan Keamanan Pangan Segar Daerah Kabupaten/Kota","sub":[
          {"kode":"2.09.05.2.01.0004","nama":"Rekomendasi Keamanan Pangan Segar Asal Tumbuhan Daerah Kabupaten/Kota"},{"kode":"2.09.05.2.01.0007","nama":"Penyediaan Sarana Pengujian keamanan dan mutu pangan segar asal tumbuhan Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.09.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.09.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.09.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.09.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.09.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.09.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.09.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.09.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.09.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"2.09.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.09.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.09.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"2.09.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
        {"kode":"2.09.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.09.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.09.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.09.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.09.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.09.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.09.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.09.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.09.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"}
        ]},
        {"kode":"2.09.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.09.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.09.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.09.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.09.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"2.09.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
      {"kode":"3.25.03","nama":"PROGRAM PENGELOLAAN PERIKANAN TANGKAP","kegiatan":[
        {"kode":"3.25.03.2.01","nama":"Pengelolaan Penangkapan Ikan di Wilayah Sungai, Danau, Waduk, Rawa, dan Genangan Air Lainnya yang Dapat Diusahakan dalam 1 (Satu) Daerah Kabupaten/ Kota","sub":[
          {"kode":"3.25.03.2.01.0001","nama":"Penyediaan Data dan Informasi Sumber Daya Ikan"},{"kode":"3.25.03.2.01.0002","nama":"Penyediaan Prasarana Usaha Perikanan Tangkap"}
        ]},
        {"kode":"3.25.03.2.02","nama":"Pemberdayaan Nelayan Kecil dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"3.25.03.2.02.0001","nama":"Pengembangan Kapasitas Nelayan Kecil"},{"kode":"3.25.03.2.02.0002","nama":"Pelaksanaan Fasilitasi Pembentukan dan Pengembangan Kelembagaan Nelayan Kecil"}
        ]},
        {"kode":"3.25.03.2.03","nama":"Pengelolaan dan Penyelenggaraan Tempat Pelelangan Ikan (TPI)","sub":[
          {"kode":"3.25.03.2.03.0002","nama":"Pelayanan Penyelenggaraan Tempat Pelelangan Ikan (TPI)"}
        ]},
      ]},
      {"kode":"3.25.04","nama":"PROGRAM PENGELOLAAN PERIKANAN BUDIDAYA","kegiatan":[
        {"kode":"3.25.04.2.02","nama":"Pemberdayaan Pembudi Daya Ikan Kecil","sub":[
          {"kode":"3.25.04.2.02.0001","nama":"Pengembangan Kapasitas Pembudi Daya Ikan Kecil"},{"kode":"3.25.04.2.02.0002","nama":"Pelaksanaan Fasilitasi Pembentukan dan Pengembangan Kelembagaan Pembudi Daya Ikan Kecil"}
        ]},
        {"kode":"3.25.04.2.04","nama":"Pengelolaan Pembudidayaan Ikan","sub":[
          {"kode":"3.25.04.2.04.0001","nama":"Penyediaan Data dan Informasi Pembudidayaan Ikan dalam 1 (Satu) Daerah Kabupaten/Kota"},{"kode":"3.25.04.2.04.0002","nama":"Penyediaan Prasarana Pembudidayaan Ikan dalam 1 (Satu) Daerah Kabupaten/Kota"},{"kode":"3.25.04.2.04.0009","nama":"Penjaminan Ketersediaan Sarana Pembudidayaan Ikan dalam 1 (Satu) Daerah Kabupaten/Kota"},{"kode":"3.25.04.2.04.0010","nama":"Pembinaan dan Pemantauan Pembudidayaan Ikan di Darat"}
        ]},
      ]},
      {"kode":"3.25.06","nama":"PROGRAM PENGOLAHAN DAN PEMASARAN HASIL PERIKANAN","kegiatan":[
        {"kode":"3.25.06.2.01","nama":"Penerbitan Tanda Daftar Usaha Pengolahan Hasil Perikanan bagi Usaha Skala Mikro dan Kecil","sub":[
          {"kode":"3.25.06.2.01.0005","nama":"Penyediaan Data dan Informasi Usaha Pemasaran dan Pengolahan Hasil Perikanan dalam 1 (Satu) Daerah Kabupaten/Kota berdasarkan skala usaha dan risiko"}
        ]},
        {"kode":"3.25.06.2.02","nama":"Pembinaan Mutu dan Keamanan Hasil Perikanan bagi Usaha Pengolahan dan Pemasaran Skala Mikro dan Kecil","sub":[
          {"kode":"3.25.06.2.02.0002","nama":"Pembinaan terhadap Penerapan Persyaratan Perizinan Berusaha Pada Usaha Pengolahan dan Pemasaran Hasil Perikanan sesuai Skala Usaha dan Risiko"}
        ]},
        {"kode":"3.25.06.2.03","nama":"Penyediaan dan Penyaluran Bahan Baku Industri Pengolahan Ikan dalam 1 (Satu) Daerah Kabupaten/ Kota","sub":[
          {"kode":"3.25.06.2.03.0001","nama":"Peningkatan Ketersediaan Ikan untuk Konsumsi dan Usaha Pengolahan dalam 1 (Satu) Daerah Kabupaten/Kota"},{"kode":"3.25.06.2.03.0002","nama":"Pemberian Fasilitas bagi Pelaku Usaha Perikanan Skala Mikro dan Kecil dalam 1 (Satu) Daerah Kabupaten/Kota"}
        ]},
      ]},
    ]
  },
  "Dinas Lingkungan Hidup dan Pertanahan": {
    "program": [
      {"kode":"2.10.04","nama":"PROGRAM PENYELESAIAN SENGKETA TANAH GARAPAN","kegiatan":[
        {"kode":"2.10.04.2.01","nama":"Penyelesaian Sengketa Tanah Garapan dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.10.04.2.01.0004","nama":"Mediasi Penyelesaian Kasus Pertanahan dalam 1 (satu) Daerah Kabupaten/Kota"},{"kode":"2.10.04.2.01.0005","nama":"Inventarisasi Kasus Pertanahan dalam 1 (satu) Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.10.05","nama":"PROGRAM PENYELESAIAN GANTI KERUGIAN DAN SANTUNAN TANAH UNTUK PEMBANGUNAN","kegiatan":[
        {"kode":"2.10.05.2.01","nama":"Penyelesaian Masalah Ganti Kerugian dan Santunan Tanah untuk Pembangunan oleh Pemerintah Daerah Kabupaten/Kota","sub":[
          {"kode":"2.10.05.2.01.0002","nama":"Koordinasi dan Sinkronisasi Penyelesaian Masalah Ganti Kerugian dan Santunan Tanah untuk Pembangunan oleh Pemerintah Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.10.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.10.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.10.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"2.10.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.10.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"}
        ]},
      ]},
      {"kode":"2.11.02","nama":"PROGRAM PERENCANAAN LINGKUNGAN HIDUP","kegiatan":[
        {"kode":"2.11.02.2.01","nama":"Rencana Perlindungan dan Pengelolaan Lingkungan Hidup (RPPLH) Kabupaten/Kota","sub":[
          {"kode":"2.11.02.2.01.0002","nama":"Pengendalian Pelaksanaan RPPLH Kabupaten/Kota"},{"kode":"2.11.02.2.01.0007","nama":"Pemantauan dan Evaluasi RPPLH Kabupaten/Kota yang telah ditetapkan"}
        ]},
        {"kode":"2.11.02.2.02","nama":"Penyelenggaraan Kajian Lingkungan Hidup Strategis (KLHS) Kabupaten/Kota","sub":[
          {"kode":"2.11.02.2.02.0004","nama":"Pemantauan dan Evaluasi KLHS"}
        ]},
      ]},
      {"kode":"2.11.03","nama":"PROGRAM PENGENDALIAN PENCEMARAN DAN/ATAU KERUSAKAN LINGKUNGAN HIDUP","kegiatan":[
        {"kode":"2.11.03.2.01","nama":"Pencegahan Pencemaran dan/atau Kerusakan Lingkungan Hidup Kabupaten/Kota","sub":[
          {"kode":"2.11.03.2.01.0001","nama":"Koordinasi, Sinkronisasi, dan Pelaksanaan Pencegahan Pencemaran Lingkungan Hidup Dilaksanakan Terhadap Media Tanah, Air, Udara, dan Laut"},{"kode":"2.11.03.2.01.0002","nama":"Koordinasi, Sinkronisasi dan Pelaksanaan Pengendalian Emisi Gas Rumah Kaca, Mitigasi dan Adaptasi Perubahan Iklim"},{"kode":"2.11.03.2.01.0007","nama":"Pelaksanaan pemantauan kualitas Lingkungan Hidup terhadap Media Tanah, Air, Udara, dan Laut"},{"kode":"2.11.03.2.01.0008","nama":"Pelaksanaan sosialisasi, pembinaan, monitoring, evaluasi dan pelaporan"},{"kode":"2.11.03.2.01.0014","nama":"Pelaksanaan upaya adaptasi perubahan  iklim tingkat kabupaten/kota"}
        ]},
        {"kode":"2.11.03.2.02","nama":"Penanggulangan Pencemaran dan/atau Kerusakan Lingkungan Hidup Kabupaten/Kota","sub":[
          {"kode":"2.11.03.2.02.0001","nama":"Pemberian Informasi Peringatan Pencemaran dan/atau Kerusakan Lingkungan Hidup pada Masyarakat"},{"kode":"2.11.03.2.02.0003","nama":"Penghentian Pencemaran dan/atau Kerusakan Lingkungan Hidup"}
        ]},
      ]},
      {"kode":"2.11.04","nama":"PROGRAM PENGELOLAAN KEANEKARAGAMAN HAYATI (KEHATI)","kegiatan":[
        {"kode":"2.11.04.2.01","nama":"Pengelolaan Keanekaragaman Hayati Kabupaten/Kota","sub":[
          {"kode":"2.11.04.2.01.0004","nama":"Pengelolaan Ruang Terbuka Hijau (RTH)"},{"kode":"2.11.04.2.01.0007","nama":"Pengelolaan Sarana dan Prasarana Keanekaragaman Hayati"},{"kode":"2.11.04.2.01.0009","nama":"Pengelolaan Taman Keanekaragaman Hayati di Luar Kawasan Hutan"}
        ]},
      ]},
      {"kode":"2.11.05","nama":"PROGRAM PENGENDALIAN BAHAN BERBAHAYA DAN BERACUN (B3) DAN LIMBAH BAHAN BERBAHAYA DAN BERACUN (LIMBAH B3)","kegiatan":[
        {"kode":"2.11.05.2.01","nama":"Penyimpanan sementara Limbah B3","sub":[
          {"kode":"2.11.05.2.01.0006","nama":"Pembinaan dan pemantauan pelaksanaan rincian teknis penyimpanan sementara limbah B3"}
        ]},
        {"kode":"2.11.05.2.02","nama":"Pengumpulan Limbah B3 dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"2.11.05.2.02.0002","nama":"Koordinasi dan Sinkronisasi Pengelolaan Limbah B3 dengan Pemerintah Provinsi dalam rangka Pengangkutan, Pemanfaatan, Pengolahan, dan/atau Penimbunan"},{"kode":"2.11.05.2.02.0007","nama":"Pembinaan dan pemantauan pelaksanaan pengumpulan limbah B3"}
        ]},
      ]},
      {"kode":"2.11.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN TERHADAP IZIN LINGKUNGAN DAN IZIN PERLINDUNGAN DAN PENGELOLAAN LINGKUNGAN HIDUP (PPLH)","kegiatan":[
        {"kode":"2.11.06.2.01","nama":"Pembinaan dan Pengawasan Terhadap Usaha dan/atau Kegiatan yang Izin Lingkungan dan Izin PPLH Diterbitkan oleh Pemerintah Daerah Kabupaten/Kota","sub":[
          {"kode":"2.11.06.2.01.0001","nama":"Fasilitasi Pemenuhan Ketentuan dan Kewajiban Izin Lingkungan dan/atau Izin PPLH"},{"kode":"2.11.06.2.01.0007","nama":"Pengembangan Kapasitas Pejabat Pengawas Lingkungan Hidup"},{"kode":"2.11.06.2.01.0009","nama":"Pengawasan Perizinan Berusaha atau Persetujuan Pemerintah terkait Persetujuan Lingkungan yang diterbitkan oleh Pemerintah Daerah Kabupaten/Kota dan Peraturan Perundang-undangan di bidang Perlindungan dan Pengelolaan Lingkungan Hidup"},{"kode":"2.11.06.2.01.0011","nama":"Layanan Sarana Prasarana Penegakan Hukum Bidang Lingkungan Hidup"}
        ]},
      ]},
      {"kode":"2.11.11","nama":"PROGRAM PENGELOLAAN PERSAMPAHAN","kegiatan":[
        {"kode":"2.11.11.2.01","nama":"Pengelolaan Sampah","sub":[
          {"kode":"2.11.11.2.01.0004","nama":"Peningkatan Peran Serta Masyarakat dalam Pengelolaan Persampahan"},{"kode":"2.11.11.2.01.0007","nama":"Penyediaan Sarana dan Prasarana Pengelolaan Persampahan di TPA/TPST/SPA Kabupaten/Kota"},{"kode":"2.11.11.2.01.0011","nama":"Pelaksanaan pemantauan, pembinaan, verifikasi dan pengawasan atas penerapan Rencana, Kebijakan dan Teknis pengelolaan Sampah kabupaten/kota"},{"kode":"2.11.11.2.01.0015","nama":"Penanganan sampah melalui pengoperasian  dan pemeliharaan sarana dan prasarana  penanganan sampah"},{"kode":"2.11.11.2.01.0017","nama":"Penanganan sampah melalui pemilahan dan pengolahan sampah di instalasi pengolahan sampah TPS3R, PDU, TPST, TPS, SPA, PSEL/PLTSa, RDF, pusat pengomposan, biodigester, Bank Sampah dan fasilitas lainnya sesuai dengan peraturan perundangan"},{"kode":"2.11.11.2.01.0020","nama":"Penanganan sampah melalui pemrosesan  akhir sampah di TPA/TPST kabupaten/kota atau TPA/TPST Regional"}
        ]},
        {"kode":"2.11.11.2.03","nama":"Pembinaan dan Pengawasan Pengelolaan Sampah yang Diselenggarakan oleh Pihak Swasta","sub":[
          {"kode":"2.11.11.2.03.0001","nama":"Fasilitasi Pemenuhan Ketentuan Terkait Izin Usaha dan Standar Teknis Pengelolaan Sampah"},{"kode":"2.11.11.2.03.0003","nama":"Monitoring dan Evaluasi Pemenuhan Target dan Standar Pelayanan Pengelolaan Sampah"},{"kode":"2.11.11.2.03.0004","nama":"Pembinaan dan pengawasan pelaksanaan perizinan pengelolaan sampah"}
        ]},
      ]},
      {"kode":"2.11.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.11.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.11.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.11.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.11.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"2.11.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.11.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.11.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"}
        ]},
        {"kode":"2.11.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.11.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.11.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.11.01.2.05.0011","nama":"Bimbingan Teknis Implementasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"2.11.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.11.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.11.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.11.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.11.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.11.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.11.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.11.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.11.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"2.11.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"}
        ]},
        {"kode":"2.11.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.11.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"}
        ]},
      ]},
    ]
  },
  "Dinas Kependudukan dan Pencatatan Sipil": {
    "program": [
      {"kode":"2.12.02","nama":"PROGRAM PENDAFTARAN PENDUDUK","kegiatan":[
        {"kode":"2.12.02.2.01","nama":"Pelayanan Pendaftaran Penduduk","sub":[
          {"kode":"2.12.02.2.01.0001","nama":"Pendataan Penduduk Non Permanen dan Rentan Administrasi Kependudukan"},{"kode":"2.12.02.2.01.0002","nama":"Pencatatan, Penatausahaan dan Penerbitan Dokumen Atas Pendaftaran Penduduk"},{"kode":"2.12.02.2.01.0004","nama":"Peningkatan Pelayanan Pendaftaran Penduduk"},{"kode":"2.12.02.2.01.0005","nama":"Pencatatan, Penatausahaan dan Penerbitan Dokumen Atas Pelaporan Peristiwa Kependudukan"},{"kode":"2.12.02.2.01.0008","nama":"Pengumpulan, Analisis, dan Diseminasi Data Terkait Pendaftaran dan Perkembangan Penduduk"}
        ]},
        {"kode":"2.12.02.2.02","nama":"Penataan Pendaftaran Penduduk","sub":[
          {"kode":"2.12.02.2.02.0001","nama":"Penyusunan Tata Cara Perencanaan, Pelaksanaan, Pemantauan, Evaluasi, Pengendalian, dan Pelaporan Penyelenggaraan Adminduk Terkait Pendaftaran Penduduk"},{"kode":"2.12.02.2.02.0002","nama":"Pengadaan Dokumen Kependudukan selain Blangko KTP-El, Formulir, dan Buku Terkait Pendaftaran Penduduk Sesuai dengan Kebutuhan"}
        ]},
      ]},
      {"kode":"2.12.03","nama":"PROGRAM PENCATATAN SIPIL","kegiatan":[
        {"kode":"2.12.03.2.01","nama":"Pelayanan Pencatatan Sipil","sub":[
          {"kode":"2.12.03.2.01.0001","nama":"Pencatatan, Penatausahaan dan Penerbitan Dokumen Atas Pelaporan Peristiwa Penting"},{"kode":"2.12.03.2.01.0003","nama":"Pengumpulan, Analisis, dan Diseminasi Data Pencatatan Sipil"},{"kode":"2.12.03.2.01.0005","nama":"Pengadaan Dokumen Kependudukan selain Blangko KTP-El, Formulir, dan Buku Terkait Pencatatan Sipil Sesuai dengan Kebutuhan"}
        ]},
        {"kode":"2.12.03.2.02","nama":"Penyelenggaraan Pencatatan Sipil","sub":[
          {"kode":"2.12.03.2.02.0001","nama":"Koordinasi dengan Kantor Kementerian yang Menyelenggarakan Urusan Pemerintahan di Bidang Agama Kabupaten/Kota dan Pengadilan Agama yang Berkaitan dengan Pencatatan Nikah, Talak, Cerai, dan Rujuk bagi Penduduk yang Beragama Islam"},{"kode":"2.12.03.2.02.0006","nama":"Fasilitasi Terkait Pencatatan Sipil"}
        ]},
      ]},
      {"kode":"2.12.04","nama":"PROGRAM PENGELOLAAN INFORMASI ADMINISTRASI KEPENDUDUKAN","kegiatan":[
        {"kode":"2.12.04.2.01","nama":"Pengumpulan Data Kependudukan dan Pemanfaatan dan Penyajian Database Kependudukan","sub":[
          {"kode":"2.12.04.2.01.0001","nama":"Pengolahan dan Penyajian Data Kependudukan"},{"kode":"2.12.04.2.01.0002","nama":"Kerja Sama Pemanfaatan Data Kependudukan"},{"kode":"2.12.04.2.01.0003","nama":"Inventarisasi Data untuk Kepentingan Pembangunan Daerah"}
        ]},
        {"kode":"2.12.04.2.03","nama":"Penyelenggaraan Pengelolaan Informasi Administrasi Kependudukan","sub":[
          {"kode":"2.12.04.2.03.0007","nama":"Komunikasi, Informasi, dan Edukasi kepada Pemangku Kepentingan dan Masyarakat"}
        ]},
      ]},
      {"kode":"2.12.05","nama":"PROGRAM PENGELOLAAN PROFIL KEPENDUDUKAN","kegiatan":[
        {"kode":"2.12.05.2.01","nama":"Penyusunan Profil Kependudukan","sub":[
          {"kode":"2.12.05.2.01.0002","nama":"Penyusunan Profil Data Perkembangan dan Proyeksi Kependudukan serta Kebutuhan yang Lain"}
        ]},
      ]},
      {"kode":"2.12.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.12.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.12.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.12.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.12.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.12.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.12.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.12.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"2.12.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.12.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.12.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.12.01.2.05.0004","nama":"Koordinasi dan Pelaksanaan Sistem Informasi Kepegawaian"}
        ]},
        {"kode":"2.12.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.12.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.12.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.12.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.12.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"}
        ]},
        {"kode":"2.12.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.12.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.12.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"2.12.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.12.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.12.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"2.12.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"2.12.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.12.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.12.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Pemberdayaan Masyarakat dan Desa": {
    "program": [
      {"kode":"2.13.02","nama":"PROGRAM PENATAAN DESA","kegiatan":[
        {"kode":"2.13.02.2.01","nama":"Penyelenggaraan Penataan Desa","sub":[
          {"kode":"2.13.02.2.01.0001","nama":"Pembentukan, Penghapusan, Penggabungan, dan Perubahan Status Desa"},{"kode":"2.13.02.2.01.0002","nama":"Fasilitasi Tata Wilayah Desa"},{"kode":"2.13.02.2.01.0004","nama":"Fasilitasi Penamaan dan Kode Desa"},{"kode":"2.13.02.2.01.0006","nama":"Fasilitasi Sarana dan Prasarana Desa"}
        ]},
      ]},
      {"kode":"2.13.03","nama":"PROGRAM PENINGKATAN KERJA SAMA DESA","kegiatan":[
        {"kode":"2.13.03.2.01","nama":"Fasilitasi Kerja Sama antar Desa","sub":[
          {"kode":"2.13.03.2.01.0001","nama":"Fasilitasi Kerja Sama Antar Desa dalam Kabupaten/Kota"},{"kode":"2.13.03.2.01.0002","nama":"Fasilitasi Kerja Sama Antar Desa dengan Pihak Ketiga dalam Kabupaten/Kota"},{"kode":"2.13.03.2.01.0003","nama":"Fasilitasi Pembangunan Kawasan Perdesaan"}
        ]},
      ]},
      {"kode":"2.13.04","nama":"PROGRAM ADMINISTRASI PEMERINTAHAN DESA","kegiatan":[
        {"kode":"2.13.04.2.01","nama":"Pembinaan dan Pengawasan Penyelenggaraan Administrasi Pemerintahan Desa","sub":[
          {"kode":"2.13.04.2.01.0001","nama":"Fasilitasi Penyelenggaraan Administrasi Pemerintahan Desa"},{"kode":"2.13.04.2.01.0003","nama":"Fasilitasi Penyusunan Perencanaan Pembangunan Desa"},{"kode":"2.13.04.2.01.0004","nama":"Fasilitasi Pengelolaan Keuangan Desa"},{"kode":"2.13.04.2.01.0008","nama":"Pembinaan dan Pemberdayaan BUM Desa dan Lembaga Kerja Sama antar Desa"},{"kode":"2.13.04.2.01.0009","nama":"Penyelenggaraan Pemilihan, Pengangkatan dan Pemberhentian Kepala Desa"},{"kode":"2.13.04.2.01.0011","nama":"Fasilitasi Penyusunan Profil Desa"},{"kode":"2.13.04.2.01.0012","nama":"Fasilitasi Manajemen Pemerintahan Desa"},{"kode":"2.13.04.2.01.0013","nama":"Fasilitasi Pengelolaan Aset Desa"},{"kode":"2.13.04.2.01.0018","nama":"Fasilitasi Evaluasi Perkembangan Desa serta Lomba Desa dan Kelurahan"}
        ]},
      ]},
      {"kode":"2.13.05","nama":"PROGRAM PEMBERDAYAAN LEMBAGA KEMASYARAKATAN, LEMBAGA ADAT DAN MASYARAKAT HUKUM ADAT","kegiatan":[
        {"kode":"2.13.05.2.01","nama":"Pemberdayaan Lembaga Kemasyarakatan yang Bergerak di Bidang Pemberdayaan Desa dan Lembaga Adat Tingkat Daerah Kabupaten/Kota serta Pemberdayaan Masyarakat Hukum Adat yang Masyarakat Pelakunya Hukum Adat yang Sama dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.13.05.2.01.0001","nama":"Identifikasi dan Inventarisasi Masyarakat Hukum Adat"},{"kode":"2.13.05.2.01.0002","nama":"Fasilitasi Penataan, Pemberdayaan dan Pendayagunaan Kelembagaan Lembaga Kemasyarakatan Desa/Kelurahan (RT, RW, PKK, Posyandu, LPM, dan Karang Taruna), Lembaga Adat Desa/Kelurahan dan Masyarakat Hukum Adat"},{"kode":"2.13.05.2.01.0003","nama":"Peningkatan Kapasitas Kelembagaan Lembaga Kemasyarakatan Desa/Kelurahan (RT, RW, PKK, Posyandu, LPM, dan Karang Taruna), Lembaga Adat Desa/Kelurahan dan Masyarakat Hukum Adat"},{"kode":"2.13.05.2.01.0009","nama":"Fasilitasi Tim Penggerak PKK dalam Penyelenggaraan Gerakan Pemberdayaan Masyarakat dan Kesejahteraan Keluarga"}
        ]},
      ]},
      {"kode":"2.13.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.13.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.13.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.13.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.13.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.13.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.13.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"2.13.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.13.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.13.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.13.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"2.13.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.13.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.13.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.13.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.13.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.13.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.13.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.13.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"2.13.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"2.13.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.13.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.13.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.13.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.13.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.13.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Pengendalian Penduduk dan Keluarga Berencana": {
    "program": [
      {"kode":"2.14.02","nama":"PROGRAM PENGENDALIAN PENDUDUK","kegiatan":[
        {"kode":"2.14.02.2.01","nama":"Pemaduan dan Sinkronisasi Kebijakan Pemerintah Daerah Provinsi dengan Pemerintah Daerah Kabupaten/Kota dalam rangka Pengendalian Kuantitas Penduduk","sub":[
          {"kode":"2.14.02.2.01.0016","nama":"Implementasi Pendidikan Kependudukan Jalur Informal di Kelompok Kegiatan Masyarakat Binaan"},{"kode":"2.14.02.2.01.0017","nama":"Pelaksanaan Sarasehan Hasil Pemutakhiran Data Keluarga"},{"kode":"2.14.02.2.01.0023","nama":"Pelaksanaan Rapat Pengendalian Program Bangga Kencana"},{"kode":"2.14.02.2.01.0025","nama":"Penyusunan Grand Design Pembangunan Kependudukan (GDPK) Tingkat Kabupaten/Kota"},{"kode":"2.14.02.2.01.0027","nama":"Advokasi, Sosialisasi dan Fasilitasi Pelaksanaan Pendidikan Kependudukan Jalur Formal di Satuan Pendidikan Jenjang SD/MI dan SLTP/MTS, serta Jalur Nonformal dan Informal"},{"kode":"2.14.02.2.01.0028","nama":"Advokasi tentang Pemanfaatan Kajian Dampak Kependudukan Beserta Model Solusi Strategis Sebagai Peringatan Dini Dampak Kependudukan kepada Pemangku Kepentingan"},{"kode":"2.14.02.2.01.0029","nama":"Sinergitas Kebijakan Pembangunan Berwawasan Kependudukan Daerah Kabupaten/Kota"},{"kode":"2.14.02.2.01.0030","nama":"Sosialisasi tentang Pemanfaatan Kajian Dampak Kependudukan Beserta Model Solusi Strategis Sebagai Peringatan Dini Dampak Kependudukan kepada Pemangku Kepentingan"},{"kode":"2.14.02.2.01.0032","nama":"Pelaksanaan Survei/Pendataan Indeks Kepedulian Terhadap Isu Kependudukan (IKIK)"},{"kode":"2.14.02.2.01.0033","nama":"Penyediaan dan Pengembangan Materi Pendidikan Kependudukan Jalur Pendidikan Nonformal dan informal Sesuai Isu Lokal Kabupaten/Kota"},{"kode":"2.14.02.2.01.0034","nama":"Sosialisasi Pembangunan Berwawasan Kependudukan (PBK) dan alat ukurnya Indeks Pembangunan Berwawasan Kependudukan (IPBK) serta pemanfaatan IPBK dalam penyusunan kebijakan dan perencanaan pembangunan daerah"}
        ]},
        {"kode":"2.14.02.2.02","nama":"Pemetaan Perkiraan Pengendalian Penduduk Cakupan Daerah Kabupaten/Kota","sub":[
          {"kode":"2.14.02.2.02.0009","nama":"Pembinaan dan Pengawasan Penyelenggaraan Sistem Informasi Keluarga"},{"kode":"2.14.02.2.02.0010","nama":"Pemanfaatan Data Hasil Pemutakhiran Data Keluarga"},{"kode":"2.14.02.2.02.0011","nama":"Penyediaan Data dan Informasi Keluarga"},{"kode":"2.14.02.2.02.0012","nama":"Pencatatan dan Pengumpulan Data Keluarga"},{"kode":"2.14.02.2.02.0013","nama":"Pengolahan dan Pelaporan Data Pengendalian Lapangan dan Pelayanan KB"},{"kode":"2.14.02.2.02.0016","nama":"Pelaksanaan Sistem Peringatan Dini Pengendalian Penduduk di tingkat kabupaten/kota"},{"kode":"2.14.02.2.02.0018","nama":"Pembinaan dan Pengawasan Pencatatan dan Pelaporan Program Bangga Kencana"},{"kode":"2.14.02.2.02.0022","nama":"Penyusunan Kajian Dampak Kependudukan"},{"kode":"2.14.02.2.02.0023","nama":"Penyediaan dan Pengolahan Data Kependudukan, Keluarga Berencana dan Pembangunan Keluarga (Bangga Kencana) melalui Sistem Informasi Keluarga"},{"kode":"2.14.02.2.02.0024","nama":"Pengembangan Model Solusi Strategis Pengendalian Dampak Kependudukan"},{"kode":"2.14.02.2.02.0025","nama":"Perumusan Parameter pengendalian penduduk dan KB"},{"kode":"2.14.02.2.02.0026","nama":"Pembentukan dan operasionalisasi  Rumah Data Kependudukan di Kampung KB  Untuk Memperkuat Integrasi Program Bangga Kencana di Sektor Lain"},{"kode":"2.14.02.2.02.0027","nama":"Penyusunan Profil program Pembangunan Keluarga, Kependudukan, dan Keluarga Berencana (Bangga Kencana)"},{"kode":"2.14.02.2.02.0028","nama":"Pemetaan Program Pembangunan Keluarga, Kependudukan, dan Keluarga Berencana (Bangga Kencana)"}
        ]},
      ]},
      {"kode":"2.14.03","nama":"PROGRAM PEMBINAAN KELUARGA BERENCANA (KB)","kegiatan":[
        {"kode":"2.14.03.2.01","nama":"Pelaksanaan Advokasi, Komunikasi, Informasi dan Edukasi (KIE) Pengendalian Penduduk dan KB Sesuai Kearifan Budaya Lokal","sub":[
          {"kode":"2.14.03.2.01.0008","nama":"Pengendalian Program KKBPK"},{"kode":"2.14.03.2.01.0009","nama":"Penyediaan dan Distribusi Sarana KIE Program Bangga Kencana"},{"kode":"2.14.03.2.01.0010","nama":"Pengelolaan Operasional dan Sarana di Balai Penyuluhan Bangga Kencana"},{"kode":"2.14.03.2.01.0011","nama":"Pelaksanaan Mekanisme Operasional Program Bangga Kencana melalui Rapat Koordinasi Kecamatan (Rakorcam), Rapat Koordinasi Desa (Rakordes), dan Mini Lokakarya (Minilok)"},{"kode":"2.14.03.2.01.0012","nama":"Promosi dan KIE Program Bangga Kencana Melalui Media Massa Cetak dan Elektronik serta Media Luar Ruang"},{"kode":"2.14.03.2.01.0013","nama":"Komunikasi, Informasi dan Edukasi (KIE) ProgramBangga Kencana sesuai Kearifan Budaya Lokal"},{"kode":"2.14.03.2.01.0014","nama":"Advokasi Program Bangga kencana oleh pokja advokasi kepada Stakeholders dan Mitra Kerja"}
        ]},
        {"kode":"2.14.03.2.02","nama":"Pendayagunaan Tenaga Penyuluh KB/Petugas Lapangan KB (PKB/PLKB)","sub":[
          {"kode":"2.14.03.2.02.0002","nama":"Penyediaan Sarana Pendukung Operasional PKB/PLKB"},{"kode":"2.14.03.2.02.0004","nama":"Penggerakan Kader Institusi Masyarakat Pedesaan (IMP)"},{"kode":"2.14.03.2.02.0005","nama":"Pembinaan IMP dan Program Bangga Kencana  di Lini Lapangan oleh PKB/PLKB"},{"kode":"2.14.03.2.02.0007","nama":"Fasilitasi Pelaksanaan Penyuluhan, Penggerakan, Pelayanan dan Pengembangan Program Bangga Kencana untuk Petugas Keluarga Berencana/Penyuluh Lapangan Keluarga Berencana (PKB/PLKB)"}
        ]},
        {"kode":"2.14.03.2.03","nama":"Pengendalian dan Pendistribusian Kebutuhan Alat dan Obat Kontrasepsi serta Pelaksanaan Pelayanan KB di Daerah Kabupaten/Kota","sub":[
          {"kode":"2.14.03.2.03.0001","nama":"Pengendalian Pendistribusian Alat dan Obat Kontrasepsi dan Sarana Penunjang Pelayanan KB ke Fasilitas Kesehatan Termasuk Jaringan dan Jejaringnya"},{"kode":"2.14.03.2.03.0003","nama":"Peningkatan Kesertaan Penggunaan Metode Kontrasepsi Jangka Panjang (MKJP)"},{"kode":"2.14.03.2.03.0004","nama":"Penyediaan Dukungan Ayoman Komplikasi Berat dan Kegagalan Penggunaan MKJP"},{"kode":"2.14.03.2.03.0005","nama":"Penyusunan Rencana Kebutuhan Alat dan Obat Kontrasepsi (Alokon) dan Sarana Penunjang Pelayanan KB"},{"kode":"2.14.03.2.03.0006","nama":"Penyediaan Sarana Penunjang Pelayanan KB"},{"kode":"2.14.03.2.03.0007","nama":"Pembinaan Pasca Pelayanan bagi Peserta KB"},{"kode":"2.14.03.2.03.0008","nama":"Pembinaan Pelayanan Keluarga Berencana dan Kesehatan Reproduksi di Fasilitas Kesehatan Termasuk Jaringan dan Jejaringnya"},{"kode":"2.14.03.2.03.0010","nama":"Peningkatan Kompetensi Tenaga Pelayanan Keluarga Berencana dan Kesehatan Reproduksi"},{"kode":"2.14.03.2.03.0011","nama":"Dukungan Operasional Pelayanan KB Bergerak"},{"kode":"2.14.03.2.03.0013","nama":"Peningkatan Kesertaan KB Pria"},{"kode":"2.14.03.2.03.0015","nama":"Peningkatan Kompetensi Pengelola dan Petugas Logistik Alat dan Obat Kontrasepsi serta Sarana Penunjang Pelayanan KB"},{"kode":"2.14.03.2.03.0016","nama":"Promosi dan Konseling KB Pasca Persalinan"},{"kode":"2.14.03.2.03.0017","nama":"Fasilitasi dan Pembinaan Pendampingan Ibu Hamil dan Ibu Pasca Persalinan"}
        ]},
        {"kode":"2.14.03.2.04","nama":"Pemberdayaan dan Peningkatan Peran Serta Organisasi Kemasyarakatan Tingkat Daerah Kabupaten/Kota dalam Pelaksanaan Pelayanan dan Pembinaan Kesertaan Ber-KB","sub":[
          {"kode":"2.14.03.2.04.0005","nama":"Fasilitasi Pengelolaan Dapur Sehat Atasi Stunting (DASHAT) di Kampung Keluarga Berkualitas"},{"kode":"2.14.03.2.04.0006","nama":"Pelaksanaan dan Pengelolaan Program Bangga Kencana di Kampung Keluarga Berkualitas"},{"kode":"2.14.03.2.04.0007","nama":"Integrasi Pembangunan Lintas Sektor di Kampung KB"}
        ]},
      ]},
      {"kode":"2.14.04","nama":"PROGRAM PEMBERDAYAAN DAN PENINGKATAN KELUARGA SEJAHTERA (KS)","kegiatan":[
        {"kode":"2.14.04.2.01","nama":"Pelaksanaan Pembangunan Keluarga Melalui Pembinaan Ketahanan dan Kesejahteraan Keluarga","sub":[
          {"kode":"2.14.04.2.01.0014","nama":"Penumbuhan dan Peningkatan Kesadaran Keluarga dalam Keterlibatan Perencanaan Kehidupan Menuju Keluarga Berkualitas"},{"kode":"2.14.04.2.01.0015","nama":"Pembentukan dan operasional Sekolah Lansia di Kelompok BKL"},{"kode":"2.14.04.2.01.0016","nama":"Pengelolaan Ketahanan Keluarga Melalui Pusat Pelayanan Keluarga Sejahtera (PPKS)"},{"kode":"2.14.04.2.01.0017","nama":"Promosi dan Sosialisasi Kelompok Kegiatan Ketahanan dan Kesejahteraan Keluarga (BKB, BKR, BKL, PPKS, PIK-R dan Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA))"},{"kode":"2.14.04.2.01.0018","nama":"Pengadaan Sarana Kelompok Kegiatan Ketahanan dan Kesejahteraan Keluarga (BKB, BKR, BKL, PPKS, PIK-R dan Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA)"},{"kode":"2.14.04.2.01.0019","nama":"Orientasi/Pelatihan Teknis Pelaksana/Kader Ketahanan dan Kesejahteraan Keluarga (BKB, BKR, BKL, PPKS, PIK-R dan Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA)"},{"kode":"2.14.04.2.01.0020","nama":"Advokasi dan Promosi iBangga (Indeks Pembangunan Keluarga)"},{"kode":"2.14.04.2.01.0021","nama":"Orientasi dan Pelatihan Teknis Pengelola Ketahanan dan Kesejahteraan Keluarga (BKB, BKR, BKL, PPKS, PIK-R dan Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA)"},{"kode":"2.14.04.2.01.0023","nama":"Penyerasian Kebijakan dalam Pelaksanaan Program yang Mendukung Tercapainya iBangga"},{"kode":"2.14.04.2.01.0024","nama":"Penyediaan Biaya Operasional bagi Pengelola dan Pelaksana (Kader) Ketahanan dan Kesejaheraan Keluarga (BKB, BKR, BKL, PPKS, PIK-R dan Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA)"},{"kode":"2.14.04.2.01.0025","nama":"Pelaksanaan Koordinasi Evaluasi Pencapaian iBangga (Indeks Pembangunan Keluarga)"},{"kode":"2.14.04.2.01.0026","nama":"Penyediaan Biaya Operasional bagi Kelompok Kegiatan Ketahanan dan Kesejahteraan Keluarga (BKB, BKR, BKL, PPKS, PIK-R dan Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA)"},{"kode":"2.14.04.2.01.0027","nama":"Penyediaan dan Pengembangan Materi iBangga (Indeks Pembangunan Keluarga)"},{"kode":"2.14.04.2.01.0028","nama":"Pembentukan Kelompok Ketahanan dan Kesejahteraan Keluarga (Bina Keluarga Balita (BKB), Bina Keluarga Remaja (BKR), Pusat Informasi dan Konseling Remaja (PIK-R) Bina Keluarga Lansia (BKL), Usaha Peningkatan Pendapatan Keluarga Akseptor (UPPKA) dan Pemberdayaan Ekonomi Keluarga)"},{"kode":"2.14.04.2.01.0029","nama":"Penyusunan Strategi Peningkatan Capaian Indeks Pembangunan Keluarga (iBangga)"}
        ]},
        {"kode":"2.14.04.2.02","nama":"Pelaksanaan dan Peningkatan Peran Serta Organisasi Kemasyarakatan Tingkat Daerah Kabupaten/ Kota dalam Pembangunan Keluarga Melalui Pembinaan Ketahanan dan Kesejahteraan Keluarga","sub":[
          {"kode":"2.14.04.2.02.0005","nama":"Pemantauan  Data dan Informasi Keluarga Berisiko Stunting (Termasuk remaja Calon Pengantin/Calon PUS, Ibu Hamil, Pasca salin/kelahiran, Baduta/Balita)"},{"kode":"2.14.04.2.02.0006","nama":"Pendampingan Keluarga Berisiko Stunting (Termasuk remaja Calon Pengantin/Calon PUS, Ibu Hamil, Pasca salin/kelahiran, Baduta/Balita)"},{"kode":"2.14.04.2.02.0007","nama":"Partisipasi Mitra Kerja dan Organisasi Kemasyarakatan dalam Penggerakan Operasional Pembinaan Program Pembangunan Keluarga"},{"kode":"2.14.04.2.02.0008","nama":"Promosi dan Sosialisasi Program Pembangunan Keluarga"}
        ]},
      ]},
      {"kode":"2.14.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.14.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.14.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.14.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.14.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.14.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.14.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.14.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.14.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"2.14.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.14.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.14.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.14.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"}
        ]},
        {"kode":"2.14.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.14.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"2.14.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.14.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.14.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.14.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.14.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.14.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.14.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.14.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"2.14.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"2.14.01.2.07.0010","nama":"Pengadaan Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"2.14.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.14.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.14.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"2.14.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"}
        ]},
        {"kode":"2.14.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.14.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.14.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Perhubungan": {
    "program": [
      {"kode":"2.15.02","nama":"PROGRAM PENYELENGGARAAN LALU LINTAS DAN ANGKUTAN JALAN (LLAJ)","kegiatan":[
        {"kode":"2.15.02.2.01","nama":"Penetapan Rencana Induk Jaringan LLAJ Kabupaten/Kota","sub":[
          {"kode":"2.15.02.2.01.0001","nama":"Pelaksanaan Penyusunan Rencana Induk Jaringan LLAJ Kabupaten/Kota"}
        ]},
        {"kode":"2.15.02.2.02","nama":"Penyediaan Perlengkapan Jalan di Jalan Kabupaten/Kota","sub":[
          {"kode":"2.15.02.2.02.0001","nama":"Pembangunan Prasarana Jalan di Jalan Kabupaten/Kota"},{"kode":"2.15.02.2.02.0004","nama":"Rehabilitasi dan Pemeliharaan Perlengkapan Jalan"}
        ]},
        {"kode":"2.15.02.2.03","nama":"Pengelolaan Terminal Penumpang Tipe C","sub":[
          {"kode":"2.15.02.2.03.0006","nama":"Pengawasan Operasional Terminal Penumpang Tipe C"},{"kode":"2.15.02.2.03.0010","nama":"Peningkatan Kapasitas Kompetensi SDM Pengelola Terminal Penumpang Tipe C"},{"kode":"2.15.02.2.03.0011","nama":"Rehabilitasi dan Pemeliharaan Terminal Tipe C (Fasilitas Utama dan Penunjang)"}
        ]},
        {"kode":"2.15.02.2.05","nama":"Pengujian Berkala Kendaraan Bermotor","sub":[
          {"kode":"2.15.02.2.05.0002","nama":"Peningkatan Kapasitas Sumber Daya Manusia Pengujian Berkala Kendaraan Bermotor"},{"kode":"2.15.02.2.05.0004","nama":"Penyediaan Bukti Lulus Uji Pengujian Berkala Kendaraan Bermotor"},{"kode":"2.15.02.2.05.0007","nama":"Pemeliharaan Sarana dan Prasarana Pengujian Berkala Kendaraan Bermotor"},{"kode":"2.15.02.2.05.0008","nama":"Koordinasi Penyelenggaraan Pengujian Berkala Kendaraan Bermotor"}
        ]},
        {"kode":"2.15.02.2.06","nama":"Pelaksanaan Manajemen dan Rekayasa Lalu Lintas untuk Jaringan Jalan Kabupaten/Kota","sub":[
          {"kode":"2.15.02.2.06.0015","nama":"Forum Lalu Lintas dan Angkutan Jalan untuk Jaringan Jalan Kabupaten/Kota"},{"kode":"2.15.02.2.06.0016","nama":"Pengadaan dan Pemasangan Perlengkapan Jalan dalam rangka Manajemen dan Rekayasa Lalu Lintas"}
        ]},
        {"kode":"2.15.02.2.07","nama":"Persetujuan Hasil Analisis Dampak Lalu Lintas (Andalalin) untuk Jalan Kabupaten/Kota","sub":[
          {"kode":"2.15.02.2.07.0006","nama":"Pengawasan Pelaksanaan Rekomendasi Persetujuan Teknis Andalalin"}
        ]},
        {"kode":"2.15.02.2.08","nama":"Audit dan Inspeksi Keselamatan LLAJ di Jalan","sub":[
          {"kode":"2.15.02.2.08.0004","nama":"Pelaksanaan Inspeksi, Audit dan Pemantauan Pemenuhan Persyaratan Penyelenggaraan Kompetensi Pengemudi Kendaraan Bermotor Kabupaten/Kota"},{"kode":"2.15.02.2.08.0006","nama":"Pelaksanaan Inspeksi Keselamatan Angkutan pada Terminal Tipe C"},{"kode":"2.15.02.2.08.0007","nama":"Pelaksanaan Inspeksi, Audit dan Pemantauan Sistem Manajemen Keselamatan Perusahaan Angkutan Umum"},{"kode":"2.15.02.2.08.0008","nama":"Peningkatan Kapasitas Auditor dan Inspektor Lalu Lintas dan Angkutan Jalan"}
        ]},
        {"kode":"2.15.02.2.09","nama":"Penyediaan Angkutan Umum untuk Jasa Angkutan Orang dan/atau Barang Antar Kota dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"2.15.02.2.09.0002","nama":"Pengendalian dan Pengawasan Ketersediaan Angkutan Umum untuk Jasa Angkutan Orang dan/atau Barang Antar Kota dalam 1 (Satu) Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.15.03","nama":"PROGRAM PENGELOLAAN PELAYARAN","kegiatan":[
        {"kode":"2.15.03.2.01","nama":"Penerbitan Izin Usaha Angkutan Laut bagi Badan Usaha yang Berdomisili dalam Daerah Kabupaten/Kota dan Beroperasi pada Lintas Pelabuhan di Daerah Kabupaten/Kota","sub":[
          {"kode":"2.15.03.2.01.0002","nama":"Koordinasi dan Sinkronisasi Pengawasan Pelaksanaan Izin Usaha Angkutan Laut Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.15.03.2.07","nama":"Penetapan Lintas Penyeberangan dan Persetujuan Pengoperasian untuk Kapal yang Melayani Penyeberangan dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.15.03.2.07.0004","nama":"Pengendalian dan Pengawasan Jaringan Trayek Sungai, Danau dan Penyeberangan dan Persetujuan Pengoperasian untuk Angkutan Sungai, Danau dan Penyeberangan dalam Daerah Kabupaten/Kota"}
        ]},
        {"kode":"2.15.03.2.08","nama":"Penerbitan Izin Usaha Jasa terkait dengan Perawatan dan Perbaikan Kapal","sub":[
          {"kode":"2.15.03.2.08.0002","nama":"Koordinasi dan Sinkronisasi Pengawasan Pelaksanaan Izin Usaha Jasa terkait dengan Perawatan dan Perbaikan Kapal"}
        ]},
        {"kode":"2.15.03.2.12","nama":"Pembangunan, Penerbitan Izin Pembangunan dan Pengoperasian Pelabuhan Pengumpan Lokal","sub":[
          {"kode":"2.15.03.2.12.0003","nama":"Pengoperasian dan Pemeliharaan Pelabuhan Pengumpan Lokal"},{"kode":"2.15.03.2.12.0004","nama":"Pengawasan Pengoperasian Pelabuhan Pengumpan Lokal"}
        ]},
        {"kode":"2.15.03.2.13","nama":"Pembangunan dan Penerbitan Izin Pembangunan dan Pengoperasian Pelabuhan Sungai dan Danau","sub":[
          {"kode":"2.15.03.2.13.0006","nama":"Pembangunan Dermaga Sungai dan Danau"}
        ]},
      ]},
      {"kode":"2.15.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.15.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.15.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.15.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.15.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.15.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.15.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.15.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.15.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"2.15.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.15.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.15.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"2.15.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
        {"kode":"2.15.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.15.01.2.05.0002","nama":"Pengadaan Pakaian Dinas beserta Atribut Kelengkapannya"}
        ]},
        {"kode":"2.15.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.15.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.15.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.15.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.15.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.15.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"2.15.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.15.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.15.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.15.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"2.15.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"2.15.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.15.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.15.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.15.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.15.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"2.15.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Komunikasi dan Informatika": {
    "program": [
      {"kode":"2.16.02","nama":"PROGRAM PENGELOLAAN INFORMASI DAN KOMUNIKASI PUBLIK","kegiatan":[
        {"kode":"2.16.02.2.01","nama":"Pengelolaan Informasi dan Komunikasi Publik Pemerintah Daerah Kabupaten/Kota","sub":[
          {"kode":"2.16.02.2.01.0014","nama":"Relasi Media"},{"kode":"2.16.02.2.01.0020","nama":"Diseminasi Informasi"},{"kode":"2.16.02.2.01.0022","nama":"Penyusunan Strategi Komunikasi Publik"},{"kode":"2.16.02.2.01.0023","nama":"Penyusunan Konten"}
        ]},
      ]},
      {"kode":"2.16.03","nama":"PROGRAM PENGELOLAAN APLIKASI INFORMATIKA","kegiatan":[
        {"kode":"2.16.03.2.02","nama":"Pengelolaan E-government di Lingkup Pemerintah Daerah Kabupaten/Kota","sub":[
          {"kode":"2.16.03.2.02.0013","nama":"Koordinasi Pemanfaatan Pusat Data Nasional"},{"kode":"2.16.03.2.02.0019","nama":"Koordinasi pelaksanaan Manajemen SPBE"},{"kode":"2.16.03.2.02.0024","nama":"Penyelenggaraan Jaringan Intra Pemerintah Daerah Kab/Kota"},{"kode":"2.16.03.2.02.0032","nama":"Koordinasi pembangunan dan/atau pengembangan Aplikasi Khusus yang sesuai dengan arsitektur dan peta rencana SPBE pemerintah daerah, serta  pemanfaatan Aplikasi Umum SPBE"},{"kode":"2.16.03.2.02.0036","nama":"Penyediaan Akses Internet"},{"kode":"2.16.03.2.02.0038","nama":"Koordinasi dan Fasilitasi Penyelenggaraan Kabupaten atau Kota Cerdas"}
        ]},
      ]},
      {"kode":"2.16.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.16.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.16.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.16.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"}
        ]},
        {"kode":"2.16.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.16.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.16.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.16.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"}
        ]},
        {"kode":"2.16.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.16.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.16.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.16.01.2.05.0009","nama":"Pendidikan dan Pelatihan Pegawai Berdasarkan Tugas dan Fungsi"}
        ]},
        {"kode":"2.16.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.16.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"2.16.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.16.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.16.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.16.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.16.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.16.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"2.16.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"2.16.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.16.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.16.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"2.16.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.16.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.16.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.16.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.16.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.16.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
      {"kode":"2.20.02","nama":"PROGRAM PENYELENGGARAAN STATISTIK SEKTORAL","kegiatan":[
        {"kode":"2.20.02.2.01","nama":"Penyelenggaraan Statistik Sektoral di Lingkup Daerah Kabupaten/Kota","sub":[
          {"kode":"2.20.02.2.01.0020","nama":"Pengingkatan Kapasitas Kelembagaan Statistik Sektoral"},{"kode":"2.20.02.2.01.0022","nama":"Koordinasi dan Kolaborasi Dalam Penyelenggaraan Statistik Sektoral"}
        ]},
      ]},
      {"kode":"2.21.02","nama":"PROGRAM PENYELENGGARAAN PERSANDIAN UNTUK PENGAMANAN INFORMASI","kegiatan":[
        {"kode":"2.21.02.2.01","nama":"Penyelenggaraan Persandian untuk Pengamanan Informasi Pemerintah Daerah Kabupaten/Kota","sub":[
          {"kode":"2.21.02.2.01.0005","nama":"Pelaksanaan Keamanan Informasi Pemerintahan Daerah Berbasis Elektronik dan Non Elektronik"},{"kode":"2.21.02.2.01.0006","nama":"Pengelolaan Sumber Daya Keamanan Informasi dan Persandian Pemerintah Daerah berdasarkan Analisis Kebutuhan"}
        ]},
        {"kode":"2.21.02.2.02","nama":"Penetapan Pola Hubungan Komunikasi Sandi Antar Perangkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.21.02.2.02.0002","nama":"Operasionalisasi Layanan Keamanan Informasi dan Persandian Pemerintah Daerah"}
        ]},
      ]},
    ]
  },
  "Dinas Penanaman Modal dan Pelayanan Terpadu Satu Pintu": {
    "program": [
      {"kode":"2.18.02","nama":"PROGRAM PENGEMBANGAN IKLIM PENANAMAN MODAL","kegiatan":[
        {"kode":"2.18.02.2.01","nama":"Penetapan Pemberian Fasilitas/Insentif Dibidang Penanaman Modal yang Menjadi Kewenangan Daerah Kabupaten/Kota","sub":[
          {"kode":"2.18.02.2.01.0001","nama":"Penetapan Kebijakan Daerah Mengenai Pemberian Fasilitas/Insentif dan Kemudahan Penanaman Modal"},{"kode":"2.18.02.2.01.0003","nama":"Fasilitasi Kemitraan yang dilakukan oleh Pemerintah Kabupaten/Kota"}
        ]},
        {"kode":"2.18.02.2.02","nama":"Pembuatan Peta Potensi Investasi Kabupaten/Kota","sub":[
          {"kode":"2.18.02.2.02.0001","nama":"Penyusunan Rencana Umum Penanaman Modal Daerah Kabupaten/Kota"},{"kode":"2.18.02.2.02.0004","nama":"Penyusunan Peta Potensi Investasi Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.18.03","nama":"PROGRAM PROMOSI PENANAMAN MODAL","kegiatan":[
        {"kode":"2.18.03.2.01","nama":"Penyelenggaraan Promosi Penanaman Modal yang Menjadi Kewenangan Daerah Kabupaten/Kota","sub":[
          {"kode":"2.18.03.2.01.0002","nama":"Pelaksanaan Kegiatan Promosi Penanaman Modal Daerah Kabupaten/Kota"},{"kode":"2.18.03.2.01.0003","nama":"Penyusunan Strategi Promosi Penanaman Modal Kewenangan Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.18.04","nama":"PROGRAM PELAYANAN PENANAMAN MODAL","kegiatan":[
        {"kode":"2.18.04.2.01","nama":"Pelayanan Perizinan dan Non Perizinan Secara Terpadu Satu Pintu dibidang Penanaman Modal yang Menjadi Kewenangan Daerah Kabupaten/ Kota","sub":[
          {"kode":"2.18.04.2.01.0005","nama":"Koordinasi dan Sinkronisasi Penetapan Pemberian Fasilitas/Insentif Daerah"},{"kode":"2.18.04.2.01.0006","nama":"Penyediaan Pelayanan Perizinan Berusaha melalui Sistem Perizinan Berusaha Berbasis Risiko Terintegrasi secara Elektronik"},{"kode":"2.18.04.2.01.0007","nama":"Penyediaan dan pengelolaan Layanan konsultasi perizinan berusaha berbasis risiko"},{"kode":"2.18.04.2.01.0008","nama":"Pemantauan, analisis, evaluasi, dan pelaporan di bidang perizinan berusaha berbasis risiko"}
        ]},
      ]},
      {"kode":"2.18.05","nama":"PROGRAM PENGENDALIAN PELAKSANAAN PENANAMAN MODAL","kegiatan":[
        {"kode":"2.18.05.2.01","nama":"Pengendalian Pelaksanaan Penanaman Modal yang Menjadi Kewenangan Daerah Kabupaten/Kota","sub":[
          {"kode":"2.18.05.2.01.0004","nama":"Penyelesaian Permasalahan dan Hambatan yang dihadapi Pelaku Usaha dalam merealisasikan Kegiatan Usahanya"},{"kode":"2.18.05.2.01.0005","nama":"Bimbingan Teknis kepada Pelaku Usaha"},{"kode":"2.18.05.2.01.0006","nama":"Pengawasan Penanaman Modal"}
        ]},
      ]},
      {"kode":"2.18.06","nama":"PROGRAM PENGELOLAAN DATA DAN SISTEM INFORMASI PENANAMAN MODAL","kegiatan":[
        {"kode":"2.18.06.2.01","nama":"Pengelolaan Data dan Informasi Perizinan dan Non Perizinan yang Terintegrasi pada Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.18.06.2.01.0002","nama":"Pengolahan, Penyajian dan Pemanfaatan Data dan Informasi Perizinan Berbasis Sistem Pelayanan Perizinan Berusaha Terintegrasi secara Elektronik"}
        ]},
      ]},
      {"kode":"2.18.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.18.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.18.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.18.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.18.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.18.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.18.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.18.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.18.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"2.18.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.18.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.18.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.18.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"2.18.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.18.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.18.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.18.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"2.18.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.18.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"2.18.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.18.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"2.18.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.18.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.18.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.18.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.18.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"2.18.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"2.18.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"2.18.01.2.09.0010","nama":"Pemeliharaan/Rehabilitasi Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"},{"kode":"2.18.01.2.09.0011","nama":"Pemeliharaan/Rehabilitasi Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Kearsipan dan Perpustakaan": {
    "program": [
      {"kode":"2.23.02","nama":"PROGRAM PEMBINAAN PERPUSTAKAAN","kegiatan":[
        {"kode":"2.23.02.2.01","nama":"Pengelolaan Perpustakaan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.23.02.2.01.0011","nama":"Pengembangan Perpustakaan di Tingkat Daerah Kabupaten/Kota"},{"kode":"2.23.02.2.01.0016","nama":"Peningkatan Kapasitas Tenaga Perpustakaan dan Pustakawan Tingkat Daerah Kabupaten/Kota"},{"kode":"2.23.02.2.01.0017","nama":"Penyusunan Data dan Informasi Perpustakaan"},{"kode":"2.23.02.2.01.0018","nama":"Pengelolaan dan Pengembangan Bahan Perpustakaan"},{"kode":"2.23.02.2.01.0020","nama":"Pengembangan dan Pemeliharaan Layanan Perpustakaan Elektronik"}
        ]},
        {"kode":"2.23.02.2.02","nama":"Pembudayaan Gemar Membaca Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"2.23.02.2.02.0006","nama":"Pemilihan Duta Baca/Bunda Baca/Bunda Literasi Tingkat  Daerah Kabupaten/Kota"},{"kode":"2.23.02.2.02.0007","nama":"Pengembangan Literasi Berbasis Inklusi Sosial"},{"kode":"2.23.02.2.02.0009","nama":"Pemberian Penghargaan Gerakan Budaya Gemar Membaca"},{"kode":"2.23.02.2.02.0010","nama":"Sosialisasi Budaya Baca dan Literasi pada Satuan Pendidikan Dasar dan Masyarakat"}
        ]},
      ]},
      {"kode":"2.24.02","nama":"PROGRAM PENGELOLAAN ARSIP","kegiatan":[
        {"kode":"2.24.02.2.01","nama":"Pengelolaan Arsip Dinamis Daerah Kabupaten/Kota","sub":[
          {"kode":"2.24.02.2.01.0001","nama":"Penciptaan dan Penggunaan Arsip Dinamis"},{"kode":"2.24.02.2.01.0002","nama":"Pemeliharaan dan Penyusutan Arsip Dinamis"},{"kode":"2.24.02.2.01.0003","nama":"Pengawasan Arsip Dinamis Kewenangan Kabupaten/Kota"}
        ]},
        {"kode":"2.24.02.2.03","nama":"Pengelolaan Simpul Jaringan Informasi Kearsipan Nasional Tingkat Kabupaten/Kota","sub":[
          {"kode":"2.24.02.2.03.0001","nama":"Penyediaan Informasi, Akses dan Layanan Kearsipan Tingkat Daerah Kabupaten/Kota Melalui JIKN"},{"kode":"2.24.02.2.03.0002","nama":"Pemberdayaan Kapasitas Unit Kearsipan dan Lembaga Kearsipan Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"2.24.03","nama":"PROGRAM PERLINDUNGAN DAN PENYELAMATAN ARSIP","kegiatan":[
        {"kode":"2.24.03.2.01","nama":"Pemusnahan Arsip Dilingkungan Pemerintah Daerah Kabupaten/Kota yang Memiliki Retensi di Bawah 10 (Sepuluh) Tahun","sub":[
          {"kode":"2.24.03.2.01.0003","nama":"Pelaksanaan Pemusnahan Arsip yang Memiliki Retensi di Bawah 10 Tahun"},{"kode":"2.24.03.2.01.0004","nama":"Penilaian, Penetapan dan Pelaksanaan Pemusnahan Arsip yang Memiliki Retensi di Bawah 10 (Sepuluh) Tahun"}
        ]},
        {"kode":"2.24.03.2.03","nama":"Penyelamatan Arsip Perangkat Daerah Kabupaten/Kota yang Digabung dan/atau Dibubarkan, dan Pemekaran Daerah Kecamatan dan Desa/Kelurahan","sub":[
          {"kode":"2.24.03.2.03.0003","nama":"Pendampingan Penyelamatan Arsip bagi Pemekaran Daerah Kecamatan"},{"kode":"2.24.03.2.03.0004","nama":"Pendampingan Penyelamatan Arsip bagi Pemekaran Desa/Kelurahan"}
        ]},
        {"kode":"2.24.03.2.04","nama":"Autentikasi Arsip Statis dan Arsip Hasil Alih Media Kabupaten/Kota","sub":[
          {"kode":"2.24.03.2.04.0002","nama":"Penilaian dan Penetapan Hasil Alih Media Sesuai Persyaratan Penjaminan Keabsahan Arsip"}
        ]},
      ]},
      {"kode":"2.24.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"2.24.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"2.24.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"2.24.01.2.01.0002","nama":"Koordinasi dan Penyusunan Dokumen RKA-SKPD"},{"kode":"2.24.01.2.01.0003","nama":"Koordinasi dan Penyusunan Dokumen Perubahan RKA-SKPD"},{"kode":"2.24.01.2.01.0004","nama":"Koordinasi dan Penyusunan DPA-SKPD"},{"kode":"2.24.01.2.01.0005","nama":"Koordinasi dan Penyusunan Perubahan DPA- SKPD"},{"kode":"2.24.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"2.24.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"2.24.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"2.24.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"2.24.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"2.24.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"},{"kode":"2.24.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"2.24.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"2.24.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"2.24.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"2.24.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"2.24.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"2.24.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"2.24.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"2.24.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"2.24.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"2.24.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"2.24.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"2.24.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"2.24.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"2.24.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"2.24.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"2.24.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"2.24.01.2.07.0011","nama":"Pengadaan Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"2.24.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.24.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"2.24.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"2.24.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"2.24.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"2.24.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Pariwisata, Ekonomi Kreatif dan Kebudayaan": {
    "program": [
      {"kode":"2.22.02","nama":"PROGRAM PENGEMBANGAN KEBUDAYAAN","kegiatan":[
        {"kode":"2.22.02.2.01","nama":"Pengelolaan Kebudayaan yang Masyarakat Pelakunya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.22.02.2.01.0001","nama":"Pelindungan, Pengembangan, Pemanfaatan Objek Pemajuan Kebudayaan"},{"kode":"2.22.02.2.01.0002","nama":"Pembinaan Sumber Daya Manusia, Lembaga, dan Pranata Kebudayaan"},{"kode":"2.22.02.2.01.0003","nama":"Penyusunan, Pemutakhiran, Penetapan Pokok Pikiran Kebudayaan Daerah (PPKD) Kabupaten/Kota"}
        ]},
        {"kode":"2.22.02.2.02","nama":"Pelestarian Kesenian Tradisional yang Masyarakat Pelakunya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.22.02.2.02.0001","nama":"Pelindungan, Pengembangan, Pemanfaatan Objek Pemajuan Tradisi Budaya"},{"kode":"2.22.02.2.02.0002","nama":"Pembinaan Sumber Daya Manusia, Lembaga, dan Pranata Tradisional"},{"kode":"2.22.02.2.02.0003","nama":"Pemberian Penghargaan kepada Pihak yang Berprestasi atau Berkontribusi Luar Biasa Sesuai dengan Prestasi dan Kontribusinya dalam Pemajuan Kebudayaan"}
        ]},
        {"kode":"2.22.02.2.03","nama":"Pembinaan Lembaga Adat yang Penganutnya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.22.02.2.03.0003","nama":"Penyediaan Sarana dan Prasarana Pembinaan Lembaga Adat"}
        ]},
      ]},
      {"kode":"2.22.03","nama":"PROGRAM PENGEMBANGAN KESENIAN TRADISIONAL","kegiatan":[
        {"kode":"2.22.03.2.01","nama":"Pembinaan Kesenian yang Masyarakat Pelakunya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"2.22.03.2.01.0001","nama":"Peningkatan Pendidikan dan Pelatihan Sumber Daya Manusia Kesenian Tradisional"},{"kode":"2.22.03.2.01.0002","nama":"Standardisasi dan Sertifikasi Sumber Daya Manusia Kesenian Tradisional Sesuai dengan Kebutuhan dan Tuntutan"},{"kode":"2.22.03.2.01.0003","nama":"Peningkatan Kapasitas Tata Kelola Lembaga Kesenian Tradisional"}
        ]},
      ]},
      {"kode":"2.22.04","nama":"PROGRAM PEMBINAAN SEJARAH","kegiatan":[
        {"kode":"2.22.04.2.01","nama":"Pembinaan Sejarah Lokal dalam 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"2.22.04.2.01.0003","nama":"Peningkatan Akses Masyarakat Terhadap Data dan Informasi Sejarah"}
        ]},
      ]},
      {"kode":"2.22.05","nama":"PROGRAM PELESTARIAN DAN PENGELOLAAN CAGAR BUDAYA","kegiatan":[
        {"kode":"2.22.05.2.01","nama":"Penetapan Cagar Budaya Peringkat Kabupaten/Kota","sub":[
          {"kode":"2.22.05.2.01.0001","nama":"Pendaftaran Objek Diduga Cagar Budaya"},{"kode":"2.22.05.2.01.0002","nama":"Penetapan Cagar Budaya"}
        ]},
        {"kode":"2.22.05.2.02","nama":"Pengelolaan Cagar Budaya Peringkat Kabupaten/Kota","sub":[
          {"kode":"2.22.05.2.02.0001","nama":"Pelindungan Cagar Budaya"},{"kode":"2.22.05.2.02.0002","nama":"Pengembangan Cagar Budaya"},{"kode":"2.22.05.2.02.0003","nama":"Pemanfaatan Cagar Budaya"}
        ]},
      ]},
      {"kode":"3.26.02","nama":"PROGRAM PENINGKATAN DAYA TARIK DESTINASI PARIWISATA","kegiatan":[
        {"kode":"3.26.02.2.01","nama":"Pengelolaan Daya Tarik Wisata Kabupaten/Kota","sub":[
          {"kode":"3.26.02.2.01.0006","nama":"Penetapan Daya Tarik Wisata Unggulan Kabupaten/Kota"},{"kode":"3.26.02.2.01.0007","nama":"Monitoring dan Evaluasi Pengelolaan Daya Tarik Wisata Kabupaten/Kota"},{"kode":"3.26.02.2.01.0008","nama":"Peningkatan Kapasitas SDM Pengelola Daya Tarik Wisata Unggulan Kabupaten/Kota"},{"kode":"3.26.02.2.01.0009","nama":"Perencanaan dan Perancangan Daya Tarik Wisata Unggulan Kabupaten/Kota"}
        ]},
        {"kode":"3.26.02.2.02","nama":"Pengelolaan Kawasan Strategis Pariwisata Kabupaten/Kota","sub":[
          {"kode":"3.26.02.2.02.0001","nama":"Penetapan Kawasan Strategis Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.02.0002","nama":"Perencanaan Kawasan Strategis Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.02.0004","nama":"Pengadaan/Pemeliharaan/Rehabilitasi Sarana dan Prasarana dalam Pengelolaan Kawasan Wisata Strategis Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.02.0007","nama":"Penerapan Destinasi Pariwisata Berkelanjutan dalam Pengelolaan Kawasan Strategis Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.02.0008","nama":"Peningkatan Kapasitas SDM Pengelola Kawasan Strategis Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.02.0009","nama":"Monitoring dan Evaluasi Pengelolaan Kawasan Strategis Pariwisata Kabupaten/Kota"}
        ]},
        {"kode":"3.26.02.2.03","nama":"Pengelolaan Destinasi Pariwisata Kabupaten/Kota","sub":[
          {"kode":"3.26.02.2.03.0002","nama":"Perencanaan Destinasi Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.03.0003","nama":"Pengembangan Destinasi Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.03.0004","nama":"Pengadaan/Pemeliharaan/Rehabilitasi Sarana dan Prasarana dalam Pengelolaan Destinasi Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.03.0006","nama":"Pemberdayaan Masyarakat dalam Pengelolaan Destinasi Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.03.0007","nama":"Penerapan Destinasi Pariwisata Berkelanjutan dalam Pengelolaan Destinasi Pariwisata Kabupaten/Kota"},{"kode":"3.26.02.2.03.0008","nama":"Penyusunan Rencana Induk Pembangunan Kepariwisataan Daerah Kabupaten/Kota"}
        ]},
        {"kode":"3.26.02.2.04","nama":"Penetapan Tanda Daftar Usaha Pariwisata Daerah Kabupaten/Kota","sub":[
          {"kode":"3.26.02.2.04.0006","nama":"Pengawasan dan Pembinaan Kepatuhan Pelaku Usaha yang telah tersertifikasi CHSE (berdasarkan Permenpar No 13 tahun 2020 dan SNI 9042:2021) dalam melaksanakan Standar CHSE di Kab./Kota"}
        ]},
      ]},
      {"kode":"3.26.03","nama":"PROGRAM PEMASARAN PARIWISATA","kegiatan":[
        {"kode":"3.26.03.2.01","nama":"Pemasaran Pariwisata Dalam dan Luar Negeri Daya Tarik, Destinasi dan Kawasan Strategis Pariwisata Kabupaten/Kota","sub":[
          {"kode":"3.26.03.2.01.0003","nama":"Penyediaan Data dan Penyebaran Informasi Pariwisata Kabupaten/Kota, Baik Dalam dan Luar Negeri"},{"kode":"3.26.03.2.01.0004","nama":"Peningkatan Kerja Sama dan Kemitraan Pariwisata Dalam dan Luar Negeri"},{"kode":"3.26.03.2.01.0006","nama":"Fasilitasi Kegiatan Pemasaran Pariwisata Baik Dalam dan Luar Negeri Pariwisata Kabupaten/Kota"},{"kode":"3.26.03.2.01.0007","nama":"Penguatan Promosi Melalui Media Cetak, Elektronik, dan Media Lainnya Baik Dalam dan Luar Negeri"}
        ]},
      ]},
      {"kode":"3.26.04","nama":"PROGRAM PENGEMBANGAN EKONOMI KREATIF MELALUI PEMANFAATAN DAN PERLINDUNGAN HAK KEKAYAAN INTELEKTUAL","kegiatan":[
        {"kode":"3.26.04.2.02","nama":"Pengembangan Ekosistem Ekonomi Kreatif","sub":[
          {"kode":"3.26.04.2.02.0003","nama":"Fasilitasi Pendanaan dan Pembiayaan"},{"kode":"3.26.04.2.02.0014","nama":"Fasilitasi penguatan Kekayaan Intelektual"},{"kode":"3.26.04.2.02.0017","nama":"Pendukungan Pemasaran Ekonomi Kreatif"},{"kode":"3.26.04.2.02.0019","nama":"Formulasi Kebijakan Pengembangan Ekonomi Kreatif Daerah"},{"kode":"3.26.04.2.02.0020","nama":"Monitoring dan Evaluasi Pengembangan Ekosistem Ekonomi Kreatif"},{"kode":"3.26.04.2.02.0022","nama":"Fasilitasi  Pendaftaran Kekayaan Intelektual"}
        ]},
      ]},
      {"kode":"3.26.05","nama":"PROGRAM PENGEMBANGAN SUMBER DAYA PARIWISATA DAN EKONOMI KREATIF","kegiatan":[
        {"kode":"3.26.05.2.01","nama":"Pelaksanaan Peningkatan Kapasitas Sumber Daya Manusia Pariwisata dan Ekonomi Kreatif Tingkat Dasar","sub":[
          {"kode":"3.26.05.2.01.0006","nama":"Fasilitasi Pengembangan Kompetensi Sumber Daya Manusia Ekonomi Kreatif"},{"kode":"3.26.05.2.01.0008","nama":"Pengembangan Kapasitas SDM Pariwisata Berbasis SKKNI"},{"kode":"3.26.05.2.01.0009","nama":"Pemberdayaan dan Pembinaan Masyarakat untuk Pengembangan Pariwisata"}
        ]},
        {"kode":"3.26.05.2.02","nama":"Pengembangan Kapasitas Pelaku Ekonomi Kreatif","sub":[
          {"kode":"3.26.05.2.02.0007","nama":"Fasilitasi Sertifikasi Kompetensi Profesi  Subsektor Ekonomi Kreatif"}
        ]},
      ]},
      {"kode":"3.26.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"3.26.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"3.26.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"3.26.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"3.26.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"3.26.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"3.26.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"3.26.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"3.26.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"3.26.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"3.26.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"3.26.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"3.26.01.2.04.0005","nama":"Pengolahan Data Retribusi Daerah"}
        ]},
        {"kode":"3.26.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"3.26.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"3.26.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"3.26.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"3.26.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"3.26.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"3.26.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"3.26.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"3.26.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"3.26.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"3.26.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.26.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"3.26.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"3.26.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"3.26.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.26.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"3.26.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Tanaman Pangan, Hortikultura dan Perkebunan": {
    "program": [
      {"kode":"3.27.02","nama":"PROGRAM PENYEDIAAN DAN PENGEMBANGAN SARANA PERTANIAN","kegiatan":[
        {"kode":"3.27.02.2.01","nama":"Pengawasan Penggunaan Sarana Pertanian","sub":[
          {"kode":"3.27.02.2.01.0001","nama":"Pengawasan Penggunaan Sarana Pendukung Pertanian Sesuai dengan Komoditas, Teknologi dan Spesifik Lokasi"},{"kode":"3.27.02.2.01.0002","nama":"Pendampingan Penggunaan Sarana Pendukung Pertanian"}
        ]},
      ]},
      {"kode":"3.27.03","nama":"PROGRAM PENYEDIAAN DAN PENGEMBANGAN PRASARANA PERTANIAN","kegiatan":[
        {"kode":"3.27.03.2.01","nama":"Pengembangan Prasarana Pertanian","sub":[
          {"kode":"3.27.03.2.01.0003","nama":"Koordinasi dan Sinkronisasi Prasarana Pendukung Pertanian Lainnya"},{"kode":"3.27.03.2.01.0015","nama":"Pengelolaan Lahan Pertanian Pangan Berkelanjutan/LP2B, Kawasan Pertanian Pangan Berkelanjutan/KP2B dan Lahan Cadangan Pertanian Pangan Berkelanjutan/LCP2B di Kabupaten/Kota"}
        ]},
        {"kode":"3.27.03.2.02","nama":"Pembangunan Prasarana Pertanian","sub":[
          {"kode":"3.27.03.2.02.0002","nama":"Pembangunan, Rehabilitasi dan Pemeliharaan Embung Pertanian"},{"kode":"3.27.03.2.02.0003","nama":"Pembangunan, Rehabilitasi dan Pemeliharaan Jalan Usaha Tani"},{"kode":"3.27.03.2.02.0004","nama":"Pembangunan, Rehabilitasi dan Pemeliharaan DAM Parit"},{"kode":"3.27.03.2.02.0008","nama":"Pembangunan, Rehabilitasi dan Pemeliharaan Balai Penyuluh di Kecamatan serta Sarana Pendukungnya"},{"kode":"3.27.03.2.02.0009","nama":"Pembangunan, Rehabilitasi dan Pemeliharaan Prasarana Pertanian Lainnya"},{"kode":"3.27.03.2.02.0010","nama":"Rehabilitasi dan Pemeliharaan Jaringan Irigasi Usaha Tani"}
        ]},
      ]},
      {"kode":"3.27.05","nama":"PROGRAM PENGENDALIAN DAN PENANGGULANGAN BENCANA PERTANIAN","kegiatan":[
        {"kode":"3.27.05.2.01","nama":"Pengendalian dan Penanggulangan Bencana Pertanian Kabupaten/Kota","sub":[
          {"kode":"3.27.05.2.01.0001","nama":"Pengendalian Organisme Pengganggu Tumbuhan (OPT) Tanaman Pangan, Hortikultura, dan Perkebunan"},{"kode":"3.27.05.2.01.0002","nama":"Penanganan Dampak Perubahan Iklim (DPI) Tanaman Pangan, Hortikultura, dan Perkebunan"},{"kode":"3.27.05.2.01.0003","nama":"Pencegahan, Penanganan Kebakaran Lahan, dan Gangguan Usaha Tanaman Pangan, Hortikultura, dan Perkebunan"},{"kode":"3.27.05.2.01.0006","nama":"Penanggulangan Pasca Bencana Alam Bidang Tanaman Pangan, Hortikultura dan Perkebunan"}
        ]},
      ]},
      {"kode":"3.27.06","nama":"PROGRAM PERIZINAN USAHA PERTANIAN","kegiatan":[
        {"kode":"3.27.06.2.01","nama":"Penerbitan Izin Usaha Pertanian yang Kegiatan Usahanya dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"3.27.06.2.01.0002","nama":"Penilaian Kelayakan dan Pemberian Pertimbangan Teknis Izin Usaha Pertanian"},{"kode":"3.27.06.2.01.0005","nama":"Pembinaan  dan  Pengawasan  Penerapan standar dan Izin Usaha Pertanian"}
        ]},
      ]},
      {"kode":"3.27.07","nama":"PROGRAM PENYULUHAN PERTANIAN","kegiatan":[
        {"kode":"3.27.07.2.01","nama":"Pelaksanaan Penyuluhan Pertanian","sub":[
          {"kode":"3.27.07.2.01.0001","nama":"Peningkatan Kapasitas Kelembagaan Penyuluhan Pertanian di Kecamatan dan Desa"},{"kode":"3.27.07.2.01.0002","nama":"Pengembangan Kapasitas Kelembagaan Petani di Kecamatan dan Desa"},{"kode":"3.27.07.2.01.0003","nama":"Penyediaan dan Pemanfaatan Sarana dan Prasarana Penyuluhan Pertanian"},{"kode":"3.27.07.2.01.0005","nama":"Pembentukan dan Penyelenggaraan Sekolah Lapang Kelompok Tani Tingkat Kabupaten/Kota"},{"kode":"3.27.07.2.01.0008","nama":"Pembentukan Kelembagaan Ekonomi Petani"}
        ]},
      ]},
      {"kode":"3.27.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"3.27.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"3.27.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"3.27.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"3.27.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"3.27.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"3.27.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"3.27.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"3.27.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"3.27.01.2.05.0004","nama":"Koordinasi dan Pelaksanaan Sistem Informasi Kepegawaian"}
        ]},
        {"kode":"3.27.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"3.27.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"3.27.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"3.27.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"3.27.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"3.27.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"3.27.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"3.27.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"3.27.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"3.27.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"3.27.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"3.27.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.27.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"3.27.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"3.27.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.27.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"3.27.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"3.27.01.2.09.0011","nama":"Pemeliharaan/Rehabilitasi Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Peternakan dan Kesehatan Hewan": {
    "program": [
      {"kode":"3.27.02","nama":"PROGRAM PENYEDIAAN DAN PENGEMBANGAN SARANA PERTANIAN","kegiatan":[
        {"kode":"3.27.02.2.02","nama":"Pengelolaan Sumber Daya Genetik (SDG) Hewan, Tumbuhan, dan Mikro Organisme Kewenangan Kabupaten/Kota","sub":[
          {"kode":"3.27.02.2.02.0002","nama":"Peningkatan Kualitas SDG Hewan/Tanaman"}
        ]},
        {"kode":"3.27.02.2.03","nama":"Peningkatan Mutu dan Peredaran Benih/Bibit Ternak dan Tanaman Pakan Ternak serta Pakan dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"3.27.02.2.03.0002","nama":"Pengawasan Peredaran Bahan Pakan/Pakan, Benih/Bibit Hijauan Pakan Ternak"}
        ]},
        {"kode":"3.27.02.2.05","nama":"Pengendalian dan Pengawasan Penyediaan dan Peredaran Benih/Bibit Ternak, dan Hijauan Pakan Ternak dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"3.27.02.2.05.0008","nama":"Penjaminan Peredaran Benih/Bibit Ternak"},{"kode":"3.27.02.2.05.0009","nama":"Pengendalian Penyediaan Benih/Bibit Ternak dan Hijauan Pakan Ternak"}
        ]},
      ]},
      {"kode":"3.27.03","nama":"PROGRAM PENYEDIAAN DAN PENGEMBANGAN PRASARANA PERTANIAN","kegiatan":[
        {"kode":"3.27.03.2.02","nama":"Pembangunan Prasarana Pertanian","sub":[
          {"kode":"3.27.03.2.02.0009","nama":"Pembangunan, Rehabilitasi dan Pemeliharaan Prasarana Pertanian Lainnya"},{"kode":"3.27.03.2.02.0015","nama":"Pembangunan, Rehabilitasi, Pemeliharaan dan operasionalisasi Rumah Potong Hewan"}
        ]},
      ]},
      {"kode":"3.27.04","nama":"PROGRAM PENGENDALIAN KESEHATAN HEWAN DAN KESEHATAN MASYARAKAT VETERINER","kegiatan":[
        {"kode":"3.27.04.2.01","nama":"Penjaminan Kesehatan Hewan, Penutupan dan Pembukaan Daerah Wabah Penyakit Hewan Menular Dalam daerah Kabupaten/Kota","sub":[
          {"kode":"3.27.04.2.01.0003","nama":"Penanggulangan Daerah Terdampak Wabah Penyakit Hewan Menular"},{"kode":"3.27.04.2.01.0005","nama":"Pelaksanaan Surveilans Penyakit Hewan dan Zoonosis pada Hewan"},{"kode":"3.27.04.2.01.0008","nama":"Pemberantasan Penyakit Hewan Menular dan Zoonosis dalam 1 (satu) Daerah Kabupaten/Kota"}
        ]},
        {"kode":"3.27.04.2.02","nama":"Pengawasan Pemasukan dan Pengeluaran Hewan dan Produk Hewan Daerah Kabupaten/Kota","sub":[
          {"kode":"3.27.04.2.02.0004","nama":"Pengawasan atas Penerapan Persyaratan Teknis untuk  Pemasukan  dan/atau Pengeluaran Hewan, Produk Hewan dan Media Pembawa Penyakit Hewan Lainnya (HPM)"}
        ]},
        {"kode":"3.27.04.2.03","nama":"Pengelolaan Pelayanan Jasa Laboratorium dan Jasa Medik Veteriner dalam Daerah Kabupaten/Kota","sub":[
          {"kode":"3.27.04.2.03.0001","nama":"Penyediaan Pelayanan Jasa Laboratorium"},{"kode":"3.27.04.2.03.0002","nama":"Penyediaan Pelayanan Jasa Medik Veteriner"}
        ]},
        {"kode":"3.27.04.2.04","nama":"Penerapan dan Pengawasan Persyaratan Teknis Kesehatan Masyarakat Veteriner","sub":[
          {"kode":"3.27.04.2.04.0004","nama":"Pengujian Laboratorium Kesehatan Masyarakat Veteriner"},{"kode":"3.27.04.2.04.0010","nama":"Pengawasan Unit Usaha Produk Hewan"}
        ]},
      ]},
      {"kode":"3.27.06","nama":"PROGRAM PERIZINAN USAHA PERTANIAN","kegiatan":[
        {"kode":"3.27.06.2.02","nama":"Penerbitan Izin Usaha Produksi Benih/Bibit Ternak dan Pakan, Fasilitas Pemeliharaan Hewan, Rumah Sakit Hewan/Pasar Hewan, Rumah Potong Hewan","sub":[
          {"kode":"3.27.06.2.02.0001","nama":"Penatausahaan Penerbitan Izin Usaha Produksi Benih/Bibit Ternak dan Pakan, Fasilitas Pemeliharaan Hewan, Rumah Sakit Hewan/Pasar Hewan, Rumah Potong Hewan"}
        ]},
      ]},
      {"kode":"3.27.07","nama":"PROGRAM PENYULUHAN PERTANIAN","kegiatan":[
        {"kode":"3.27.07.2.01","nama":"Pelaksanaan Penyuluhan Pertanian","sub":[
          {"kode":"3.27.07.2.01.0001","nama":"Peningkatan Kapasitas Kelembagaan Penyuluhan Pertanian di Kecamatan dan Desa"},{"kode":"3.27.07.2.01.0002","nama":"Pengembangan Kapasitas Kelembagaan Petani di Kecamatan dan Desa"},{"kode":"3.27.07.2.01.0003","nama":"Penyediaan dan Pemanfaatan Sarana dan Prasarana Penyuluhan Pertanian"}
        ]},
      ]},
      {"kode":"3.27.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"3.27.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"3.27.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"3.27.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"3.27.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"3.27.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"3.27.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"3.27.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"3.27.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
        {"kode":"3.27.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"3.27.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"3.27.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"3.27.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"3.27.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"3.27.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"3.27.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"3.27.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"3.27.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"3.27.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"3.27.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"3.27.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"3.27.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.27.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"3.27.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"3.27.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.27.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"3.27.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Dinas Perdagangan dan Perindustrian": {
    "program": [
      {"kode":"3.30.03","nama":"PROGRAM PENINGKATAN SARANA DISTRIBUSI PERDAGANGAN","kegiatan":[
        {"kode":"3.30.03.2.01","nama":"Pembangunan dan Pengelolaan Sarana Distribusi Perdagangan","sub":[
          {"kode":"3.30.03.2.01.0001","nama":"Penyediaan Sarana Distribusi Perdagangan"}
        ]},
        {"kode":"3.30.03.2.02","nama":"Pembinaan Terhadap Pengelola Sarana Distribusi Perdagangan Masyarakat di Wilayah Kerjanya","sub":[
          {"kode":"3.30.03.2.02.0001","nama":"Pembinaan dan Pengendalian Pengelola Sarana Distribusi Perdagangan"}
        ]},
      ]},
      {"kode":"3.30.04","nama":"PROGRAM STABILISASI HARGA BARANG KEBUTUHAN POKOK DAN BARANG PENTING","kegiatan":[
        {"kode":"3.30.04.2.01","nama":"Menjamin Ketersediaan Barang Kebutuhan Pokok dan Barang Penting di Tingkat Daerah Kabupaten/ Kota","sub":[
          {"kode":"3.30.04.2.01.0003","nama":"Pengendalian Ketersediaan Barang Kebutuhan Pokok dan Barang Penting di Tingkat Agen dan Pasar Rakyat"}
        ]},
        {"kode":"3.30.04.2.02","nama":"Pengendalian Harga, dan Stok Barang Kebutuhan Pokok dan Barang Penting di Tingkat Pasar Kabupaten/Kota","sub":[
          {"kode":"3.30.04.2.02.0001","nama":"Pemantauan Harga dan Stok Barang Kebutuhan Pokok dan Barang Penting pada Pelaku Usaha Distribusi Barang dalam 1 (Satu) Kabupaten/Kota"},{"kode":"3.30.04.2.02.0003","nama":"Pelaksanaan Operasi Pasar Reguler dan Pasar Khusus yang Berdampak dalam 1 (Satu) Kabupaten/Kota"}
        ]},
        {"kode":"3.30.04.2.03","nama":"Pengawasan Pupuk dan Pestisida Bersubsidi di Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"3.30.04.2.03.0001","nama":"Pemeriksaan Kelengkapan Legalitas Dokumen Perizinan"},{"kode":"3.30.04.2.03.0002","nama":"Pengawasan Pengadaan Pupuk dan Pestisida Bersubsidi"},{"kode":"3.30.04.2.03.0003","nama":"Pengawasan Penyaluran dan Penggunaan Pupuk dan Pestisida Bersubsidi"}
        ]},
      ]},
      {"kode":"3.30.05","nama":"PROGRAM PENGEMBANGAN EKSPOR","kegiatan":[
        {"kode":"3.30.05.2.01","nama":"Penyelenggaraan Promosi Dagang Melalui Pameran Dagang dan Misi Dagang bagi Produk Ekspor Unggulan yang Terdapat pada 1 (Satu) Daerah Kabupaten/Kota","sub":[
          {"kode":"3.30.05.2.01.0003","nama":"Pameran Dagang Lokal"},{"kode":"3.30.05.2.01.0004","nama":"Misi Dagang bagi Produk Ekspor Unggulan"},{"kode":"3.30.05.2.01.0005","nama":"Peningkatan Citra Produk Ekspor"}
        ]},
      ]},
      {"kode":"3.30.06","nama":"PROGRAM STANDARDISASI DAN PERLINDUNGAN KONSUMEN","kegiatan":[
        {"kode":"3.30.06.2.01","nama":"Pelaksanaan Metrologi Legal, Berupa Tera, Tera Ulang, dan Pengawasan","sub":[
          {"kode":"3.30.06.2.01.0001","nama":"Pelaksanaan Metrologi Legal, Berupa Tera, Tera Ulang"},{"kode":"3.30.06.2.01.0002","nama":"Pengawasan/Penyuluhan Metrologi Legal"}
        ]},
      ]},
      {"kode":"3.30.07","nama":"PROGRAM PENGGUNAAN DAN PEMASARAN PRODUK DALAM NEGERI","kegiatan":[
        {"kode":"3.30.07.2.01","nama":"Pelaksanaan Promosi, Pemasaran dan Peningkatan Penggunaan Produk Dalam Negeri","sub":[
          {"kode":"3.30.07.2.01.0005","nama":"Pelaksanaan Promosi Penggunaan Produk Dalam Negeri di Tingkat Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"3.30.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"3.30.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"3.30.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"3.30.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"3.30.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"3.30.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"3.30.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"3.30.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"3.30.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"3.30.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"3.30.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"3.30.01.2.05.0011","nama":"Bimbingan Teknis Implementasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"3.30.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"3.30.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"3.30.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"3.30.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"3.30.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"3.30.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"3.30.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"3.30.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"3.30.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"3.30.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"3.30.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"3.30.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"3.30.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"3.30.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"},{"kode":"3.30.01.2.07.0011","nama":"Pengadaan Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"3.30.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.30.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"3.30.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"3.30.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"3.30.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"3.30.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"3.30.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"3.30.01.2.09.0005","nama":"Pemeliharaan Mebel"},{"kode":"3.30.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
      {"kode":"3.31.02","nama":"PROGRAM PERENCANAAN DAN PEMBANGUNAN INDUSTRI","kegiatan":[
        {"kode":"3.31.02.2.01","nama":"Penyusunan dan Evaluasi Rencana Pembangunan Industri Kabupaten/Kota","sub":[
          {"kode":"3.31.02.2.01.0001","nama":"Penyusunan Rencana Pembangunan Industri Kabupaten/Kota"},{"kode":"3.31.02.2.01.0003","nama":"Koordinasi, Sinkronisasi, dan Pelaksanaan Pembangunan Sumber Daya Industri"},{"kode":"3.31.02.2.01.0004","nama":"Koordinasi, Sinkronisasi, dan Pelaksanaan Pembangunan Sarana dan Prasarana Industri"},{"kode":"3.31.02.2.01.0005","nama":"Koordinasi, Sinkronisasi, dan Pelaksanaan Pemberdayaan Industri dan Peran Serta Masyarakat"},{"kode":"3.31.02.2.01.0006","nama":"Evaluasi Terhadap Pelaksanaan Rencana Pembangunan Industri"},{"kode":"3.31.02.2.01.0008","nama":"Pelaksanaan pengawasan Jaminan Produk Halal (JPH) di level Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"3.31.03","nama":"PROGRAM PENGENDALIAN IZIN USAHA INDUSTRI","kegiatan":[
        {"kode":"3.31.03.2.01","nama":"Penerbitan Izin Usaha Industri (IUI), Izin Perluasan Usaha Industri (IPUI), Izin Usaha Kawasan Industri (IUKI) dan Izin Perluasan Kawasan Industri (IPKI) Kewenangan Kabupaten/Kota","sub":[
          {"kode":"3.31.03.2.01.0003","nama":"Koordinasi dan Sinkronisasi Pengawasan terhadap Perizinan Berusaha sektor perindustrian yang menjadi kewenangan Kabupaten/Kota"},{"kode":"3.31.03.2.01.0004","nama":"Fasilitasi verifikasi pemenuhan persyaratan/standar kegiatan usaha sektor perindustrian dalam rangka penerbitan perizinan berusaha berbasis risiko melalui Sistem Informasi Industri Nasional (SIINas) yang terintegrasi dengan Sistem Online Single Submission Risk Base Approach (OSS RBA)"}
        ]},
      ]},
      {"kode":"3.31.04","nama":"PROGRAM PENGELOLAAN SISTEM INFORMASI INDUSTRI NASIONAL","kegiatan":[
        {"kode":"3.31.04.2.01","nama":"Penyediaan Informasi Industri untuk Informasi Industri untuk IUI, IPUI, IUKI dan IPKI Kewenangan Kabupaten/Kota","sub":[
          {"kode":"3.31.04.2.01.0001","nama":"Fasilitasi Pengumpulan, Pengolahan dan Analisis Data Industri, Data Kawasan Industri serta Data Lain Lingkup Kabupaten/Kota Melalui Sistem Informasi Industri Nasional (SIINas)"},{"kode":"3.31.04.2.01.0003","nama":"Pemantauan dan Evaluasi Kepatuhan Perusahaan Industri dan Perusahaan Kawasan Industri Lingkup Kabupaten/Kota dalam Penyampaian Data ke SIINas"}
        ]},
      ]},
    ]
  },
  "Sekretariat Daerah": {
    "program": [
      {"kode":"4.01.02","nama":"PROGRAM PEMERINTAHAN DAN KESEJAHTERAAN RAKYAT","kegiatan":[
        {"kode":"4.01.02.2.01","nama":"Administrasi Tata Pemerintahan","sub":[
          {"kode":"4.01.02.2.01.0001","nama":"Penataan Administrasi Pemerintahan"},{"kode":"4.01.02.2.01.0002","nama":"Pengelolaan Administrasi Kewilayahan"},{"kode":"4.01.02.2.01.0003","nama":"Fasilitasi Pelaksanaan Otonomi Daerah"}
        ]},
        {"kode":"4.01.02.2.04","nama":"Fasilitasi Kerja Sama Daerah","sub":[
          {"kode":"4.01.02.2.04.0001","nama":"Fasilitasi Kerja Sama Dalam Negeri"},{"kode":"4.01.02.2.04.0002","nama":"Fasilitasi Kerja Sama Luar Negeri"},{"kode":"4.01.02.2.04.0003","nama":"Evaluasi Pelaksanaan Kerja Sama"}
        ]},
        {"kode":"4.01.02.2.02","nama":"Pelaksanaan Kebijakan Kesejahteraan Rakyat","sub":[
          {"kode":"4.01.02.2.02.0001","nama":"Fasilitasi Pengelolaan Bina Mental Spiritual"},{"kode":"4.01.02.2.02.0002","nama":"Pelaksanaan Kebijakan, Evaluasi, dan Capaian Kinerja Terkait Kesejahteraan Sosial"},{"kode":"4.01.02.2.02.0003","nama":"Pelaksanaan Kebijakan, Evaluasi, dan Capaian Kinerja Terkait Kesejahteraan Masyarakat"}
        ]},
        {"kode":"4.01.02.2.03","nama":"Fasilitasi dan Koordinasi Hukum","sub":[
          {"kode":"4.01.02.2.03.0001","nama":"Fasilitasi Penyusunan Produk Hukum Daerah"},{"kode":"4.01.02.2.03.0002","nama":"Fasilitasi Bantuan Hukum"},{"kode":"4.01.02.2.03.0003","nama":"Pendokumentasian Produk Hukum dan  Pengelolaan Informasi Hukum"}
        ]},
      ]},
      {"kode":"4.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"4.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"4.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"},{"kode":"4.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"4.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"4.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"}
        ]},
        {"kode":"4.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"4.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"4.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"4.01.01.2.02.0003","nama":"Pelaksanaan Penatausahaan dan  Pengujian/Verifikasi Keuangan SKPD"},{"kode":"4.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"4.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"4.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"},{"kode":"4.01.01.2.03.0001","nama":"Penyusunan Perencanaan Kebutuhan Barang Milik Daerah SKPD"},{"kode":"4.01.01.2.03.0005","nama":"Rekonsiliasi dan Penyusunan Laporan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"4.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"4.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"4.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"4.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"4.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"4.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"4.01.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"4.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"4.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"4.01.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"4.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"4.01.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"4.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"4.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"4.01.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"4.01.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"4.01.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"4.01.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"},{"kode":"4.01.01.2.07.0010","nama":"Pengadaan Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"},{"kode":"4.01.01.2.07.0011","nama":"Pengadaan Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"4.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"4.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"4.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"4.01.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"4.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"4.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"4.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"4.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"4.01.01.2.09.0005","nama":"Pemeliharaan Mebel"},{"kode":"4.01.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"},{"kode":"4.01.01.2.09.0010","nama":"Pemeliharaan/Rehabilitasi Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"4.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"4.01.01.2.05.0002","nama":"Pengadaan Pakaian Dinas beserta Atribut Kelengkapannya"}
        ]},
        {"kode":"4.01.01.2.11","nama":"Administrasi Keuangan dan Operasional Kepala Daerah dan Wakil Kepala Daerah","sub":[
          {"kode":"4.01.01.2.11.0001","nama":"Penyediaan Gaji dan Tunjangan Kepala Daerah dan Wakil Kepala Daerah"},{"kode":"4.01.01.2.11.0002","nama":"Penyediaan Pakaian Dinas dan Atribut Kelengkapan Kepala Daerah dan Wakil Kepala Daerah"},{"kode":"4.01.01.2.11.0003","nama":"Pelaksanaan Medical Check Up Kepala Daerah dan Wakil Kepala Daerah"},{"kode":"4.01.01.2.11.0004","nama":"Penyediaan Dana Penunjang Operasional Kepala Daerah dan Wakil Kepala Daerah"}
        ]},
        {"kode":"4.01.01.2.12","nama":"Fasilitasi Kerumahtanggaan Sekretariat Daerah","sub":[
          {"kode":"4.01.01.2.12.0001","nama":"Penyediaan Kebutuhan Rumah Tangga Kepala Daerah"},{"kode":"4.01.01.2.12.0002","nama":"Penyediaan Kebutuhan Rumah Tangga Wakil Kepala Daerah"},{"kode":"4.01.01.2.12.0003","nama":"Penyediaan Kebutuhan Rumah Tangga Sekretariat Daerah"}
        ]},
        {"kode":"4.01.01.2.13","nama":"Penataan Organisasi","sub":[
          {"kode":"4.01.01.2.13.0001","nama":"Pengelolaan Kelembagaan dan Analisis Jabatan"},{"kode":"4.01.01.2.13.0002","nama":"Fasilitasi Pelayanan Publik dan Tata Laksana"},{"kode":"4.01.01.2.13.0003","nama":"Peningkatan Kinerja dan Reformasi Birokrasi"},{"kode":"4.01.01.2.13.0004","nama":"Monitoring, Evaluasi dan Pengendalian Kualitas Pelayanan Publik dan Tata Laksana"},{"kode":"4.01.01.2.13.0005","nama":"Koordinasi dan Penyusunan Laporan Kinerja Pemerintah Daerah"}
        ]},
        {"kode":"4.01.01.2.14","nama":"Pelaksanaan Protokol dan Komunikasi Pimpinan","sub":[
          {"kode":"4.01.01.2.14.0001","nama":"Fasilitasi Keprotokolan"},{"kode":"4.01.01.2.14.0002","nama":"Fasilitasi Komunikasi Pimpinan"},{"kode":"4.01.01.2.14.0003","nama":"Pendokumentasian Tugas Pimpinan"}
        ]},
      ]},
      {"kode":"4.01.03","nama":"PROGRAM PEREKONOMIAN DAN PEMBANGUNAN","kegiatan":[
        {"kode":"4.01.03.2.01","nama":"Pelaksanaan Kebijakan Perekonomian","sub":[
          {"kode":"4.01.03.2.01.0001","nama":"Koordinasi, Sinkronisasi, Monitoring dan Evaluasi Kebijakan Pengelolaan BUMD dan BLUD"},{"kode":"4.01.03.2.01.0002","nama":"Pengendalian dan Distribusi Perekonomian"},{"kode":"4.01.03.2.01.0003","nama":"Perencanaan dan Pengawasan Ekonomi Mikro Kecil"}
        ]},
        {"kode":"4.01.03.2.04","nama":"Pemantauan Kebijakan Sumber Daya Alam","sub":[
          {"kode":"4.01.03.2.04.0001","nama":"Koordinasi, Sinkronisasi dan Evaluasi Kebijakan Pertanian, Kehutanan, Kelautan, dan Perikanan"},{"kode":"4.01.03.2.04.0002","nama":"Koordinasi, Sinkronisasi dan Evaluasi Kebijakan Pertambangan dan Lingkungan Hidup"},{"kode":"4.01.03.2.04.0003","nama":"Koordinasi, Sinkronisasi dan Evaluasi Kebijakan Energi dan Air"}
        ]},
        {"kode":"4.01.03.2.03","nama":"Pengelolaan Pengadaan Barang dan Jasa","sub":[
          {"kode":"4.01.03.2.03.0001","nama":"Pengelolaan Pengadaan Barang dan Jasa"},{"kode":"4.01.03.2.03.0002","nama":"Pengelolaan Layanan Pengadaan Secara Elektronik"},{"kode":"4.01.03.2.03.0003","nama":"Pembinaan dan Advokasi Pengadaan Barang dan Jasa"}
        ]},
        {"kode":"4.01.03.2.02","nama":"Pelaksanaan Administrasi Pembangunan","sub":[
          {"kode":"4.01.03.2.02.0001","nama":"Fasilitasi Penyusunan Program Pembangunan"},{"kode":"4.01.03.2.02.0002","nama":"Pengendalian dan Evaluasi Program Pembangunan"},{"kode":"4.01.03.2.02.0003","nama":"Pengelolaan Evaluasi dan Pelaporan Pelaksanaan Pembangunan"}
        ]},
      ]},
    ]
  },
  "Sekretariat DPRD": {
    "program": [
      {"kode":"4.02.02","nama":"PROGRAM DUKUNGAN PELAKSANAAN TUGAS DAN FUNGSI DPRD","kegiatan":[
        {"kode":"4.02.02.2.01","nama":"Pembentukan Peraturan Daerah dan Peraturan DPRD","sub":[
          {"kode":"4.02.02.2.01.0001","nama":"Penyusunan dan Pembahasan Program  Pembentukan Peraturan Daerah"},{"kode":"4.02.02.2.01.0002","nama":"Pembahasan Rancangan Peraturan Daerah"},{"kode":"4.02.02.2.01.0003","nama":"Penyelenggaraan Kajian Perundang-Undangan"},{"kode":"4.02.02.2.01.0004","nama":"Fasilitasi Penyusunan Penjelasan/Keterangan  Naskah Akademik"},{"kode":"4.02.02.2.01.0006","nama":"Sosialisasi Peraturan Daerah yang Dilakukan Bersama oleh DPRD dan Pemerintah Daerah"}
        ]},
        {"kode":"4.02.02.2.02","nama":"Pembahasan Kebijakan Anggaran","sub":[
          {"kode":"4.02.02.2.02.0001","nama":"Pembahasan KUA dan PPAS"},{"kode":"4.02.02.2.02.0002","nama":"Pembahasan Perubahan KUA dan Perubahan PPAS"},{"kode":"4.02.02.2.02.0003","nama":"Pembahasan APBD"},{"kode":"4.02.02.2.02.0004","nama":"Pembahasan APBD Perubahan"},{"kode":"4.02.02.2.02.0006","nama":"Pembahasan Pertanggungjawaban APBD"}
        ]},
        {"kode":"4.02.02.2.03","nama":"Pengawasan Penyelenggaraan Pemerintahan","sub":[
          {"kode":"4.02.02.2.03.0001","nama":"Pengawasan Urusan Pemerintahan Bidang Pemerintahan dan Hukum"},{"kode":"4.02.02.2.03.0002","nama":"Pengawasan Urusan Pemerintahan Bidang Infrastruktur"},{"kode":"4.02.02.2.03.0003","nama":"Pengawasan Urusan Pemerintahan Bidang Kesejahteraan Rakyat"},{"kode":"4.02.02.2.03.0004","nama":"Pengawasan Urusan Pemerintahan Bidang Perekonomian"},{"kode":"4.02.02.2.03.0005","nama":"Pengawasan Urusan Pemerintahan Bidang Sumber Daya Alam"},{"kode":"4.02.02.2.03.0006","nama":"Pengawasan Tindak Lanjut Hasil Pemeriksaan Laporan Keuangan oleh Badan Pemeriksa Keuangan"}
        ]},
        {"kode":"4.02.02.2.04","nama":"Peningkatan Kapasitas DPRD","sub":[
          {"kode":"4.02.02.2.04.0002","nama":"Pendalaman Tugas DPRD"},{"kode":"4.02.02.2.04.0004","nama":"Penyediaan Kelompok Pakar dan Tim Ahli"},{"kode":"4.02.02.2.04.0005","nama":"Penyediaan Tenaga Ahli Fraksi"},{"kode":"4.02.02.2.04.0006","nama":"Penyelenggaraan Hubungan Masyarakat"},{"kode":"4.02.02.2.04.0007","nama":"Penyusunan Program Kerja DPRD"},{"kode":"4.02.02.2.04.0008","nama":"Publikasi dan Dokumentasi DPRD"}
        ]},
        {"kode":"4.02.02.2.05","nama":"Penyerapan dan Penghimpunan Aspirasi Masyarakat","sub":[
          {"kode":"4.02.02.2.05.0001","nama":"Kunjungan Kerja dalam Daerah"},{"kode":"4.02.02.2.05.0002","nama":"Penyusunan Pokok-Pokok Pikiran DPRD"},{"kode":"4.02.02.2.05.0003","nama":"Pelaksanaan Reses"},{"kode":"4.02.02.2.05.0004","nama":"Sosialisasi Rancangan Peraturan Daerah"}
        ]},
        {"kode":"4.02.02.2.08","nama":"Fasilitasi Tugas DPRD","sub":[
          {"kode":"4.02.02.2.08.0001","nama":"Koordinasi dan Konsultasi Pelaksanaan Tugas DPRD"},{"kode":"4.02.02.2.08.0002","nama":"Penyusunan Laporan Kinerja DPRD"},{"kode":"4.02.02.2.08.0003","nama":"Fasilitasi Pelaksanaan Tugas Badan Musyawarah"},{"kode":"4.02.02.2.08.0004","nama":"Fasilitasi Tugas Pimpinan DPRD"}
        ]},
      ]},
      {"kode":"4.02.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"4.02.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"4.02.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"4.02.01.2.01.0002","nama":"Koordinasi dan Penyusunan Dokumen RKA-SKPD"},{"kode":"4.02.01.2.01.0003","nama":"Koordinasi dan Penyusunan Dokumen Perubahan RKA-SKPD"},{"kode":"4.02.01.2.01.0004","nama":"Koordinasi dan Penyusunan DPA-SKPD"},{"kode":"4.02.01.2.01.0005","nama":"Koordinasi dan Penyusunan Perubahan DPA- SKPD"},{"kode":"4.02.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"4.02.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"4.02.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"4.02.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"4.02.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"4.02.01.2.02.0003","nama":"Pelaksanaan Penatausahaan dan  Pengujian/Verifikasi Keuangan SKPD"},{"kode":"4.02.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"},{"kode":"4.02.01.2.02.0006","nama":"Pengelolaan dan Penyiapan Bahan Tanggapan Pemeriksaan"},{"kode":"4.02.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"4.02.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"4.02.01.2.03.0001","nama":"Penyusunan Perencanaan Kebutuhan Barang Milik Daerah SKPD"},{"kode":"4.02.01.2.03.0002","nama":"Pengamanan Barang Milik Daerah SKPD"},{"kode":"4.02.01.2.03.0005","nama":"Rekonsiliasi dan Penyusunan Laporan Barang Milik Daerah pada SKPD"},{"kode":"4.02.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"4.02.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"4.02.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"4.02.01.2.05.0004","nama":"Koordinasi dan Pelaksanaan Sistem Informasi Kepegawaian"},{"kode":"4.02.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"},{"kode":"4.02.01.2.05.0011","nama":"Bimbingan Teknis Implementasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"4.02.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"4.02.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"4.02.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"4.02.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"4.02.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"4.02.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"4.02.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"4.02.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"4.02.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"4.02.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"4.02.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"4.02.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"4.02.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"4.02.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"4.02.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"4.02.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"4.02.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"4.02.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"4.02.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"}
        ]},
        {"kode":"4.02.01.2.15","nama":"Layanan Keuangan dan Kesejahteraan DPRD","sub":[
          {"kode":"4.02.01.2.15.0001","nama":"Penyelenggaraan Administrasi Keuangan DPRD"},{"kode":"4.02.01.2.15.0002","nama":"Penyediaan Pakaian Dinas dan Atribut DPRD"},{"kode":"4.02.01.2.15.0003","nama":"Pelaksanaan Medical Check Up DPRD"}
        ]},
        {"kode":"4.02.01.2.16","nama":"Layanan Administrasi DPRD","sub":[
          {"kode":"4.02.01.2.16.0001","nama":"Penyelenggaraan Administrasi Keanggotaan DPRD"},{"kode":"4.02.01.2.16.0002","nama":"Fasilitasi Fraksi DPRD"},{"kode":"4.02.01.2.16.0003","nama":"Fasilitasi Rapat Koordinasi dan Konsultasi DPRD"},{"kode":"4.02.01.2.16.0004","nama":"Penyediaan Kebutuhan Rumah Tangga DPRD"}
        ]},
      ]},
    ]
  },
  "Badan Perencanaan Pembangunan Daerah": {
    "program": [
      {"kode":"5.01.02","nama":"PROGRAM PERENCANAAN, PENGENDALIAN DAN EVALUASI PEMBANGUNAN DAERAH","kegiatan":[
        {"kode":"5.01.02.2.01","nama":"Penyusunan Perencanaan dan Pendanaan","sub":[
          {"kode":"5.01.02.2.01.0001","nama":"Analisis Kondisi Daerah, Permasalahan, dan Isu Strategis Pembangunan Daerah"},{"kode":"5.01.02.2.01.0003","nama":"Pelaksanaan Konsultasi Publik"},{"kode":"5.01.02.2.01.0004","nama":"Koordinasi Pelaksanaan Forum Perangkat Daerah/Lintas Perangkat Daerah"},{"kode":"5.01.02.2.01.0005","nama":"Pelaksanaan Musrenbang Kabupaten/Kota"},{"kode":"5.01.02.2.01.0006","nama":"Penyiapan Bahan Koordinasi Musrenbang Kecamatan"},{"kode":"5.01.02.2.01.0007","nama":"Koordinasi Penyusunan dan Penetapan Dokumen Perencanaan Pembangunan Daerah Kabupaten/Kota"}
        ]},
        {"kode":"5.01.02.2.02","nama":"Analisis Data dan Informasi Pemerintahan Daerah Bidang Perencanaan Pembangunan Daerah","sub":[
          {"kode":"5.01.02.2.02.0001","nama":"Analisis Data dan Informasi Perencanaan Pembangunan Daerah"},{"kode":"5.01.02.2.02.0003","nama":"Penyusunan Profil Pembangunan Daerah Kabupaten/Kota"}
        ]},
        {"kode":"5.01.02.2.03","nama":"Pengendalian, Evaluasi dan Pelaporan Bidang Perencanaan Pembangunan Daerah","sub":[
          {"kode":"5.01.02.2.03.0002","nama":"Pengendalian Pelaksanaan Kerja Sama Daerah"},{"kode":"5.01.02.2.03.0003","nama":"Monitoring, Evaluasi dan Penyusunan Laporan Berkala Pelaksanaan Pembangunan Daerah"}
        ]},
        {"kode":"5.01.02.2.04","nama":"Implementasi Sistem Informasi Pemerintahan Daerah di Bidang Pembangunan Daerah","sub":[
          {"kode":"5.01.02.2.04.0002","nama":"Penerapan Sistem Informasi Pemerintahan Daerah di Bidang Pembangunan Daerah"}
        ]},
      ]},
      {"kode":"5.01.03","nama":"PROGRAM KOORDINASI DAN SINKRONISASI PERENCANAAN PEMBANGUNAN DAERAH","kegiatan":[
        {"kode":"5.01.03.2.01","nama":"Koordinasi Perencanaan Bidang Pemerintahan dan Pembangunan Manusia","sub":[
          {"kode":"5.01.03.2.01.0001","nama":"Koordinasi Penyusunan Dokumen Perencanaan Pembangunan Daerah Bidang Pemerintahan (RPJPD, RPJMD dan RKPD)"},{"kode":"5.01.03.2.01.0002","nama":"Asistensi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Pemerintahan"},{"kode":"5.01.03.2.01.0003","nama":"Pelaksanaan Monitoring dan Evaluasi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Pemerintahan"},{"kode":"5.01.03.2.01.0005","nama":"Koordinasi Penyusunan Dokumen Perencanaan Pembangunan Daerah Bidang Pembangunan Manusia (RPJPD, RPJMD dan RKPD)"},{"kode":"5.01.03.2.01.0006","nama":"Asistensi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Pembangunan Manusia"},{"kode":"5.01.03.2.01.0007","nama":"Pelaksanaan Monitoring dan Evaluasi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Pembangunan Manusia"},{"kode":"5.01.03.2.01.0008","nama":"Koordinasi Pelaksanaan Sinergitas dan Harmonisasi Perencanaan Pembangunan Daerah Bidang Pembangunan Manusia"}
        ]},
        {"kode":"5.01.03.2.02","nama":"Koordinasi Perencanaan Bidang Perekonomian dan SDA (Sumber Daya Alam)","sub":[
          {"kode":"5.01.03.2.02.0001","nama":"Koordinasi Penyusunan Dokumen Perencanaan Pembangunan Daerah Bidang Perekonomian (RPJPD, RPJMD dan RKPD)"},{"kode":"5.01.03.2.02.0002","nama":"Asistensi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Perekonomian"},{"kode":"5.01.03.2.02.0003","nama":"Pelaksanaan Monitoring dan Evaluasi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Perekonomian"},{"kode":"5.01.03.2.02.0004","nama":"Koordinasi Pelaksanaan Sinergitas dan Harmonisasi Perencanaan Pembangunan Daerah Bidang Perekonomian"},{"kode":"5.01.03.2.02.0005","nama":"Koordinasi Penyusunan Dokumen Perencanaan Pembangunan Daerah Bidang SDA (RPJPD, RPJMD dan RKPD)"},{"kode":"5.01.03.2.02.0006","nama":"Asistensi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang SDA"},{"kode":"5.01.03.2.02.0007","nama":"Pelaksanaan Monitoring dan Evaluasi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang SDA"},{"kode":"5.01.03.2.02.0008","nama":"Koordinasi Pelaksanaan Sinergitas dan Harmonisasi Perencanaan Pembangunan Daerah Bidang SDA"}
        ]},
        {"kode":"5.01.03.2.03","nama":"Koordinasi Perencanaan Bidang Infrastruktur dan Kewilayahan","sub":[
          {"kode":"5.01.03.2.03.0001","nama":"Koordinasi Penyusunan Dokumen Perencanaan Pembangunan Daerah Bidang Infrastruktur (RPJPD, RPJMD dan RKPD)"},{"kode":"5.01.03.2.03.0003","nama":"Pelaksanaan Monitoring dan Evaluasi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Infrastruktur"},{"kode":"5.01.03.2.03.0005","nama":"Koordinasi Penyusunan Dokumen Perencanaan Pembangunan Daerah Bidang Kewilayahan (RPJPD, RPJMD dan RKPD)"},{"kode":"5.01.03.2.03.0007","nama":"Pelaksanaan Monitoring dan Evaluasi Penyusunan Dokumen Perencanaan Pembangunan Perangkat Daerah Bidang Kewilayahan"}
        ]},
      ]},
      {"kode":"5.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"5.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"5.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"5.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"5.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"5.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"5.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"5.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"5.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"5.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"5.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"5.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"5.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"5.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"5.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"5.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"5.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"5.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"5.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"5.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"5.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"}
        ]},
        {"kode":"5.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"5.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"5.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"5.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"5.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"5.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"5.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"5.01.01.2.13","nama":"Penataan Organisasi","sub":[
          {"kode":"5.01.01.2.13.0001","nama":"Pengelolaan Kelembagaan dan Analisis Jabatan"}
        ]},
      ]},
    ]
  },
  "Badan Keuangan dan Aset Daerah": {
    "program": [
      {"kode":"5.02.02","nama":"PROGRAM PENGELOLAAN KEUANGAN DAERAH","kegiatan":[
        {"kode":"5.02.02.2.01","nama":"Koordinasi dan Penyusunan Rencana Anggaran Daerah","sub":[
          {"kode":"5.02.02.2.01.0001","nama":"Koordinasi dan Penyusunan KUA dan PPAS"},{"kode":"5.02.02.2.01.0002","nama":"Koordinasi dan Penyusunan Perubahan KUA dan Perubahan PPAS"},{"kode":"5.02.02.2.01.0007","nama":"Koordinasi dan Penyusunan Peraturan Daerah tentang APBD dan Peraturan Kepala Daerah tentang Penjabaran APBD"},{"kode":"5.02.02.2.01.0008","nama":"Koordinasi dan Penyusunan Peraturan Daerah tentang Perubahan APBD dan Peraturan Kepala Daerah tentang Penjabaran Perubahan APBD"},{"kode":"5.02.02.2.01.0009","nama":"Koordinasi dan Penyusunan Regulasi serta Kebijakan Bidang Anggaran"}
        ]},
        {"kode":"5.02.02.2.02","nama":"Koordinasi dan Pengelolaan Perbendaharaan Daerah","sub":[
          {"kode":"5.02.02.2.02.0001","nama":"Koordinasi dan Pengelolaan Kas Daerah"},{"kode":"5.02.02.2.02.0005","nama":"Koordinasi, Fasilitasi, Asistensi, Sinkronisasi, Supervisi, Monitoring dan Evaluasi Pengelolaan Dana Perimbangan dan Dana Transfer Lainnya"},{"kode":"5.02.02.2.02.0009","nama":"Rekonsiliasi Data Penerimaan dan Pengeluaran Kas serta Pemungutan dan Pemotongan atas SP2D dengan Instansi Terkait"},{"kode":"5.02.02.2.02.0011","nama":"Pembinaan Penatausahaan Keuangan Pemerintah Kabupaten/Kota"}
        ]},
        {"kode":"5.02.02.2.03","nama":"Koordinasi dan Pelaksanaan Akuntansi dan Pelaporan Keuangan Daerah","sub":[
          {"kode":"5.02.02.2.03.0001","nama":"Koordinasi Pelaksanaan Akuntansi Penerimaan dan Pengeluaran Kas Daerah"},{"kode":"5.02.02.2.03.0002","nama":"Rekonsiliasi dan Verifikasi Aset, Kewajiban, Ekuitas, Pendapatan, Belanja, Pembiayaan, Pendapatan-LO dan Beban"},{"kode":"5.02.02.2.03.0003","nama":"Koordinasi Penyusunan Laporan Pertanggungjawaban Pelaksanaan APBD Bulanan, Triwulanan dan Semesteran"},{"kode":"5.02.02.2.03.0004","nama":"Konsolidasi Laporan Keuangan SKPD, BLUD dan Laporan Keuangan Pemerintah Daerah"},{"kode":"5.02.02.2.03.0005","nama":"Koordinasi dan Penyusunan Rancangan Peraturan Daerah tentang Pertanggungjawaban Pelaksanaan APBD Kabupaten/Kota dan Rancangan Peraturan Kepala Daerah tentang Penjabaran Pertanggungjawaban Pelaksanaan APBD Kabupaten/Kota"}
        ]},
        {"kode":"5.02.02.2.04","nama":"Penunjang Urusan Kewenangan Pengelolaan Keuangan Daerah","sub":[
          {"kode":"5.02.02.2.04.0004","nama":"Analisis Perencanaan dan Pelaksanaan Pembayaran Cicilan Pokok dan Bunga Pinjaman Pemerintah Daerah"},{"kode":"5.02.02.2.04.0008","nama":"Analisis Perencanaan dan Penyaluran Bantuan Keuangan"},{"kode":"5.02.02.2.04.0009","nama":"Pengelolaan Dana Darurat dan Mendesak"},{"kode":"5.02.02.2.04.0010","nama":"Pengelolaan Dana bagi Hasil Kabupaten/Kota"}
        ]},
        {"kode":"5.02.02.2.05","nama":"Pengelolaan Data dan Implementasi Sistem Informasi Pemerintah Daerah Lingkup Keuangan Daerah","sub":[
          {"kode":"5.02.02.2.05.0002","nama":"Implementasi dan Pemeliharaan Sistem Informasi Pemerintah Daerah Bidang Keuangan Daerah"}
        ]},
      ]},
      {"kode":"5.02.03","nama":"PROGRAM PENGELOLAAN BARANG MILIK DAERAH","kegiatan":[
        {"kode":"5.02.03.2.01","nama":"Pengelolaan Barang Milik Daerah","sub":[
          {"kode":"5.02.03.2.01.0001","nama":"Penyusunan Standar Harga"},{"kode":"5.02.03.2.01.0002","nama":"Penyusunan Standar Barang Milik Daerah dan Standar Kebutuhan Barang Milik Daerah"},{"kode":"5.02.03.2.01.0003","nama":"Penyusunan Perencanaan Kebutuhan Barang Milik Daerah"},{"kode":"5.02.03.2.01.0004","nama":"Penyusunan Kebijakan Pengelolaan Barang Milik Daerah"},{"kode":"5.02.03.2.01.0005","nama":"Penatausahaan Barang Milik Daerah"},{"kode":"5.02.03.2.01.0006","nama":"Inventarisasi Barang Milik Daerah"},{"kode":"5.02.03.2.01.0007","nama":"Pengamanan Barang Milik Daerah"},{"kode":"5.02.03.2.01.0008","nama":"Penilaian Barang Milik Daerah"},{"kode":"5.02.03.2.01.0009","nama":"Pengawasan dan Pengendalian Pengelolaan Barang Milik Daerah"},{"kode":"5.02.03.2.01.0010","nama":"Optimalisasi Penggunaan, Pemanfaatan, Pemindahtanganan, Pemusnahan, dan Penghapusan Barang Milik Daerah"}
        ]},
      ]},
      {"kode":"5.02.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"5.02.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"5.02.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"5.02.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"5.02.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"5.02.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"5.02.01.2.02.0003","nama":"Pelaksanaan Penatausahaan dan  Pengujian/Verifikasi Keuangan SKPD"},{"kode":"5.02.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"5.02.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"5.02.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"5.02.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"}
        ]},
        {"kode":"5.02.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"5.02.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"5.02.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"5.02.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"5.02.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"5.02.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"5.02.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.02.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"5.02.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"5.02.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"},{"kode":"5.02.01.2.08.0004","nama":"Penyediaan Jasa Pelayanan Umum Kantor"}
        ]},
        {"kode":"5.02.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.02.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"5.02.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Badan Pendapatan Daerah": {
    "program": [
      {"kode":"4.02.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"4.02.01.2.04","nama":"Administrasi Pendapatan Daerah Kewenangan Perangkat Daerah","sub":[
          {"kode":"4.02.01.2.04.0007","nama":"Pelaporan Pengelolaan Retribusi Daerah"}
        ]},
      ]},
      {"kode":"5.02.04","nama":"PROGRAM PENGELOLAAN PENDAPATAN DAERAH","kegiatan":[
        {"kode":"5.02.04.2.01","nama":"Kegiatan Pengelolaan Pendapatan Daerah","sub":[
          {"kode":"5.02.04.2.01.0001","nama":"Perencanaan Pengelolaan Pajak Daerah"},{"kode":"5.02.04.2.01.0002","nama":"Analisa dan Pengembangan Pajak Daerah, serta Penyusunan Kebijakan Pajak Daerah"},{"kode":"5.02.04.2.01.0003","nama":"Penyuluhan dan Penyebarluasan Kebijakan Pajak Daerah"},{"kode":"5.02.04.2.01.0004","nama":"Penyediaan Sarana dan Prasarana Pengelolaan Pajak Daerah"},{"kode":"5.02.04.2.01.0005","nama":"Pendataan dan Pendaftaran Objek Pajak Daerah"},{"kode":"5.02.04.2.01.0006","nama":"Pengolahan, Pemeliharaan, dan Pelaporan Basis Data Pajak Daerah"},{"kode":"5.02.04.2.01.0007","nama":"Penilaian Pajak Bumi dan Bangunan Perdesaan dan Perkotaan (PBBP2) serta Bea Perolehan Hak atas Tanah dan Bangunan (BPHTB)"},{"kode":"5.02.04.2.01.0008","nama":"Penetapan Wajib Pajak Daerah"},{"kode":"5.02.04.2.01.0009","nama":"Pelayanan dan Konsultasi Pajak Daerah"},{"kode":"5.02.04.2.01.0010","nama":"Penelitian dan Verifikasi Data Pelaporan Pajak Daerah"},{"kode":"5.02.04.2.01.0011","nama":"Penagihan Pajak Daerah"},{"kode":"5.02.04.2.01.0012","nama":"Penyelesaian Keberatan Pajak Daerah"},{"kode":"5.02.04.2.01.0013","nama":"Pengendalian, Pemeriksaan dan Pengawasan Pajak Daerah"},{"kode":"5.02.04.2.01.0014","nama":"Pembinaan dan Pengawasan Pengelolaan Pajak Daerah dan Retribusi Daerah"},{"kode":"5.02.04.2.01.0015","nama":"Elektronifikasi Transaksi Pemerintah Daerah"}
        ]},
      ]},
      {"kode":"5.02.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"5.02.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"5.02.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"5.02.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"5.02.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"5.02.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"5.02.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.05.0011","nama":"Bimbingan Teknis Implementasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"5.02.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"5.02.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"5.02.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"5.02.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"5.02.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"5.02.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"5.02.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"5.02.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"5.02.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"5.02.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"5.02.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"5.02.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"5.02.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.02.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"5.02.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"5.02.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.02.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"5.02.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Badan Kepegawaian dan Pengembangan Sumber Daya Manusia Daerah": {
    "program": [
      {"kode":"5.03.02","nama":"PROGRAM KEPEGAWAIAN DAERAH","kegiatan":[
        {"kode":"5.03.02.2.01","nama":"Pengadaan, Pemberhentian dan Informasi Kepegawaian ASN","sub":[
          {"kode":"5.03.02.2.01.0001","nama":"Perumusan Bahan Kebijakan Pengadaan ASN"},{"kode":"5.03.02.2.01.0002","nama":"Penyusunan Rencana Kebutuhan, Jenis dan Jumlah Jabatan untuk Pelaksanaan Pengadaan ASN"},{"kode":"5.03.02.2.01.0003","nama":"Koordinasi dan Fasilitasi Pengadaan PNS dan PPPK"},{"kode":"5.03.02.2.01.0006","nama":"Koordinasi Pelaksanaan Administrasi  Pemberhentian"},{"kode":"5.03.02.2.01.0008","nama":"Fasilitasi Lembaga Profesi ASN"},{"kode":"5.03.02.2.01.0010","nama":"Pengelolaan Sistem Informasi Kepegawaian"},{"kode":"5.03.02.2.01.0011","nama":"Pengelolaan Data Kepegawaian"},{"kode":"5.03.02.2.01.0012","nama":"Evaluasi Data, Informasi dan Sistem Informasi Kepegawaian"}
        ]},
        {"kode":"5.03.02.2.02","nama":"Mutasi dan Promosi ASN","sub":[
          {"kode":"5.03.02.2.02.0001","nama":"Pengelolaan Mutasi ASN"},{"kode":"5.03.02.2.02.0002","nama":"Pengelolaan Kenaikan Pangkat ASN"},{"kode":"5.03.02.2.02.0003","nama":"Pengelolaan Promosi ASN"}
        ]},
        {"kode":"5.03.02.2.03","nama":"Pengembangan Kompetensi ASN","sub":[
          {"kode":"5.03.02.2.03.0002","nama":"Pengelolaan Assessment Center"},{"kode":"5.03.02.2.03.0004","nama":"Pengelolaan Pendidikan Lanjutan ASN"},{"kode":"5.03.02.2.03.0005","nama":"Koordinasi dan Kerja Sama Pelaksanaan Diklat"},{"kode":"5.03.02.2.03.0010","nama":"Fasilitasi Sertifikasi Fungsional ASN"},{"kode":"5.03.02.2.03.0013","nama":"Pembinaan Jabatan Fungsional ASN"}
        ]},
        {"kode":"5.03.02.2.04","nama":"Penilaian dan Evaluasi Kinerja Aparatur","sub":[
          {"kode":"5.03.02.2.04.0002","nama":"Pelaksanaan Penilaian dan Evaluasi Kinerja Aparatur"},{"kode":"5.03.02.2.04.0003","nama":"Evaluasi Hasil Penilaian dan Evaluasi Kinerja Aparatur"},{"kode":"5.03.02.2.04.0004","nama":"Pengelolaan Pemberian Penghargaan bagi Pegawai"},{"kode":"5.03.02.2.04.0005","nama":"Pengelolaan Tanda Jasa bagi Pegawai"},{"kode":"5.03.02.2.04.0007","nama":"Pembinaan Disiplin ASN"},{"kode":"5.03.02.2.04.0008","nama":"Pengelolaan Penyelesaian Pelanggaran Disiplin ASN"},{"kode":"5.03.02.2.04.0009","nama":"Pelayanan Proses Izin Perceraian Pegawai"}
        ]},
      ]},
      {"kode":"5.03.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"5.03.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"5.03.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"5.03.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"5.03.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"5.03.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"5.03.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"5.03.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"5.03.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"5.03.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"5.03.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"5.03.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"5.03.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"5.03.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"5.03.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"5.03.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"5.03.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"5.03.01.2.06.0006","nama":"Penyediaan Bahan Bacaan dan Peraturan Perundang-undangan"},{"kode":"5.03.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"5.03.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"5.03.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"5.03.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"5.03.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"5.03.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"5.03.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"5.03.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.03.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"}
        ]},
        {"kode":"5.03.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.03.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"5.03.01.2.09.0005","nama":"Pemeliharaan Mebel"},{"kode":"5.03.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
      {"kode":"5.04.02","nama":"PROGRAM PENGEMBANGAN SUMBER DAYA MANUSIA","kegiatan":[
        {"kode":"5.04.02.2.01","nama":"Pengembangan Kompetensi Teknis","sub":[
          {"kode":"5.04.02.2.01.0003","nama":"Penyelenggaraan Pengembangan Kompetensi Teknis Umum, Inti, dan Pilihan bagi Jabatan Administrasi Penyelenggara Urusan Pemerintahan Konkuren, Perangkat Daerah Penunjang, dan Urusan Pemerintahan Umum"}
        ]},
        {"kode":"5.04.02.2.02","nama":"Sertifikasi, Kelembagaan, Pengembangan Kompetensi Manajerial dan Fungsional","sub":[
          {"kode":"5.04.02.2.02.0002","nama":"Pengelolaan Lembaga Sertifikasi Penyelenggara Pemerintahan Dalam Negeri Kabupaten/Kota"},{"kode":"5.04.02.2.02.0003","nama":"Pelaksanaan Sertifikasi Kompetensi di Lingkungan Pemerintah Kabupaten/Kota"},{"kode":"5.04.02.2.02.0007","nama":"Penyelenggaraan Pengembangan Kompetensi bagi Pimpinan Daerah, Jabatan Pimpinan Tinggi, Jabatan Fungsional, Kepemimpinan, dan Prajabatan"},{"kode":"5.04.02.2.02.0008","nama":"Pembinaan, Pengoordinasian, Fasilitasi, Pemantauan, Evaluasi, dan Pelaporan Pelaksanaan Sertifikasi, Pengelolaan Kelembagaan dan Tenaga Pengembang Kompetensi, Pengelolaan Sumber Belajar, dan Kerja Sama, serta Pengembangan Kompetensi Pimpinan Daerah, Jabatan Pimpinan Tinggi, Kepemimpinan, dan Prajabatan"}
        ]},
      ]},
    ]
  },
  "Badan Riset dan Inovasi Daerah": {
    "program": [
      {"kode":"5.05.02","nama":"PROGRAM PENELITIAN DAN PENGEMBANGAN DAERAH","kegiatan":[
        {"kode":"5.05.02.2.02","nama":"Penelitian dan Pengembangan Bidang Sosial dan Kependudukan","sub":[
          {"kode":"5.05.02.2.02.0005","nama":"Penelitian dan Pengembangan Pariwisata"},{"kode":"5.05.02.2.02.0009","nama":"Penelitian dan Pengembangan Tenaga Kerja"}
        ]},
        {"kode":"5.05.02.2.01","nama":"Penelitian dan Pengembangan Bidang Penyelenggaraan Pemerintahan dan Pengkajian Peraturan","sub":[
          {"kode":"5.05.02.2.01.0002","nama":"Fasilitasi, Pelaksanaan dan Evaluasi Penelitian dan Pengembangan Bidang Pemerintahan Umum"}
        ]},
        {"kode":"5.05.02.2.03","nama":"Penelitian dan Pengembangan Bidang Ekonomi dan Pembangunan","sub":[
          {"kode":"5.05.02.2.03.0004","nama":"Penelitian dan Pengembangan Pertanian, Perkebunan dan Pangan"},{"kode":"5.05.02.2.03.0005","nama":"Penelitian dan Pengembangan Kelautan dan Perikanan"},{"kode":"5.05.02.2.03.0007","nama":"Penelitian dan Pengembangan Lingkungan Hidup"},{"kode":"5.05.02.2.03.0009","nama":"Penelitian dan Pengembangan Pekerjaan Umum"}
        ]},
        {"kode":"5.05.02.2.04","nama":"Pengembangan Inovasi dan Teknologi","sub":[
          {"kode":"5.05.02.2.04.0001","nama":"Penelitian, Pengembangan, dan Perekayasaan di Bidang Teknologi dan Inovasi"},{"kode":"5.05.02.2.04.0002","nama":"Uji Coba dan Penerapan Rancang Bangun/Model Replikasi dan Invensi di Bidang Difusi Inovasi dan Penerapan Teknologi"},{"kode":"5.05.02.2.04.0003","nama":"Diseminasi Jenis, Prosedur dan Metode Penyelenggaraan Pemerintahan Daerah yang Bersifat Inovatif"},{"kode":"5.05.02.2.04.0004","nama":"Sosialisasi dan Diseminasi Hasil-Hasil Kelitbangan"},{"kode":"5.05.02.2.04.0005","nama":"Fasilitasi Hak Kekayaan Intelektual"}
        ]},
      ]},
      {"kode":"5.03.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"5.03.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"5.03.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"5.03.01.2.05.0004","nama":"Koordinasi dan Pelaksanaan Sistem Informasi Kepegawaian"},{"kode":"5.03.01.2.05.0009","nama":"Pendidikan dan Pelatihan Pegawai Berdasarkan Tugas dan Fungsi"}
        ]},
        {"kode":"5.03.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"5.03.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"}
        ]},
        {"kode":"5.03.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.03.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
      ]},
      {"kode":"5.05.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"5.05.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"5.05.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"5.05.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"5.05.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"5.05.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"5.05.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"5.05.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"5.05.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"5.05.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"5.05.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"5.05.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"5.05.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"5.05.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"5.05.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"5.05.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"5.05.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"5.05.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"5.05.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"5.05.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"5.05.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"5.05.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"5.05.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"5.05.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.05.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"}
        ]},
        {"kode":"5.05.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"5.05.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"5.05.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"5.05.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Inspektorat": {
    "program": [
      {"kode":"6.01.02","nama":"PROGRAM PENYELENGGARAAN PENGAWASAN","kegiatan":[
        {"kode":"6.01.02.2.01","nama":"Penyelenggaraan Pengawasan Internal","sub":[
          {"kode":"6.01.02.2.01.0001","nama":"Pengawasan Kinerja Pemerintah Daerah"},{"kode":"6.01.02.2.01.0002","nama":"Pengawasan Keuangan Pemerintah Daerah"},{"kode":"6.01.02.2.01.0004","nama":"Reviu Laporan Keuangan"},{"kode":"6.01.02.2.01.0005","nama":"Pengawasan Desa"},{"kode":"6.01.02.2.01.0007","nama":"Monitoring dan Evaluasi Tindak Lanjut Hasil Pemeriksaan BPK RI dan Tindak Lanjut Hasil Pemeriksaan APIP"}
        ]},
        {"kode":"6.01.02.2.02","nama":"Penyelenggaraan Pengawasan dengan Tujuan Tertentu","sub":[
          {"kode":"6.01.02.2.02.0001","nama":"Penanganan Penyelesaian Kerugian  Negara/Daerah"},{"kode":"6.01.02.2.02.0002","nama":"Pengawasan dengan Tujuan Tertentu"}
        ]},
      ]},
      {"kode":"6.01.03","nama":"PROGRAM PERUMUSAN KEBIJAKAN, PENDAMPINGAN DAN ASISTENSI","kegiatan":[
        {"kode":"6.01.03.2.01","nama":"Perumusan Kebijakan Teknis di Bidang Pengawasan dan Fasilitasi Pengawasan","sub":[
          {"kode":"6.01.03.2.01.0001","nama":"Perumusan Kebijakan Teknis di Bidang Pengawasan"}
        ]},
        {"kode":"6.01.03.2.02","nama":"Pendampingan dan Asistensi","sub":[
          {"kode":"6.01.03.2.02.0002","nama":"Pendampingan, Asistensi, Verifikasi, dan Penilaian Reformasi Birokrasi"},{"kode":"6.01.03.2.02.0003","nama":"Koordinasi, Monitoring dan Evaluasi serta Verifikasi Pencegahan dan Pemberantasan Korupsi"},{"kode":"6.01.03.2.02.0004","nama":"Pendampingan, Asistensi dan Verifikasi Penegakan Integritas"}
        ]},
      ]},
      {"kode":"6.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"6.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"6.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"6.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"6.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"6.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"6.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"6.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"6.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"6.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"6.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"6.01.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"},{"kode":"6.01.01.2.05.0009","nama":"Pendidikan dan Pelatihan Pegawai Berdasarkan Tugas dan Fungsi"},{"kode":"6.01.01.2.05.0010","nama":"Sosialisasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"6.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"6.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"6.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"6.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"6.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"6.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"6.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"6.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"6.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"6.01.01.2.06.0011","nama":"Dukungan Pelaksanaan Sistem Pemerintahan Berbasis Elektronik pada SKPD"}
        ]},
        {"kode":"6.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"6.01.01.2.07.0002","nama":"Pengadaan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"6.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"6.01.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"6.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"6.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"6.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"6.01.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"}
        ]},
        {"kode":"6.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"6.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"6.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"6.01.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Komodo": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
        {"kode":"7.01.03.2.02","nama":"Kegiatan Pemberdayaan Kelurahan","sub":[
          {"kode":"7.01.03.2.02.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Kelurahan"},{"kode":"7.01.03.2.02.0004","nama":"Evaluasi Kelurahan"},{"kode":"7.01.03.2.02.0003","nama":"Pemberdayaan Masyarakat di Kelurahan"},{"kode":"7.01.03.2.02.0002","nama":"Pembangunan Sarana dan Prasarana Kelurahan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0004","nama":"Pembinaan Kerukunan Antar Suku dan Intra Suku, Umat Beragama, Ras, dan Golongan Lainnya Guna Mewujudkan Stabilitas Keamanan Lokal, Regional, dan Nasional"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0015","nama":"Fasilitasi Penataan, Pemanfaatan, dan Pendayagunaan Ruang Desa serta Penetapan dan Penegasan Batas Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Boleng": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0001","nama":"Perencanaan Kegiatan Pelayanan kepada Masyarakat di Kecamatan"},{"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Mbeliling": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0003","nama":"Fasilitasi Pengelolaan Keuangan Desa dan Pendayagunaan Aset Desa"},{"kode":"7.01.06.2.01.0007","nama":"Fasilitasi Pelaksanaan Tugas dan Fungsi Badan Permusyawaratan Desa"},{"kode":"7.01.06.2.01.0008","nama":"Rekomendasi Pengangkatan dan Pemberhentian Perangkat Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"7.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Sano Nggoang": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Lembor": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0001","nama":"Perencanaan Kegiatan Pelayanan kepada Masyarakat di Kecamatan"},{"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
        {"kode":"7.01.03.2.02","nama":"Kegiatan Pemberdayaan Kelurahan","sub":[
          {"kode":"7.01.03.2.02.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Kelurahan"},{"kode":"7.01.03.2.02.0003","nama":"Pemberdayaan Masyarakat di Kelurahan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0004","nama":"Pembinaan Kerukunan Antar Suku dan Intra Suku, Umat Beragama, Ras, dan Golongan Lainnya Guna Mewujudkan Stabilitas Keamanan Lokal, Regional, dan Nasional"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0009","nama":"Fasilitasi Sinkronisasi Perencanaan Pembangunan Daerah dengan Pembangunan Desa"},{"kode":"7.01.06.2.01.0011","nama":"Fasilitasi Penyelenggaraan Ketenteraman dan Ketertiban Umum"},{"kode":"7.01.06.2.01.0012","nama":"Fasilitasi Pelaksanaan Tugas, Fungsi, dan Kewajiban Lembaga Kemasyarakatan"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"},{"kode":"7.01.01.2.01.0002","nama":"Koordinasi dan Penyusunan Dokumen RKA-SKPD"},{"kode":"7.01.01.2.01.0004","nama":"Koordinasi dan Penyusunan DPA-SKPD"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"7.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"7.01.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"7.01.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Welak": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0004","nama":"Pembinaan Kerukunan Antar Suku dan Intra Suku, Umat Beragama, Ras, dan Golongan Lainnya Guna Mewujudkan Stabilitas Keamanan Lokal, Regional, dan Nasional"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"7.01.01.2.07.0011","nama":"Pengadaan Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"},{"kode":"7.01.01.2.08.0003","nama":"Penyediaan Jasa Peralatan dan Perlengkapan Kantor"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"}
        ]},
      ]},
    ]
  },
  "Kecamatan Lembor Selatan": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
        {"kode":"7.01.03.2.02","nama":"Kegiatan Pemberdayaan Kelurahan","sub":[
          {"kode":"7.01.03.2.02.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Kelurahan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0004","nama":"Pembinaan Kerukunan Antar Suku dan Intra Suku, Umat Beragama, Ras, dan Golongan Lainnya Guna Mewujudkan Stabilitas Keamanan Lokal, Regional, dan Nasional"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0003","nama":"Fasilitasi Pengelolaan Keuangan Desa dan Pendayagunaan Aset Desa"},{"kode":"7.01.06.2.01.0009","nama":"Fasilitasi Sinkronisasi Perencanaan Pembangunan Daerah dengan Pembangunan Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0010","nama":"Sosialisasi Peraturan Perundang-Undangan"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"}
        ]},
      ]},
    ]
  },
  "Kecamatan Kuwus": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
        {"kode":"7.01.03.2.02","nama":"Kegiatan Pemberdayaan Kelurahan","sub":[
          {"kode":"7.01.03.2.02.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Kelurahan"},{"kode":"7.01.03.2.02.0003","nama":"Pemberdayaan Masyarakat di Kelurahan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0006","nama":"Fasilitasi Pelaksanaan Pemilihan Kepala Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"},{"kode":"7.01.01.2.01.0004","nama":"Koordinasi dan Penyusunan DPA-SKPD"},{"kode":"7.01.01.2.01.0005","nama":"Koordinasi dan Penyusunan Perubahan DPA- SKPD"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"},{"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"7.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"}
        ]},
        {"kode":"7.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"7.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Macang Pacar": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
        {"kode":"7.01.03.2.06","nama":"Pemberdayaan dan Kesejahteraan Keluarga Tingkat Kecamatan dan Kelurahan","sub":[
          {"kode":"7.01.03.2.06.0001","nama":"Pembentukan dan Penumbuhan Karakter Keluarga Melalui Peningkatan Kesadaran Masyarakat akan Pentingnya Penghayatan dan Pengamalan Pancasila dalam Semua Aspek Kehidupan Bermasyarakat, Berbangsa, dan Bernegara"},{"kode":"7.01.03.2.06.0003","nama":"Peningkatan Ketahanan Pangan Keluarga"},{"kode":"7.01.03.2.06.0006","nama":"Peningkatan Kesadaran Keluarga dalam Peningkatan Pendidikan dan Keterampilan untuk Mewujudkan Sumber Daya Manusia yang Berkualitas dan Berdaya Saing"},{"kode":"7.01.03.2.06.0009","nama":"Penumbuhan Kesadaran Keluarga dalam Peningkatan Kualitas Kelestarian Lingkungan Hidup"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0006","nama":"Fasilitasi Pelaksanaan Pemilihan Kepala Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Ndoso": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0003","nama":"Pembinaan Persatuan dan Kesatuan Bangsa"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"},{"kode":"7.01.06.2.01.0006","nama":"Fasilitasi Pelaksanaan Pemilihan Kepala Desa"},{"kode":"7.01.06.2.01.0009","nama":"Fasilitasi Sinkronisasi Perencanaan Pembangunan Daerah dengan Pembangunan Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Kuwus Barat": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0004","nama":"Pembinaan Kerukunan Antar Suku dan Intra Suku, Umat Beragama, Ras, dan Golongan Lainnya Guna Mewujudkan Stabilitas Keamanan Lokal, Regional, dan Nasional"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0005","nama":"Rekonsiliasi dan Penyusunan Laporan Barang Milik Daerah pada SKPD"},{"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"},{"kode":"7.01.01.2.05.0005","nama":"Monitoring, Evaluasi, dan Penilaian Kinerja Pegawai"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"7.01.01.2.07.0001","nama":"Pengadaan Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Kecamatan Pacar": {
    "program": [
      {"kode":"7.01.02","nama":"PROGRAM PENYELENGGARAAN PEMERINTAHAN DAN PELAYANAN PUBLIK","kegiatan":[
        {"kode":"7.01.02.2.01","nama":"Koordinasi Penyelenggaraan Kegiatan  Pemerintahan di Tingkat Kecamatan","sub":[
          {"kode":"7.01.02.2.01.0001","nama":"Koordinasi/Sinergi Perencanaan dan Pelaksanaan Kegiatan Pemerintahan dengan Perangkat Daerah dan Instansi Vertikal Terkait"},{"kode":"7.01.02.2.01.0002","nama":"Peningkatan Efektifitas Kegiatan Pemerintahan di Tingkat Kecamatan"}
        ]},
        {"kode":"7.01.02.2.02","nama":"Penyelenggaraan Urusan Pemerintahan yang Tidak Dilaksanakan oleh Unit Kerja Perangkat Daerah yang Ada di Kecamatan","sub":[
          {"kode":"7.01.02.2.02.0003","nama":"Peningkatan Efektifitas Pelaksanaan Pelayanan kepada Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.03","nama":"PROGRAM PEMBERDAYAAN MASYARAKAT DESA DAN KELURAHAN","kegiatan":[
        {"kode":"7.01.03.2.01","nama":"Koordinasi Kegiatan Pemberdayaan Desa","sub":[
          {"kode":"7.01.03.2.01.0001","nama":"Peningkatan Partisipasi Masyarakat dalam Forum Musyawarah Perencanaan Pembangunan di Desa"},{"kode":"7.01.03.2.01.0003","nama":"Peningkatan Efektifitas Kegiatan Pemberdayaan Masyarakat di Wilayah Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.04","nama":"PROGRAM KOORDINASI KETENTRAMAN DAN KETERTIBAN UMUM","kegiatan":[
        {"kode":"7.01.04.2.01","nama":"Koordinasi Upaya Penyelenggaraan Ketenteraman dan Ketertiban Umum","sub":[
          {"kode":"7.01.04.2.01.0001","nama":"Sinergitas dengan Kepolisian Negara Republik Indonesia, Tentara Nasional Indonesia dan Instansi Vertikal di Wilayah Kecamatan"},{"kode":"7.01.04.2.01.0002","nama":"Harmonisasi Hubungan dengan Tokoh Agama dan Tokoh Masyarakat"}
        ]},
      ]},
      {"kode":"7.01.05","nama":"PROGRAM PENYELENGGARAAN URUSAN PEMERINTAHAN UMUM","kegiatan":[
        {"kode":"7.01.05.2.01","nama":"Penyelenggaraan Urusan Pemerintahan Umum Sesuai Penugasan Kepala Daerah","sub":[
          {"kode":"7.01.05.2.01.0001","nama":"Pembinaan Wawasan Kebangsaan dan Ketahanan Nasional dalam rangka Memantapkan Pengamalan Pancasila, Pelaksanaan Undang-Undang Dasar Negara Republik Indonesia Tahun  1945, Pelestarian Bhinneka Tunggal Ika serta Pemertahanan dan Pemeliharaan Keutuhan Negara Kesatuan Republik Indonesia"},{"kode":"7.01.05.2.01.0004","nama":"Pembinaan Kerukunan Antar Suku dan Intra Suku, Umat Beragama, Ras, dan Golongan Lainnya Guna Mewujudkan Stabilitas Keamanan Lokal, Regional, dan Nasional"},{"kode":"7.01.05.2.01.0005","nama":"Penanganan Konflik Sosial Sesuai Ketentuan Peraturan Perundang-Undangan"},{"kode":"7.01.05.2.01.0008","nama":"Pelaksanaan Tugas Forum Koordinasi Pimpinan di Kecamatan"}
        ]},
      ]},
      {"kode":"7.01.06","nama":"PROGRAM PEMBINAAN DAN PENGAWASAN PEMERINTAHAN DESA","kegiatan":[
        {"kode":"7.01.06.2.01","nama":"Fasilitasi, Rekomendasi dan Koordinasi  Pembinaan dan Pengawasan Pemerintahan Desa","sub":[
          {"kode":"7.01.06.2.01.0001","nama":"Fasilitasi Penyusunan Peraturan Desa dan  Peraturan Kepala Desa"},{"kode":"7.01.06.2.01.0002","nama":"Fasilitasi Administrasi Tata Pemerintahan Desa"}
        ]},
      ]},
      {"kode":"7.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"7.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.01.0002","nama":"Koordinasi dan Penyusunan Dokumen RKA-SKPD"},{"kode":"7.01.01.2.01.0003","nama":"Koordinasi dan Penyusunan Dokumen Perubahan RKA-SKPD"},{"kode":"7.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"7.01.01.2.01.0008","nama":"Penyelenggaraan Walidata Pendukung Statistik Sektoral Daerah"},{"kode":"7.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"7.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"7.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"7.01.01.2.02.0005","nama":"Koordinasi dan Penyusunan Laporan Keuangan Akhir Tahun SKPD"},{"kode":"7.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"7.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"7.01.01.2.05","nama":"Administrasi Kepegawaian Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.05.0003","nama":"Pendataan dan Pengolahan Administrasi Kepegawaian"}
        ]},
        {"kode":"7.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"7.01.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"7.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"7.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"7.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"7.01.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"7.01.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"7.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"7.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"7.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"7.01.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"7.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"7.01.01.2.07.0011","nama":"Pengadaan Sarana dan Prasarana Pendukung Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"7.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"7.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"7.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"7.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"7.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"},{"kode":"7.01.01.2.09.0009","nama":"Pemeliharaan/Rehabilitasi Gedung Kantor dan Bangunan Lainnya"}
        ]},
      ]},
    ]
  },
  "Badan Kesatuan Bangsa dan Politik": {
    "program": [
      {"kode":"8.01.02","nama":"PROGRAM PENGUATAN IDEOLOGI PANCASILA DAN KARAKTER KEBANGSAAN","kegiatan":[
        {"kode":"8.01.02.2.01","nama":"Perumusan Kebijakan Teknis dan Pemantapan Pelaksanaan Bidang Ideologi Pancasila dan Karakter Kebangsaan","sub":[
          {"kode":"8.01.02.2.01.0004","nama":"Pelaksanaan Koordinasi di Bidang Ideologi Wawasan Kebangsaan, Bela Negara, Karakter Bangsa, Pembauran Kebangsaan, Bineka Tunggal Ika dan Sejarah Kebangsaan"},{"kode":"8.01.02.2.01.0008","nama":"Pembentukan Paskibraka"}
        ]},
      ]},
      {"kode":"8.01.03","nama":"PROGRAM PENINGKATAN PERAN PARTAI POLITIK DAN LEMBAGA PENDIDIKAN MELALUI PENDIDIKAN POLITIK DAN PENGEMBANGAN ETIKA SERTA BUDAYA POLITIK","kegiatan":[
        {"kode":"8.01.03.2.01","nama":"Perumusan Kebijakan Teknis dan Pemantapan Pelaksanaan Bidang Pendidikan Politik, Etika Budaya Politik, Peningkatan Demokrasi, Fasilitasi Kelembagaan Pemerintahan, Perwakilan dan Partai Politik, Pemilihan Umum/Pemilihan Umum Kepala Daerah, serta Pemantauan Situasi Politik","sub":[
          {"kode":"8.01.03.2.01.0004","nama":"Pelaksanaan Koordinasi di Bidang Pendidikan Politik, Etika Budaya Politik, Peningkatan Demokrasi, Fasilitasi Kelembagaan Pemerintahan, Perwakilan dan Partai Politik, Pemilihan Umum/Pemilihan Umum Kepala Daerah, serta Pemantauan Situasi Politik di Daerah"},{"kode":"8.01.03.2.01.0005","nama":"Pelaksanaan Monitoring, Evaluasi dan Pelaporan di Bidang Pendidikan Politik, Etika Budaya Politik, Peningkatan Demokrasi, Fasilitasi Kelembagaan Pemerintahan, Perwakilan dan Partai Politik, Pemilihan Umum/Pemilihan Umum Kepala Daerah, serta Pemantauan Situasi Politik di Daerah"}
        ]},
      ]},
      {"kode":"8.01.04","nama":"PROGRAM PEMBERDAYAAN DAN PENGAWASAN ORGANISASI KEMASYARAKATAN","kegiatan":[
        {"kode":"8.01.04.2.01","nama":"Perumusan Kebijakan Teknis dan Pemantapan Pelaksanaan Bidang Pemberdayaan dan Pengawasan Organisasi Kemasyarakatan","sub":[
          {"kode":"8.01.04.2.01.0004","nama":"Pelaksanaan Koordinasi di Bidang Pendaftaran Ormas, Pemberdayaan Ormas, Evaluasi dan Mediasi Sengketa Ormas, Pengawasan Ormas dan Ormas Asing di Daerah"},{"kode":"8.01.04.2.01.0005","nama":"Pelaksanaan Monitoring, Evaluasi dan Pelaporan di Bidang Pendaftaran Ormas, Pemberdayaan Ormas, Evaluasi dan Mediasi Sengketa Ormas, Pengawasan Ormas dan Ormas Asing di Daerah"}
        ]},
      ]},
      {"kode":"8.01.05","nama":"PROGRAM PEMBINAAN DAN PENGEMBANGAN KETAHANAN EKONOMI, SOSIAL, DAN BUDAYA","kegiatan":[
        {"kode":"8.01.05.2.01","nama":"Perumusan Kebijakan Teknis dan Pemantapan Pelaksanaan Bidang Ketahanan Ekonomi, Sosial dan Budaya","sub":[
          {"kode":"8.01.05.2.01.0004","nama":"Pelaksanaan Koordinasi di Bidang Ketahanan Ekonomi, Sosial, Budaya dan Fasilitasi Pencegahan Penyalagunaan Narkotika, Fasilitasi Kerukunan Umat Beragama dan Penghayat Kepercayaan di Daerah"}
        ]},
      ]},
      {"kode":"8.01.06","nama":"PROGRAM PENINGKATAN KEWASPADAAN NASIONAL DAN PENINGKATAN KUALITAS DAN FASILITASI PENANGANAN KONFLIK SOSIAL","kegiatan":[
        {"kode":"8.01.06.2.01","nama":"Perumusan Kebijakan Teknis dan Pelaksanaan Pemantapan Kewaspadaan Nasional dan Penanganan Konflik Sosial","sub":[
          {"kode":"8.01.06.2.01.0004","nama":"Pelaksanaan Koordinasi di Bidang Kewaspadaan Dini, Kerja Sama Intelijen, Pemantauan Orang Asing, Tenaga Kerja Asing dan Lembaga Asing, Kewaspadaan Perbatasan antar Negara, Fasilitasi Kelembagaan Bidang Kewaspadaan, serta Penanganan Konflik di Daerah"},{"kode":"8.01.06.2.01.0005","nama":"Pelaksanaan Monitoring, Evaluasi dan Pelaporan di Bidang Kewaspadaan Dini, Kerja Sama Intelijen, Pemantauan Orang Asing, Tenaga Kerja Asing dan Lembaga Asing, Kewaspadaan Perbatasan antar Negara, Fasilitasi Kelembagaan Bidang Kewaspadaan, serta Penanganan Konflik di Daerah"},{"kode":"8.01.06.2.01.0006","nama":"Pelaksanaan Forum Koordinasi Pimpinan Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"8.01.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"8.01.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"8.01.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"8.01.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"8.01.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"8.01.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"8.01.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"8.01.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"8.01.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"8.01.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"8.01.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"8.01.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"8.01.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"8.01.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"8.01.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"8.01.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"8.01.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"8.01.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"8.01.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"8.01.01.2.07.0009","nama":"Pengadaan Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"8.01.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"8.01.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"8.01.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"8.01.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"8.01.01.2.09.0002","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, Pajak dan Perizinan Kendaraan Dinas Operasional atau Lapangan"},{"kode":"8.01.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
  "Rumah Sakit Umum Daerah Komodo": {
    "program": [
      {"kode":"1.02.02","nama":"PROGRAM PEMENUHAN UPAYA KESEHATAN PERORANGAN DAN UPAYA KESEHATAN MASYARAKAT","kegiatan":[
        {"kode":"1.02.02.2.01","nama":"Penyediaan Fasilitas Pelayanan Kesehatan untuk UKM dan UKP Kewenangan Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.02.2.01.0003","nama":"Pembangunan Fasilitas Kesehatan Lainnya"},{"kode":"1.02.02.2.01.0007","nama":"Pengembangan Fasilitas Kesehatan Lainnya"},{"kode":"1.02.02.2.01.0008","nama":"Rehabilitasi dan Pemeliharaan Rumah Sakit"},{"kode":"1.02.02.2.01.0014","nama":"Pengadaan Alat Kesehatan/Alat Penunjang Medik Fasilitas Pelayanan Kesehatan"},{"kode":"1.02.02.2.01.0020","nama":"Pemeliharaan Rutin dan Berkala Alat Kesehatan/Alat Penunjang Medik Fasilitas Pelayanan Kesehatan"},{"kode":"1.02.02.2.01.0023","nama":"Pengadaan Obat, Bahan Habis Pakai, Bahan Medis Habis Pakai,, Vaksin, Makanan dan Minuman di Fasilitas Kesehatan"}
        ]},
        {"kode":"1.02.02.2.02","nama":"Penyediaan Layanan Kesehatan untuk UKM dan UKP Rujukan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.02.2.02.0015","nama":"Pengelolaan Pelayanan Kesehatan Gizi Masyarakat"},{"kode":"1.02.02.2.02.0017","nama":"Pengelolaan Pelayanan Kesehatan Lingkungan"},{"kode":"1.02.02.2.02.0018","nama":"Pengelolaan Pelayanan Promosi Kesehatan"},{"kode":"1.02.02.2.02.0026","nama":"Pengelolaan Jaminan Kesehatan Masyarakat"},{"kode":"1.02.02.2.02.0032","nama":"Operasional Pelayanan Rumah Sakit"},{"kode":"1.02.02.2.02.0035","nama":"Pelaksanaan Akreditasi Fasilitas Kesehatan di Kabupaten/Kota"}
        ]},
        {"kode":"1.02.02.2.04","nama":"Penerbitan Izin Rumah Sakit Kelas C, D dan Fasilitas Pelayanan Kesehatan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.02.2.04.0003","nama":"Peningkatan Mutu Pelayanan Fasilitas Kesehatan"},{"kode":"1.02.02.2.04.0004","nama":"Penyiapan Perumusan dan Pelaksanaan Pelayanan Kesehatan Rujukan"}
        ]},
      ]},
      {"kode":"1.02.03","nama":"PROGRAM PENINGKATAN KAPASITAS SUMBER DAYA MANUSIA KESEHATAN","kegiatan":[
        {"kode":"1.02.03.2.02","nama":"Perencanaan Kebutuhan dan Pendayagunaan Sumber Daya Manusia Kesehatan untuk UKP dan UKM di Wilayah Kabupaten/Kota","sub":[
          {"kode":"1.02.03.2.02.0002","nama":"Pemenuhan Kebutuhan Sumber Daya Manusia Kesehatan Sesuai Standar"}
        ]},
        {"kode":"1.02.03.2.03","nama":"Pengembangan Mutu dan Peningkatan Kompetensi Teknis Sumber Daya Manusia Kesehatan Tingkat Daerah Kabupaten/Kota","sub":[
          {"kode":"1.02.03.2.03.0001","nama":"Pengembangan Mutu dan Peningkatan Kompetensi Teknis Sumber Daya Manusia Kesehatan Tingkat Daerah Kabupaten/Kota"}
        ]},
      ]},
      {"kode":"1.02.01","nama":"PROGRAM PENUNJANG URUSAN PEMERINTAHAN DAERAH KABUPATEN/KOTA","kegiatan":[
        {"kode":"1.02.01.2.01","nama":"Perencanaan, Penganggaran, dan Evaluasi Kinerja Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.01.0001","nama":"Penyusunan Dokumen Perencanaan Perangkat Daerah"},{"kode":"1.02.01.2.01.0007","nama":"Evaluasi Kinerja Perangkat Daerah"},{"kode":"1.02.01.2.01.0009","nama":"Pelaksanaan Pengumpulan Data Statistik Sektoral Daerah"}
        ]},
        {"kode":"1.02.01.2.02","nama":"Administrasi Keuangan Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.02.0001","nama":"Penyediaan Gaji dan Tunjangan ASN"},{"kode":"1.02.01.2.02.0002","nama":"Penyediaan Administrasi Pelaksanaan Tugas ASN"},{"kode":"1.02.01.2.02.0007","nama":"Koordinasi dan Penyusunan Laporan Keuangan Bulanan/ Triwulanan/ Semesteran SKPD"}
        ]},
        {"kode":"1.02.01.2.03","nama":"Administrasi Barang Milik Daerah pada Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.03.0006","nama":"Penatausahaan Barang Milik Daerah pada SKPD"}
        ]},
        {"kode":"1.02.01.2.06","nama":"Administrasi Umum Perangkat Daerah","sub":[
          {"kode":"1.02.01.2.06.0001","nama":"Penyediaan Komponen Instalasi  Listrik/Penerangan Bangunan Kantor"},{"kode":"1.02.01.2.06.0002","nama":"Penyediaan Peralatan dan Perlengkapan Kantor"},{"kode":"1.02.01.2.06.0003","nama":"Penyediaan Peralatan Rumah Tangga"},{"kode":"1.02.01.2.06.0004","nama":"Penyediaan Bahan Logistik Kantor"},{"kode":"1.02.01.2.06.0005","nama":"Penyediaan Barang Cetakan dan Penggandaan"},{"kode":"1.02.01.2.06.0007","nama":"Penyediaan Bahan/Material"},{"kode":"1.02.01.2.06.0008","nama":"Fasilitasi Kunjungan Tamu"},{"kode":"1.02.01.2.06.0009","nama":"Penyelenggaraan Rapat Koordinasi dan Konsultasi SKPD"},{"kode":"1.02.01.2.06.0010","nama":"Penatausahaan Arsip Dinamis pada SKPD"}
        ]},
        {"kode":"1.02.01.2.07","nama":"Pengadaan Barang Milik Daerah Penunjang Urusan Pemerintah Daerah","sub":[
          {"kode":"1.02.01.2.07.0005","nama":"Pengadaan Mebel"},{"kode":"1.02.01.2.07.0006","nama":"Pengadaan Peralatan dan Mesin Lainnya"},{"kode":"1.02.01.2.07.0010","nama":"Pengadaan Sarana dan Prasarana Gedung Kantor atau Bangunan Lainnya"}
        ]},
        {"kode":"1.02.01.2.08","nama":"Penyediaan Jasa Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.02.01.2.08.0001","nama":"Penyediaan Jasa Surat Menyurat"},{"kode":"1.02.01.2.08.0002","nama":"Penyediaan Jasa Komunikasi, Sumber Daya Air dan Listrik"}
        ]},
        {"kode":"1.02.01.2.09","nama":"Pemeliharaan Barang Milik Daerah Penunjang Urusan Pemerintahan Daerah","sub":[
          {"kode":"1.02.01.2.09.0001","nama":"Penyediaan Jasa Pemeliharaan, Biaya Pemeliharaan, dan Pajak Kendaraan Perorangan Dinas atau Kendaraan Dinas Jabatan"},{"kode":"1.02.01.2.09.0006","nama":"Pemeliharaan Peralatan dan Mesin Lainnya"}
        ]},
      ]},
    ]
  },
};
// ============================================================
// LOOKUP OPD_DATA YANG TOLERAN TERHADAP PERBEDAAN FORMAT
// (spasi ganda, kapitalisasi, spasi di awal/akhir).
// Mencegah "data tidak ditemukan" hanya karena nama OPD
// diketik/disimpan dengan format sedikit berbeda.
// ============================================================
var _OPD_DATA_NORM_INDEX = null;
function _buildOpdDataNormIndex() {
  if (_OPD_DATA_NORM_INDEX) return _OPD_DATA_NORM_INDEX;
  _OPD_DATA_NORM_INDEX = {};
  for (var key in OPD_DATA) {
    if (OPD_DATA.hasOwnProperty(key)) {
      _OPD_DATA_NORM_INDEX[NORM(key)] = key;
    }
  }
  return _OPD_DATA_NORM_INDEX;
}

// Mengembalikan data master OPD, mencoba exact match dulu lalu fallback
// ke pencocokan ternormalisasi (case/spasi-insensitive).
function getOpdMasterData(opd) {
  if (OPD_DATA[opd]) return OPD_DATA[opd];
  var idx = _buildOpdDataNormIndex();
  var realKey = idx[NORM(opd)];
  return realKey ? OPD_DATA[realKey] : null;
}

// Mengembalikan nama OPD persis seperti tertulis di OPD_DATA (key asli),
// berguna untuk menyamakan format nama OPD yang dipakai saat menulis baris baru.
function getOpdCanonicalName(opd) {
  if (OPD_DATA[opd]) return opd;
  var idx = _buildOpdDataNormIndex();
  return idx[NORM(opd)] || opd;
}

// ============================================================
// DIAGNOSTIK: CEK KONSISTENSI NAMA OPD ANTAR SHEET
// Jalankan manual dari editor Apps Script (pilih fungsi ini, klik Run)
// untuk menemukan nama OPD yang "kelihatan sama" tapi beda format
// (spasi ganda, kapitalisasi, dll) antara MR_Users, MR_Program,
// MR_Kegiatan, MR_SubKeg, dan OPD_DATA (master APBD 2026).
// Hasil dicetak ke Logger (Lihat > Log Eksekusi / Ctrl+Enter).
// ============================================================
// ============================================================
// DIAGNOSTIK LENGKAP UNTUK USER TERTENTU — bisa dipanggil dari UI.
// Menunjukkan PERSIS kenapa data tidak muncul untuk OPD yang login.
// ============================================================
function debugDataUntukOPD(opd) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var out = [];
  out.push("=== DIAGNOSTIK DATA UNTUK OPD: \"" + opd + "\" ===");
  out.push("(panjang string: " + String(opd).length + " karakter, NORM: \"" + NORM(opd) + "\")");
  var kodeOpdResmi = getKodeOpdResmi(opd);
  out.push("Kode OPD resmi (Form 3.b Perbup): " + kodeOpdResmi +
    (kodeOpdResmi === "00" ? "  ⚠ TIDAK DITEMUKAN di tabel KODE_OPD_RESMI — kode risiko OPD ini akan memakai fallback '00'!" : "  ✓ ditemukan di tabel resmi"));
  out.push("");

  var sh = ss.getSheetByName(SH_MAS);
  if (!sh) {
    out.push("✗ SHEET '" + SH_MAS + "' TIDAK DITEMUKAN.");
    out.push("  Cek nama sheet di spreadsheet Anda — harus PERSIS '" + SH_MAS + "' (case-sensitive, tanpa spasi tambahan).");
    return out.join("\n");
  }

  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  out.push("✓ Sheet '" + SH_MAS + "' ditemukan: " + (lastRow - 1) + " baris data, " + lastCol + " kolom terisi.");
  out.push("");

  if (lastRow >= 1) {
    var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    out.push("HEADER BARIS 1 (urutan kolom saat ini):");
    header.forEach(function(h, i) {
      out.push("  Kolom " + (i + 1) + " (index " + i + "): \"" + h + "\"");
    });
    out.push("");
  }

  if (lastRow < 2) {
    out.push("⚠ Tidak ada baris data sama sekali (sheet kosong selain header).");
    return out.join("\n");
  }

  // Baca RAW (tanpa normalisasi RS) untuk diagnosis tipe data asli
  var dataRaw = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  // Baca via RS() (sudah dinormalisasi) untuk dibandingkan
  var dataClean = RS(sh, 32);

  var namaOpdUnik = {};
  var cocokNorm = 0, idKosong = 0;
  dataClean.forEach(function(row) {
    if (!S(row[0])) { idKosong++; return; }
    var key = S(row[1]);
    namaOpdUnik[key] = (namaOpdUnik[key] || 0) + 1;
    if (NORM(row[1]) === NORM(opd)) cocokNorm++;
  });

  out.push("RINGKASAN (setelah normalisasi otomatis oleh RS()):");
  out.push("  Total baris dengan ID_Risiko TERISI: " + (dataClean.length - idKosong));
  out.push("  Total baris dengan ID_Risiko KOSONG (diabaikan sistem): " + idKosong);
  out.push("  Baris yang cocok dengan OPD '" + opd + "': " + cocokNorm);
  out.push("");

  out.push("SEMUA NAMA OPD DI KOLOM 'Nama_OPD', dengan jumlah baris:");
  for (var key in namaOpdUnik) {
    var match = (NORM(key) === NORM(opd)) ? "  <-- COCOK dengan OPD login" : "";
    out.push("  \"" + key + "\" (" + key.length + " char) : " + namaOpdUnik[key] + " baris" + match);
  }
  out.push("");

  out.push("CONTOH 3 BARIS PERTAMA — TIPE DATA ASLI DI SHEET (sebelum dinormalisasi):");
  dataRaw.slice(0, 3).forEach(function(row, i) {
    out.push("  --- Baris ke-" + (i + 2) + " ---");
    out.push("    [0] ID_Risiko    = " + JSON.stringify(row[0]) + "  (tipe asli: " + typeof row[0] + (row[0] instanceof Date ? "/Date" : "") + ")");
    out.push("    [1] Nama_OPD     = " + JSON.stringify(row[1]) + "  (tipe asli: " + typeof row[1] + ")");
    out.push("    [2] Tahun        = " + JSON.stringify(row[2]) + "  (tipe asli: " + typeof row[2] + ")");
    out.push("    [3] Jenis_Risiko = " + JSON.stringify(row[3]) + "  (tipe asli: " + typeof row[3] + ")");
    out.push("    [7] Kode_Risiko  = " + JSON.stringify(row[7]) + "  (tipe asli: " + typeof row[7] + ")");
    out.push("    [8] Uraian       = " + JSON.stringify(row[8]) + "  (tipe asli: " + typeof row[8] + ")");
  });
  out.push("");

  if (cocokNorm === 0 && (dataClean.length - idKosong) > 0) {
    out.push("⚠ KESIMPULAN: Ada data di sheet, tapi TIDAK ADA yang nama OPD-nya cocok");
    out.push("  dengan OPD yang sedang login. Bandingkan nama-nama OPD di atas dengan");
    out.push("  OPD login Anda — kemungkinan beda OPD, atau kolom Nama_OPD tergeser.");
  } else if (cocokNorm > 0) {
    out.push("✓ KESIMPULAN: Ditemukan " + cocokNorm + " baris yang cocok dengan OPD login.");
    out.push("  Versi sistem saat ini SUDAH otomatis menormalkan tipe data (Number/Date/Text)");
    out.push("  saat membaca sheet, jadi seharusnya data ini SUDAH terbaca aplikasi.");
    out.push("  Jika masih belum muncul, jalankan perbaikiSemuaDataJadiText() lalu refresh.");
  }

  var hasil = out.join("\n");
  Logger.log(hasil);
  return hasil;
}

// ============================================================
// DIAGNOSTIK: CEK KONSISTENSI NAMA OPD ANTAR SHEET
// Jalankan manual dari editor Apps Script (pilih fungsi ini, klik Run)
// untuk menemukan nama OPD yang "kelihatan sama" tapi beda format
// (spasi ganda, kapitalisasi, dll) antara MR_Users, MR_Program,
// MR_Kegiatan, MR_SubKeg, dan OPD_DATA (master APBD 2026).
// Hasil dicetak ke Logger (Lihat > Log Eksekusi / Ctrl+Enter).
// ============================================================
function diagnostikNamaOPD() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var report = [];

  // Kumpulkan semua varian nama OPD per sheet, dikelompokkan by NORM()
  var groups = {}; // norm -> { variants:Set, sources:{sheetName:[examples]} }

  function tambah(sheetName, namaOPD) {
    namaOPD = S(namaOPD);
    if (!namaOPD) return;
    var key = NORM(namaOPD);
    if (!groups[key]) groups[key] = { variants: {}, sources: {} };
    groups[key].variants[namaOPD] = true;
    if (!groups[key].sources[sheetName]) groups[key].sources[sheetName] = 0;
    groups[key].sources[sheetName]++;
  }

  var su = ss.getSheetByName(SH_USR);
  if (su) RS(su, 4).forEach(function(r) { tambah("MR_Users", r[2]); });

  var sp = ss.getSheetByName(SH_PRG);
  if (sp) RS(sp, 25).forEach(function(r) { tambah("MR_Program", r[1]); });

  var sk = ss.getSheetByName(SH_KEG);
  if (sk) RS(sk, 16).forEach(function(r) { tambah("MR_Kegiatan", r[2]); });

  var ssub = ss.getSheetByName(SH_SUB);
  if (ssub) RS(ssub, 17).forEach(function(r) { tambah("MR_SubKeg", r[3]); });

  var sm = ss.getSheetByName(SH_MAS);
  if (sm) RS(sm, 32).forEach(function(r) { tambah("MR_Master", r[1]); });

  for (var key in OPD_DATA) { tambah("OPD_DATA(master)", key); }

  // Laporkan grup yang punya LEBIH DARI 1 varian penulisan (potensi masalah)
  var bermasalah = [];
  for (var k in groups) {
    var variantList = Object.keys(groups[k].variants);
    if (variantList.length > 1) {
      bermasalah.push({
        varian: variantList,
        sumber: groups[k].sources
      });
    }
  }

  if (bermasalah.length === 0) {
    report.push("✓ TIDAK ADA masalah format nama OPD. Semua nama konsisten antar sheet.");
  } else {
    report.push("⚠ DITEMUKAN " + bermasalah.length + " nama OPD dengan format berbeda-beda:\n");
    bermasalah.forEach(function(b, i) {
      report.push((i + 1) + ". Varian penulisan yang terdeteksi sebagai OPD yang SAMA:");
      b.varian.forEach(function(v) {
        report.push('   - "' + v + '"  (panjang: ' + v.length + ' karakter)');
      });
      report.push("   Muncul di sheet: " + Object.keys(b.sumber).join(", "));
      report.push("");
    });
    report.push("CATATAN: Fungsi loadData/importProgramDariMaster di versi ini sudah");
    report.push("menggunakan NORM() yang otomatis menyamakan varian-varian di atas,");
    report.push("jadi data TETAP akan terbaca. Namun sebaiknya rapikan ke 1 format saja");
    report.push("di sheet MR_Users agar konsisten ke depannya.");
  }

  var hasil = report.join("\n");
  Logger.log(hasil);
  return hasil;
}

// ============================================================
// DIAGNOSTIK: CEK TIPE DATA MENTAH SEL-SEL KUNCI
// Jalankan manual dari editor Apps Script untuk melihat apakah ada sel
// (terutama kolom Kode, Tahun, ID) yang tersimpan sebagai Number/Date
// padahal seharusnya Text — penyebab umum "data ada tapi tidak terbaca"
// sebelum sel diubah manual ke Plain Text.
// ============================================================
// ============================================================
// DIAGNOSTIK: VERIFIKASI KONSISTENSI KODE OPD RESMI
// Mengecek apakah setiap OPD yang punya akun login (MR_Users) sudah
// punya kode resmi di tabel KODE_OPD_RESMI (sesuai Form 3.b Perbup).
// Jika ada OPD yang TIDAK ditemukan, kode risikonya akan jatuh ke "00"
// (fallback), yang HARUS dihindari karena akan membuat banyak OPD
// berbeda berebut prefix kode yang sama.
// ============================================================
// ============================================================
// DIAGNOSTIK: KENAPA GENERATE KODE RISIKO GAGAL MENDETEKSI KODE LAMA
// Mensimulasikan PERSIS logika generateKodeRisiko() langkah demi
// langkah, dan membandingkan prefix yang dicari dengan SEMUA kode
// risiko mentah yang benar-benar ada di MR_Master untuk OPD ini —
// supaya terlihat jelas di mana letak ketidakcocokannya.
// ============================================================
function diagnostikGenerateKode(opd, tingkat, tahun, urusan) {
  var out = [];
  out.push("=== DIAGNOSTIK GENERATE KODE RISIKO ===");
  out.push("Input: opd=\"" + opd + "\", tingkat=\"" + tingkat + "\", tahun=\"" + tahun + "\", urusan=\"" + urusan + "\"");
  out.push("");

  var tingkatNorm = S(tingkat);
  if (["RSP","RSO","ROO"].indexOf(tingkatNorm) === -1) tingkatNorm = "ROO";

  var urusanNorm = S(urusan).replace(/\D/g, "").padStart(2, "0").slice(-2);
  if (["01","02","03","04"].indexOf(urusanNorm) === -1) urusanNorm = "04";

  var opdCode = (tingkatNorm === "RSP") ? "01" : getKodeOpdResmi(opd);
  var thnStr = String(tahun).slice(-2);
  var prefixCari = tingkatNorm + "." + thnStr + "." + urusanNorm + "." + opdCode + ".";

  out.push("Setelah normalisasi:");
  out.push("  tingkat = " + tingkatNorm);
  out.push("  urusan  = " + urusanNorm);
  out.push("  opdCode = " + opdCode + (opdCode === "00" ? "  ⚠ OPD TIDAK ADA DI TABEL KODE_OPD_RESMI!" : ""));
  out.push("  thnStr  = " + thnStr);
  out.push("  PREFIX YANG DICARI = \"" + prefixCari + "\"");
  out.push("");

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_MAS);
  if (!sh) { out.push("Sheet MR_Master tidak ditemukan."); return out.join("\n"); }

  var rows = RS(sh, 32);
  var myOpd = NORM(opd);
  var milikOpdIni = rows.filter(function(r) { return S(r[0]) && NORM(r[1]) === myOpd; });

  out.push("Total risiko di MR_Master milik OPD ini: " + milikOpdIni.length);
  out.push("");
  out.push("SEMUA KODE RISIKO milik OPD ini (kolom Kode_Risiko apa adanya):");

  if (milikOpdIni.length === 0) {
    out.push("  (tidak ada data sama sekali untuk OPD ini)");
  }

  var adaYangCocok = false;
  milikOpdIni.forEach(function(r) {
    var kodeBaris = S(r[7]);
    var kodeNorm = kodeBaris.toUpperCase().replace(/\s+/g, "");
    var prefixNorm = prefixCari.toUpperCase().replace(/\s+/g, "");
    var cocok = kodeNorm.indexOf(prefixNorm) === 0;
    if (cocok) adaYangCocok = true;
    out.push("  \"" + kodeBaris + "\"  (tahun baris: " + S(r[2]) + ", tingkat_kode: " + S(r[27]) + ", kode_urusan: " + S(r[28]) + ")" +
      (cocok ? "  ✓ COCOK dengan prefix" : "  ✗ tidak cocok"));
  });

  out.push("");
  if (adaYangCocok) {
    out.push("✓ KESIMPULAN: Ada kode yang cocok — seharusnya generate kode TIDAK mengembalikan null.");
    out.push("  Jika tetap gagal di aplikasi, kemungkinan parameter yang dikirim dari form");
    out.push("  (Tahun/Tingkat/Urusan) berbeda dari yang dipakai diagnostik ini. Coba jalankan");
    out.push("  ulang fungsi ini dengan nilai PERSIS yang ada di form saat itu.");
  } else {
    out.push("✗ KESIMPULAN: TIDAK ADA kode yang cocok dengan prefix \"" + prefixCari + "\".");
    out.push("  Bandingkan kode-kode di atas dengan prefix yang dicari — perhatikan baik-baik");
    out.push("  bagian Tingkat, Tahun, Urusan, dan Kode OPD apakah benar-benar identik.");
  }

  var hasil = out.join("\n");
  Logger.log(hasil);
  return hasil;
}

function diagnostikKodeOpd() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var su = ss.getSheetByName(SH_USR);
  var out = [];
  out.push("=== VERIFIKASI KODE OPD RESMI (Form 3.b Perbup) ===\n");

  if (!su) { out.push("Sheet MR_Users tidak ditemukan."); return out.join("\n"); }

  var rows = RS(su, 4).filter(function(r) { return S(r[3]) === "OPD"; });
  var bermasalah = [];
  rows.forEach(function(r) {
    var opd = S(r[2]);
    var kode = getKodeOpdResmi(opd);
    if (kode === "00") bermasalah.push(opd);
    out.push("  [" + kode + "] " + opd);
  });

  out.push("\n=== RINGKASAN ===");
  out.push("Total akun OPD: " + rows.length);
  if (bermasalah.length) {
    out.push("⚠ " + bermasalah.length + " OPD TIDAK ditemukan di tabel KODE_OPD_RESMI (kode jatuh ke fallback '00'):");
    bermasalah.forEach(function(o) { out.push("  - " + o); });
    out.push("\nIni perlu diperbaiki di kode (var KODE_OPD_RESMI) agar kode risiko OPD ini unik dan benar.");
  } else {
    out.push("✓ Semua OPD memiliki kode resmi yang valid (tidak ada yang fallback ke '00').");
  }

  var hasil = out.join("\n");
  Logger.log(hasil);
  return hasil;
}

// ============================================================
// DIAGNOSTIK: CEK TIPE DATA MENTAH SEL-SEL KUNCI
// Jalankan manual dari editor Apps Script untuk melihat apakah ada sel
// (terutama kolom Kode, Tahun, ID) yang tersimpan sebagai Number/Date
// padahal seharusnya Text — penyebab umum "data ada tapi tidak terbaca"
// sebelum sel diubah manual ke Plain Text.
// ============================================================
function diagnostikTipeData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var report = [];

  function cekSheet(namaSheet, kolomCek) {
    // kolomCek: [{nama:"Kode_Program", idx:3}, ...] idx berbasis 0
    var sh = ss.getSheetByName(namaSheet);
    if (!sh || sh.getLastRow() < 2) {
      report.push(namaSheet + ": (kosong / tidak ada)");
      return;
    }
    var lastRow = Math.min(sh.getLastRow(), 50); // cek sampel 49 baris pertama saja
    var data = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
    var masalah = [];
    data.forEach(function(row, i) {
      kolomCek.forEach(function(kc) {
        var val = row[kc.idx];
        if (val === "" || val === null || val === undefined) return;
        var tipe = typeof val;
        if (val instanceof Date) tipe = "date";
        if (kc.harus === "text" && tipe !== "string") {
          masalah.push("  Baris " + (i + 2) + ", kolom '" + kc.nama + "': tipe=" + tipe + ", nilai=" + JSON.stringify(val));
        }
      });
    });
    if (masalah.length) {
      report.push(namaSheet + ": " + masalah.length + " sel berpotensi salah format (sampel " + (lastRow - 1) + " baris):");
      report = report.concat(masalah.slice(0, 15)); // batasi 15 baris laporan biar tidak kepanjangan
      if (masalah.length > 15) report.push("  ... dan " + (masalah.length - 15) + " lainnya");
    } else {
      report.push(namaSheet + ": ✓ semua sel kolom kunci sudah Text (sampel " + (lastRow - 1) + " baris diperiksa)");
    }
  }

  cekSheet(SH_PRG, [{nama:"Kode_Program", idx:3, harus:"text"}, {nama:"Nama_Program", idx:4, harus:"text"}]);
  cekSheet(SH_KEG, [{nama:"Kode_Kegiatan", idx:4, harus:"text"}, {nama:"Nama_Kegiatan", idx:5, harus:"text"}]);
  cekSheet(SH_SUB, [{nama:"Kode_SubKeg", idx:5, harus:"text"}, {nama:"Nama_SubKeg", idx:6, harus:"text"}]);
  cekSheet(SH_MAS, [{nama:"Kode_Risiko", idx:7, harus:"text"}]);

  var hasil = report.join("\n");
  Logger.log(hasil);
  return hasil;
}

// ============================================================
// MIGRASI SATU KALI: PISAHKAN STRUKTUR & TARGET TAHUNAN
// Program/Kegiatan/SubKeg lama menyimpan Tahun+Indikator/Target
// tercampur dalam satu baris (1 baris = 1 tahun saja). Migrasi ini
// memecahnya jadi: (1) baris struktur ringkas (nama/kode, dipakai
// lintas tahun), dan (2) baris Target_Tahunan terpisah (mengikuti
// nilai Tahun & Indikator/Target yang SUDAH ADA di data lama — jadi
// TIDAK ADA DATA YANG HILANG, hanya dipindah rapikan).
// AMAN dijalankan berkali-kali — kalau sudah dimigrasi, otomatis
// dilewati (idempotent, dicek dari jumlah kolom header).
// ============================================================
function migrasiStrukturKeTargetTahunan() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hasil = [];
    var tgtSh = ensureSheetTarget_();
    var targetRowsBaru = [];

    // ---- PROGRAM ----
    var shp = ss.getSheetByName(SH_PRG);
    if (shp && shp.getLastColumn() > 4) {
      var oldRows = RS(shp, 25); // format lama: id,opd,tahun,kode,nama,ind1..tgt10
      var seenPrg = {}; var structRows = [];
      oldRows.forEach(function(r) {
        if (!S(r[0])) return;
        var key = NORM(r[1]) + "|" + S(r[3]);
        if (!seenPrg[key]) { seenPrg[key] = true; structRows.push([S(r[0]), S(r[1]), S(r[3]), S(r[4])]); }
        var indArr = [];
        for (var i = 0; i < 10; i++) indArr.push({ ind:S(r[5+i*2]), tgt:S(r[6+i*2]) });
        var adaIsi = indArr.some(function(x){ return x.ind || x.tgt; });
        if (adaIsi) {
          targetRowsBaru.push(["TGT-"+TS()+"-"+Math.floor(Math.random()*10000), S(r[0]), "program", S(r[1]), S(r[2]||"2026")]
            .concat(indArr.reduce(function(a,x){ a.push(x.ind, x.tgt); return a; }, [])));
        }
      });
      shp.clearContents();
      H(shp, ["ID_Program","Nama_OPD","Kode_Program","Nama_Program"]);
      if (structRows.length) shp.getRange(2,1,structRows.length,4).setValues(structRows);
      hasil.push("Program: " + structRows.length + " struktur, " + targetRowsBaru.length + " baris target (sejauh ini).");
    } else {
      hasil.push("Program: sudah dalam format baru, dilewati.");
    }

    // ---- KEGIATAN ----
    var shk = ss.getSheetByName(SH_KEG);
    if (shk && shk.getLastColumn() > 5) {
      var oldRowsK = RS(shk, 16); // format lama: id,id_prg,opd,tahun,kode,nama,ind1..tgt5
      var seenKeg = {}; var structRowsK = []; var cntTgtK = 0;
      oldRowsK.forEach(function(r) {
        if (!S(r[0])) return;
        var key = S(r[1]) + "|" + S(r[4]);
        if (!seenKeg[key]) { seenKeg[key] = true; structRowsK.push([S(r[0]), S(r[1]), S(r[2]), S(r[4]), S(r[5])]); }
        var indArr = [];
        for (var i = 0; i < 5; i++) indArr.push({ ind:S(r[6+i*2]), tgt:S(r[7+i*2]) });
        var adaIsi = indArr.some(function(x){ return x.ind || x.tgt; });
        if (adaIsi) {
          var cols = indArr.reduce(function(a,x){ a.push(x.ind, x.tgt); return a; }, []);
          while (cols.length < 20) cols.push("");
          targetRowsBaru.push(["TGT-"+TS()+"-"+Math.floor(Math.random()*10000), S(r[0]), "kegiatan", S(r[2]), S(r[3]||"2026")].concat(cols));
          cntTgtK++;
        }
      });
      shk.clearContents();
      H(shk, ["ID_Kegiatan","ID_Program","Nama_OPD","Kode_Kegiatan","Nama_Kegiatan"]);
      if (structRowsK.length) shk.getRange(2,1,structRowsK.length,5).setValues(structRowsK);
      hasil.push("Kegiatan: " + structRowsK.length + " struktur, " + cntTgtK + " baris target.");
    } else {
      hasil.push("Kegiatan: sudah dalam format baru, dilewati.");
    }

    // ---- SUB KEGIATAN ----
    var shs = ss.getSheetByName(SH_SUB);
    if (shs && shs.getLastColumn() > 6) {
      var oldRowsS = RS(shs, 17); // format lama: id,id_keg,id_prg,opd,tahun,kode,nama,ind1..tgt5
      var seenSub = {}; var structRowsS = []; var cntTgtS = 0;
      oldRowsS.forEach(function(r) {
        if (!S(r[0])) return;
        var key = S(r[1]) + "|" + S(r[5]);
        if (!seenSub[key]) { seenSub[key] = true; structRowsS.push([S(r[0]), S(r[1]), S(r[2]), S(r[3]), S(r[5]), S(r[6])]); }
        var indArr = [];
        for (var i = 0; i < 5; i++) indArr.push({ ind:S(r[7+i*2]), tgt:S(r[8+i*2]) });
        var adaIsi = indArr.some(function(x){ return x.ind || x.tgt; });
        if (adaIsi) {
          var cols = indArr.reduce(function(a,x){ a.push(x.ind, x.tgt); return a; }, []);
          while (cols.length < 20) cols.push("");
          targetRowsBaru.push(["TGT-"+TS()+"-"+Math.floor(Math.random()*10000), S(r[0]), "subkegiatan", S(r[3]), S(r[4]||"2026")].concat(cols));
          cntTgtS++;
        }
      });
      shs.clearContents();
      H(shs, ["ID_SubKeg","ID_Kegiatan","ID_Program","Nama_OPD","Kode_SubKeg","Nama_SubKeg"]);
      if (structRowsS.length) shs.getRange(2,1,structRowsS.length,6).setValues(structRowsS);
      hasil.push("Sub Kegiatan: " + structRowsS.length + " struktur, " + cntTgtS + " baris target.");
    } else {
      hasil.push("Sub Kegiatan: sudah dalam format baru, dilewati.");
    }

    if (targetRowsBaru.length) {
      tgtSh.getRange(tgtSh.getLastRow()+1, 1, targetRowsBaru.length, 25).setValues(targetRowsBaru);
    }
    hasil.push("Total baris Target_Tahunan baru ditulis: " + targetRowsBaru.length + ".");

    // ---- KONTEKS STRATEGIS ----
    // Format lama: 1 baris = 1 OPD + 1 Tahun (84 kolom, Tujuan/Sasaran/IKU
    // ikut digandakan tiap tahun). Migrasi ini mengelompokkan per OPD,
    // memakai baris TAHUN TERBARU sebagai struktur acuan (Tujuan/Sasaran/
    // IKU/Konteks), dan menyimpan Target IKU + Target Sasaran tiap tahun
    // yang pernah diisi sebagai baris Target_Tahunan_KS terpisah.
    var shks = ss.getSheetByName(SH_KS);
    if (shks && shks.getLastColumn() > 48) {
      var oldKsRows = RS(shks, 84); // format lama, lihat komentar simpanKonteks versi sebelumnya
      var byOpdKs = {};
      oldKsRows.forEach(function(r) {
        if (!S(r[0])) return;
        var opd = S(r[1]);
        if (!byOpdKs[opd]) byOpdKs[opd] = [];
        byOpdKs[opd].push(r);
      });
      var structRowsKs = [];
      var tgtKsRowsBaru = [];
      Object.keys(byOpdKs).forEach(function(opd) {
        var list = byOpdKs[opd].slice().sort(function(a,b){ return S(b[2]).localeCompare(S(a[2])); }); // tahun desc
        var acuan = list[0]; // baris tahun terbaru jadi struktur
        var idBaru = S(acuan[0]);
        // struktur baru: id,opd,periode,urusan,tujuan,sasaranRingkas,
        //   IKU1..10(6-15),konteks(16),timestamp(17),Sasaran1..5(18-22),IndS1_1..5(23-47)
        structRowsKs.push([
          idBaru, opd, S(acuan[3]), S(acuan[4]), S(acuan[5]), S(acuan[6])
        ].concat(acuan.slice(7,17))                 // IKU1..10
         .concat([S(acuan[27]), acuan[28] || new Date()]) // konteks, timestamp
         .concat(acuan.slice(29,34))                 // Sasaran1..5
         .concat(acuan.slice(34,59)));                // IndS1_1..IndS5_5

        list.forEach(function(r) {
          var tgtIku = r.slice(17,27);   // Target IKU1..10
          var tgtSas = r.slice(59,84);   // Tgt S1_1..S5_5
          var adaIsi = tgtIku.concat(tgtSas).some(function(v){ return S(v) !== ""; });
          if (!adaIsi) return;
          var cols = tgtIku.concat(tgtSas);
          while (cols.length < 35) cols.push("");
          tgtKsRowsBaru.push(["TGTKS-"+TS()+"-"+Math.floor(Math.random()*10000), idBaru, opd, S(r[2])].concat(cols));
        });
      });
      shks.clearContents();
      var headerKs = ["ID","Nama_OPD","Periode","Urusan","Tujuan_Strategis","Sasaran_Strategis"];
      for (var hi=1; hi<=10; hi++) headerKs.push("IKU_"+hi);
      headerKs.push("Konteks_Uraian","Timestamp");
      for (var hs=1; hs<=5; hs++) headerKs.push("Sasaran_"+hs);
      for (var hs2=1; hs2<=5; hs2++) for (var hj=1; hj<=5; hj++) headerKs.push("Ind_S"+hs2+"_"+hj);
      shks.getRange(1,1,1,headerKs.length).setValues([headerKs]);
      if (structRowsKs.length) shks.getRange(2,1,structRowsKs.length,48).setValues(structRowsKs);

      if (tgtKsRowsBaru.length) {
        var tgtKsSh = ensureSheetTargetKS_();
        tgtKsSh.getRange(tgtKsSh.getLastRow()+1, 1, tgtKsRowsBaru.length, 39).setValues(tgtKsRowsBaru);
      }
      hasil.push("Konteks Strategis: " + structRowsKs.length + " struktur OPD, " + tgtKsRowsBaru.length + " baris target tahunan.");
    } else {
      hasil.push("Konteks Strategis: sudah dalam format baru, dilewati.");
    }

    SpreadsheetApp.flush();
    return { ok:true, msg: hasil.join(" ") };
  } catch(e) {
    return { ok:false, msg: "Gagal migrasi: " + e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// PERBAIKAN OTOMATIS: PAKSA KOLOM KODE JADI PLAIN TEXT
// Jalankan SEKALI jika diagnostikTipeData() menemukan masalah.
// Ini akan membaca ulang nilai apa adanya (lewat S()) dan menulis
// ulang sebagai text murni, sehingga tidak perlu diubah manual lagi
// di Format > Number > Plain Text untuk tiap sel.
// ============================================================
function perbaikiFormatKodeJadiText() {
  // Alias lama, sekarang memanggil perbaikan menyeluruh (semua kolom semua sheet)
  return perbaikiSemuaDataJadiText();
}

// ============================================================
// PERBAIKAN MENYELURUH: PAKSA SELURUH SHEET JADI PLAIN TEXT
// Jalankan SEKALI dari editor Apps Script (pilih fungsi ini, klik Run)
// jika data sudah ada di spreadsheet tapi tidak terbaca aplikasi,
// dan Anda harus mengubah manual ke "Plain Text" dulu agar terbaca.
//
// Fungsi ini akan:
//  1. Membaca SEMUA sel di SEMUA sheet data (MR_Program, MR_Kegiatan,
//     MR_SubKeg, MR_Konteks, MR_Master, MR_Monitoring, MR_Evaluasi,
//     MR_KodeRisiko) apa adanya (boleh Number/Date/Text campur).
//  2. Menuliskannya kembali sebagai TEKS BERSIH (lewat fungsi S()).
//  3. Mengubah format kolom-kolom tersebut jadi "Plain Text" (@) secara
//     permanen di level spreadsheet, sehingga Google Sheets TIDAK akan
//     lagi menafsirkan ulang isinya sebagai angka/tanggal di masa depan
//     — baik saat ditulis aplikasi maupun saat Anda paste manual.
//
// CATATAN: MR_Users TIDAK ikut diproses oleh fungsi ini karena field
// Password sebaiknya tetap apa adanya; namun secara praktik Username/
// Password/Nama_OPD/Role semuanya text sehingga jarang bermasalah.
// ============================================================
function perbaikiSemuaDataJadiText() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var info = [];

  var semuaSheet = [SH_PRG, SH_KEG, SH_SUB, SH_KS, SH_MAS, SH_MON, SH_EVL, SH_KOD, SH_USR];

  semuaSheet.forEach(function(namaSheet) {
    var sh = ss.getSheetByName(namaSheet);
    if (!sh) { info.push(namaSheet + ": (sheet tidak ada, dilewati)"); return; }
    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) { info.push(namaSheet + ": (kosong, dilewati)"); return; }

    var numRows = lastRow - 1;
    var range = sh.getRange(2, 1, numRows, lastCol);
    var data = range.getValues();
    var changed = 0;

    for (var i = 0; i < data.length; i++) {
      for (var j = 0; j < data[i].length; j++) {
        var before = data[i][j];
        var after = S(before);
        // Bandingkan representasi string mentah vs hasil normalisasi S()
        var beforeStr = (before instanceof Date) ? before.toString() : String(before);
        if (beforeStr !== after) changed++;
        data[i][j] = after;
      }
    }

    // Tulis ulang sebagai teks bersih
    range.setValues(data);
    // Paksa format SELURUH kolom (1 sampai lastCol) jadi Plain Text secara
    // permanen, termasuk baris-baris kosong di bawahnya untuk antisipasi
    // input manual/paste di masa depan (sampai baris 2000).
    var formatRows = Math.max(numRows, 2000 - 1);
    sh.getRange(2, 1, formatRows, lastCol).setNumberFormat("@");

    info.push(namaSheet + ": " + changed + " sel dirapikan jadi teks bersih, " +
               lastCol + " kolom diformat Plain Text permanen (s.d. baris " + (formatRows + 1) + ").");
  });

  SpreadsheetApp.flush();
  var hasil = "=== PERBAIKAN FORMAT SELESAI ===\n\n" + info.join("\n") +
    "\n\nSemua sheet sekarang berformat Plain Text. Silakan muat ulang aplikasi (refresh browser).";
  Logger.log(hasil);
  return hasil;
}

// ============================================================
// PERBAIKI KODE RISIKO YANG SUDAH SALAH FORMAT (kode urusan kehilangan
// leading zero, mis. "ROO.27.4.04.01" yang seharusnya "ROO.27.04.04.01").
// Ini terjadi pada baris yang ditulis SEBELUM perbaikan padding urusan
// diterapkan (termasuk hasil carry-over dari versi sebelumnya). Jalankan
// SEKALI untuk memperbaiki data lama; data baru sudah otomatis benar.
//
// Cara kerja: parse tiap Kode_Risiko di MR_Master, jika segmen urusan
// (segmen ke-3, setelah Tingkat dan Tahun) cuma 1 digit, sisipkan "0"
// di depannya. Kolom Kode_Urusan (terpisah) juga dirapikan jadi 2 digit.
// ============================================================
function perbaikiKodeUrusanSalahFormat() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sm = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MAS);
    if (!sm) { lock.releaseLock(); return "Sheet MR_Master tidak ditemukan."; }

    var lastRow = sm.getLastRow();
    if (lastRow < 2) { lock.releaseLock(); return "Tidak ada data."; }

    var numCols = sm.getLastColumn();
    var range = sm.getRange(2, 1, lastRow - 1, numCols);
    var data = range.getValues();
    var diperbaiki = [];

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var kodeAsli = String(row[7] || "").trim(); // Kode_Risiko, kolom index 7
      if (!kodeAsli) continue;

      var parts = kodeAsli.split(".");
      // Format valid: [Tingkat, Tahun, Urusan, OPD, Urutan] = 5 bagian
      // atau [Tingkat, Tahun, Urusan, Urutan] = 4 bagian (kode lama RSP)
      var berubah = false;
      if (parts.length === 5 || parts.length === 4) {
        var idxUrusan = 2; // selalu segmen ke-3 (index 2)
        if (parts[idxUrusan] && parts[idxUrusan].length === 1 && /^\d$/.test(parts[idxUrusan])) {
          parts[idxUrusan] = "0" + parts[idxUrusan];
          berubah = true;
        }
        // Rapikan juga segmen urutan terakhir jadi minimal 2 digit jika kurang
        var idxUrutan = parts.length - 1;
        if (parts[idxUrutan] && /^\d+$/.test(parts[idxUrutan]) && parts[idxUrutan].length === 1) {
          parts[idxUrutan] = "0" + parts[idxUrutan];
          berubah = true;
        }
      }

      if (berubah) {
        var kodeBaru = parts.join(".");
        row[7] = kodeBaru;
        diperbaiki.push(kodeAsli + "  ->  " + kodeBaru);
      }

      // Rapikan juga kolom Kode_Urusan terpisah (index 28) jadi 2 digit
      var urusanAsli = String(row[28] || "").trim();
      if (urusanAsli && /^\d+$/.test(urusanAsli) && urusanAsli.length === 1) {
        row[28] = "0" + urusanAsli;
      }
    }

    range.setValues(data);
    // Pastikan kolom Kode_Risiko, Tingkat_Kode, Kode_Urusan tetap Plain Text
    sm.getRange(2, 8, lastRow - 1, 1).setNumberFormat("@");
    sm.getRange(2, 28, lastRow - 1, 1).setNumberFormat("@");
    sm.getRange(2, 29, lastRow - 1, 1).setNumberFormat("@");
    SpreadsheetApp.flush();

    var hasil = diperbaiki.length
      ? "Diperbaiki " + diperbaiki.length + " kode risiko:\n" + diperbaiki.join("\n")
      : "Tidak ada kode risiko yang perlu diperbaiki — semua sudah berformat benar.";
    Logger.log(hasil);
    return hasil;
  } catch(e) {
    return "Gagal: " + e.toString();
  } finally {
    try { lock.releaseLock(); } catch(e2) {}
  }
}

// ============================================================
// GENERATE LAPORAN PENGELOLAAN RISIKO SEMESTER (Word/.docx) -- Admin
// Membuat dokumen Word siap unduh, mengikuti garis besar laporan
// semester pengelolaan risiko (Form 12 Lampiran Perbup MR Mabar 2024)
// yang selama ini disusun manual: ringkasan eksekutif, rekapitulasi
// nilai risiko per OPD, dan status pelaksanaan RTP per risiko untuk
// SELURUH OPD se-Kabupaten. Dokumen dibuat sebagai Google Doc
// sementara lalu dikonversi ke .docx (Microsoft Word) dan dikirim ke
// client sebagai base64 supaya bisa langsung diunduh dari browser.
// Google Doc sementara dihapus (trash) setelah konversi agar Drive
// Admin tidak menumpuk file — hasil akhirnya adalah file .docx yang
// diunduh, bukan dokumen yang tersimpan permanen di Drive.
// ============================================================
function generateLaporanSemesterAdmin(tahun, periode) {
  var doc = null;
  try {
    tahun = S(tahun) || String(new Date().getFullYear());
    periode = S(periode) || "I";
    var labelPeriode = (periode === "II") ? "SEMESTER II" : (periode === "Tahunan") ? "TAHUNAN" : "SEMESTER I";

    var rekap   = getRekapSemuaOPD(tahun) || [];
    var tren    = getTrenRisikoKabupaten() || [];
    var dataRtp = getKejadianRTPSemuaOPDAdmin(tahun) || [];

    var thnData = null;
    tren.forEach(function(t){ if (S(t.tahun) === tahun) thnData = t; });

    var totalRisikoRekap = rekap.reduce(function(a,d){ return a + (d.totalRisiko||0); }, 0);

    doc = DocumentApp.create(
      "Laporan Pengelolaan Risiko " + labelPeriode + " Tahun " + tahun +
      " - Kab. Manggarai Barat (" + Utilities.formatDate(new Date(), "GMT+8", "yyyyMMdd_HHmmss") + ")"
    );
    var body = doc.getBody();
    body.setMarginTop(56).setMarginBottom(56).setMarginLeft(70).setMarginRight(70);
    body.setPageWidth(595).setPageHeight(842); // A4

    // ---------- COVER ----------
    var p;
    p = body.appendParagraph("PEMERINTAH KABUPATEN MANGGARAI BARAT");
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); p.editAsText().setBold(true).setFontSize(13);
    p = body.appendParagraph("INSPEKTORAT DAERAH");
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); p.editAsText().setBold(true).setFontSize(13);
    body.appendParagraph("").setSpacingAfter(24);
    p = body.appendParagraph("LAPORAN PENGELOLAAN RISIKO");
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); p.editAsText().setBold(true).setFontSize(17);
    p = body.appendParagraph(labelPeriode + " TAHUN " + tahun);
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); p.editAsText().setBold(true).setFontSize(14);
    body.appendParagraph("").setSpacingAfter(10);
    p = body.appendParagraph("Rekapitulasi Pelaksanaan Pengelolaan Risiko Seluruh Perangkat Daerah");
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); p.editAsText().setFontSize(11).setItalic(true);
    p = body.appendParagraph("Kabupaten Manggarai Barat");
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER); p.editAsText().setFontSize(11).setItalic(true);
    body.appendPageBreak();

    // ---------- A. RINGKASAN EKSEKUTIF ----------
    heading_(body, "A. RINGKASAN EKSEKUTIF");
    body.appendParagraph(
      "Laporan ini menyajikan rekapitulasi pelaksanaan pengelolaan risiko seluruh Perangkat Daerah " +
      "(OPD) di lingkup Pemerintah Kabupaten Manggarai Barat untuk periode " + labelPeriode.toLowerCase() +
      " tahun " + tahun + ", disusun sesuai Peraturan Bupati tentang Pedoman Pengelolaan Risiko di " +
      "lingkungan Pemerintah Kabupaten Manggarai Barat."
    ).editAsText().setFontSize(10);
    body.appendParagraph("");

    var ringkasanRows = [
      ["Total OPD yang Melapor", String(rekap.length)],
      ["Total Risiko Teridentifikasi", String(thnData ? thnData.total : totalRisikoRekap)],
      ["Risiko Sangat Tinggi", String(thnData ? thnData.sangatTinggi : "-")],
      ["Risiko Tinggi", String(thnData ? thnData.tinggi : "-")],
      ["Risiko Sedang", String(thnData ? thnData.sedang : "-")],
      ["Risiko Rendah", String(thnData ? thnData.rendah : "-")],
      ["Risiko Sangat Rendah", String(thnData ? thnData.sangatRendah : "-")],
      ["Rata-rata Skor Risiko Kabupaten", String(thnData ? thnData.rataSkor : "-")]
    ];
    var t1 = body.appendTable(ringkasanRows);
    styleTabelPolos_(t1);
    body.appendParagraph("");

    // ---------- B. REKAPITULASI NILAI RISIKO PER OPD ----------
    heading_(body, "B. REKAPITULASI NILAI RISIKO PER PERANGKAT DAERAH");
    var headerOpd = ["No","Nama OPD","Total\nRisiko","Rata-rata\nStrategis","Rata-rata\nOperasional","Nilai\nTotal","Dimitigasi","Diterima"];
    var rowsOpd = [headerOpd];
    rekap.forEach(function(d,i){
      rowsOpd.push([
        String(i+1), d.nama, String(d.totalRisiko),
        d.rataStrat!=null ? String(d.rataStrat) : "-",
        d.rataOps!=null ? String(d.rataOps) : "-",
        d.rataTotal!=null ? String(d.rataTotal) : "-",
        String((d.siklus&&d.siklus.dimitigasi)||0),
        String((d.siklus&&d.siklus.diterima)||0)
      ]);
    });
    if (rowsOpd.length === 1) rowsOpd.push(["-","Belum ada data OPD yang melapor pada tahun ini.","","","","","",""]);
    var t2 = body.appendTable(rowsOpd);
    styleTabelHeader_(t2);
    body.appendPageBreak();

    // ---------- C. STATUS PELAKSANAAN RTP PER OPD ----------
    heading_(body, "C. STATUS PELAKSANAAN RENCANA TINDAK PENGENDALIAN (RTP)");
    body.appendParagraph(
      "Tabel berikut menyajikan status pelaksanaan Rencana Tindak Pengendalian (RTP) untuk setiap " +
      "risiko yang telah dicatat pelaksanaannya oleh OPD pada periode berjalan, termasuk keterangan/kendala " +
      "yang dihadapi sebagai bahan rencana tindak lanjut (RTL)."
    ).editAsText().setFontSize(10);
    body.appendParagraph("");

    var byOpd = {};
    dataRtp.forEach(function(r){ (byOpd[r.opd] = byOpd[r.opd] || []).push(r); });
    var opdNames = Object.keys(byOpd).sort();

    if (!opdNames.length) {
      var pk = body.appendParagraph("Belum ada data pelaksanaan RTP yang tercatat oleh OPD manapun pada periode ini.");
      pk.editAsText().setItalic(true).setFontSize(10);
    } else {
      opdNames.forEach(function(opdName, idx){
        var pOpd = body.appendParagraph((idx+1) + ". " + opdName);
        pOpd.editAsText().setBold(true).setFontSize(11);
        var head = ["No","Kode","Uraian Risiko","RTP","Rencana","Realisasi","Status\nEfektivitas","Keterangan /\nKendala"];
        var rows = [head];
        byOpd[opdName].forEach(function(r,i){
          rows.push([
            String(i+1), r.kode||"-", r.uraian||"-", r.rtp||"-",
            r.rencanaWaktu||"-", r.realisasiWaktu||"-",
            r.statusEfektivitas||"-", r.keterangan||"-"
          ]);
        });
        var t3 = body.appendTable(rows);
        styleTabelHeader_(t3);
        body.appendParagraph("");
      });
    }

    body.appendPageBreak();

    // ---------- D. PENUTUP ----------
    heading_(body, "D. PENUTUP");
    body.appendParagraph(
      "Demikian Laporan Pengelolaan Risiko " + labelPeriode.toLowerCase() + " tahun " + tahun +
      " ini disusun sebagai bahan evaluasi dan tindak lanjut bagi seluruh Perangkat Daerah, serta " +
      "bahan pemantauan oleh Inspektorat Daerah selaku Aparat Pengawasan Intern Pemerintah (APIP) " +
      "Kabupaten Manggarai Barat."
    ).editAsText().setFontSize(10);

    body.appendParagraph("").setSpacingAfter(6);
    var tglTtd = Utilities.formatDate(new Date(), "GMT+8", "dd MMMM yyyy");
    var pTtd = body.appendParagraph("Labuan Bajo, " + tglTtd);
    pTtd.setAlignment(DocumentApp.HorizontalAlignment.RIGHT); pTtd.editAsText().setFontSize(10);
    var pJab = body.appendParagraph("Inspektur Kabupaten Manggarai Barat");
    pJab.setAlignment(DocumentApp.HorizontalAlignment.RIGHT); pJab.editAsText().setFontSize(10);
    for (var s=0; s<3; s++) {
      body.appendParagraph("").setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    }
    var pGaris = body.appendParagraph("________________________________");
    pGaris.setAlignment(DocumentApp.HorizontalAlignment.RIGHT); pGaris.editAsText().setFontSize(10);
    var pNip = body.appendParagraph("NIP.");
    pNip.setAlignment(DocumentApp.HorizontalAlignment.RIGHT); pNip.editAsText().setFontSize(10);

    doc.saveAndClose();

    var docId = doc.getId();
    var fileName = "Laporan Pengelolaan Risiko " + labelPeriode + " Tahun " + tahun + " - Kab. Manggarai Barat.docx";

    // Konversi ke .docx via export URL Google Docs langsung, BUKAN
    // file.getAs(MimeType.MICROSOFT_WORD) -- getAs() kadang gagal dengan
    // pesan "conversion not supported" untuk dokumen yang baru saja
    // dibuat/disimpan (dikenal sebagai bug lama Apps Script). Export URL
    // + token OAuth milik user yang sedang login jauh lebih andal.
    var exportUrl = "https://docs.google.com/feeds/download/documents/export/Export?id=" + docId + "&exportFormat=docx";
    var resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) {
      throw new Error("Gagal mengonversi dokumen ke .docx (HTTP " + resp.getResponseCode() + ").");
    }
    var docxBlob = resp.getBlob().setName(fileName);
    var b64 = Utilities.base64Encode(docxBlob.getBytes());

    try { DriveApp.getFileById(docId).setTrashed(true); } catch(eTrash) {}

    return { ok: true, fileName: fileName, base64: b64 };
  } catch(e) {
    try { if (doc) DriveApp.getFileById(doc.getId()).setTrashed(true); } catch(eCleanup) {}
    return { ok: false, msg: "Gagal membuat laporan: " + e.message };
  }
}

function heading_(body, text) {
  var p = body.appendParagraph(text);
  p.editAsText().setBold(true).setFontSize(12);
  body.appendParagraph("").setSpacingAfter(2);
  return p;
}

function styleTabelHeader_(table) {
  var header = table.getRow(0);
  for (var c = 0; c < header.getNumCells(); c++) {
    var cell = header.getCell(c);
    cell.setBackgroundColor("#0d2137");
    cell.editAsText().setBold(true).setForegroundColor("#ffffff").setFontSize(8.5);
  }
  for (var r = 1; r < table.getNumRows(); r++) {
    var row = table.getRow(r);
    for (var cc = 0; cc < row.getNumCells(); cc++) {
      row.getCell(cc).editAsText().setFontSize(8.5);
    }
  }
}

function styleTabelPolos_(table) {
  for (var r = 0; r < table.getNumRows(); r++) {
    var row = table.getRow(r);
    row.getCell(0).editAsText().setBold(true).setFontSize(10);
    if (row.getNumCells() > 1) row.getCell(1).editAsText().setFontSize(10);
  }
}

return {H,RS,S,NORM,N,TS,pastikanKolom,HR,generateKodeRisiko,getUrusanOPD,getKodeRisikoList,loginUser,gantiPassword,getDaftarPenggunaAdmin,tambahPenggunaAdmin,ubahPenggunaAdmin,resetPasswordAdmin,hapusPenggunaAdmin,getDaftarOPD,getRekapSemuaOPD,getRisikoSemuaOPD,getAdminDashboardData,getTrenRisikoKabupaten,getKomunikasiSemuaOPDAdmin,getPemantauanSemuaOPDAdmin,getKomunikasiPemantauanSemuaOPD,getKejadianRTPSemuaOPDAdmin,getKonteksStrategisSemuaOPDAdmin,getKonteksOperasionalSemuaOPDAdmin,getKonteksSemuaOPDAdmin,getEvaluasiSemuaOPDAdmin,salinTargetTahunSebelumnya,salinTargetTahunSebelumnyaKS,simpanProgram,hapusProgram,simpanKegiatan,hapusKegiatan,simpanSubKeg,hapusSubKeg,simpanKonteks,simpanRisiko,loadData,getDaftarTahunOPD,simpanKomunikasi,getDaftarKomunikasi,hapusEvaluasi,hapusKomunikasi,simpanPemantauan,getDaftarPemantauan,hapusPemantauan,getDaftarRisiko,getRisikoUntukCarryOver,jalankanCarryOver,updateMonitoring,updateKejadianRTP,updatePenanggungJawabRTP,getRiwayatLintasTahun,simpanEvaluasiRR,terimaResidualTinggi,batalkanResidualTinggi,updateStatusEval,hapusRisiko,getRisikoMangkrak,getMaturitasOPD,getMaturitasSemuaOPD,importProgramDariMaster,cekMasterTersedia,getDaftarOpdMaster,getKodeOpdResmi,getOpdMasterData,getOpdCanonicalName,debugDataUntukOPD,diagnostikNamaOPD,diagnostikGenerateKode,diagnostikKodeOpd,diagnostikTipeData,perbaikiFormatKodeJadiText,perbaikiSemuaDataJadiText,perbaikiKodeUrusanSalahFormat,generateLaporanSemesterAdmin};
}
