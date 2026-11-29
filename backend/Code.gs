/**
 * Backend Code.gs — CikA (Cikali Admin) (versi SUPABASE)
 * UPTD SPF SD Inpres Bira 1
 *
 * Data (surat keluar, surat masuk, pegawai, kategori, pengaturan, template) disimpan di database
 * Supabase (PostgreSQL). Berkas fisik (scan surat, arsip, template .docx)
 * tetap disimpan di Google Drive. Nama fungsi & bentuk datanya sama persis
 * dengan versi Spreadsheet, jadi file Index.html TIDAK perlu diubah.
 *
 * CARA PASANG
 * 1. Supabase: buat proyek > SQL Editor > jalankan seluruh isi supabase_schema.sql.
 * 2. Supabase: Project Settings > API. Salin "Project URL" dan kunci
 *    "service_role" (kunci rahasia / secret key). JANGAN taruh kunci ini di
 *    Index.html atau di dalam kode ini.
 * 3. Apps Script: Project Settings (ikon roda gigi) > Script Properties >
 *    Add script property:
 *        SUPABASE_URL = https://xxxxxxxx.supabase.co
 *        SUPABASE_KEY = (kunci service_role)
 * 4. Ganti isi Code.gs dengan file ini. Buat file HTML bernama "Index"
 *    (persis, tanpa .html) lalu tempel isi Index.html.
 * 5. Project Settings > centang "Show appsscript.json manifest file", lalu
 *    pastikan "runtimeVersion": "V8".
 * 6. Jalankan fungsi setupDatabase sekali dari editor, setujui izin
 *    (Drive & koneksi eksternal). Hasil: koneksi diuji dan data awal dibuat.
 * 7. (Opsional, bila sebelumnya memakai Spreadsheet) jalankan
 *    migrasiDariSpreadsheet SEBELUM membuka aplikasi, agar data lama pindah.
 *    Setelah selesai, fungsi ini boleh dihapus.
 * 7c. SURAT MASUK: jalankan juga supabase_surat_masuk.sql (tabel "surat_masuk").
 * 7b. BIODATA PEGAWAI: di Supabase SQL Editor jalankan supabase_pegawai.sql
 *    (membuat tabel "pegawai"). Tanpa ini, setupDatabase akan melapor tabel belum ada.
 * 8. Deploy > Deployment baru > Aplikasi web (Jalankan sebagai: Saya;
 *    Akses: sesuai kebutuhan). Setelah mengubah kode, pakai
 *    Deploy > Kelola deployment > Edit > Versi baru.
 */

// Folder ID Google Drive untuk Arsip Digital Sekolah
const DRIVE_FOLDER_ID = "1HxNwlIajTaVdH1H-G8GJgrdsdsGvzato";

// Password admin awal (dipakai hanya jika belum pernah diubah lewat aplikasi)
const DEFAULT_ADMIN_PASSWORD = "Myusuf150193";

const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const TEMPLATE_FOLDER_NAME = "Template Word";
const TEMPLATE_MAX_BASE64 = 4500000; // ± 3,3 MB berkas asli

// Hanya untuk migrasiDariSpreadsheet(): isi bila script ini TIDAK terikat ke Spreadsheet lama
const MIGRASI_SPREADSHEET_ID = "";

// Nama tabel di Supabase (harus sama dengan supabase_schema.sql)
const TBL = {
  SURAT: "surat_keluar",
  KAT: "kategori",
  SET: "pengaturan",
  TPL: "template_word",
  PEG: "pegawai",
  MSK: "surat_masuk"
};
const SB_PAGE_SIZE = 1000; // batas baris per permintaan bawaan Supabase

const DEFAULT_KATEGORI = [
  ["cat-1", "421.1", "Surat Keputusan (SK)", 12],
  ["cat-2", "421.2", "Surat Undangan", 45],
  ["cat-3", "421.3", "Surat Tugas / SPPD Guru", 28],
  ["cat-4", "421.4", "Surat Keterangan Siswa", 104],
  ["cat-5", "005", "Surat Edaran Resmi", 8]
];
const DEFAULT_PENGATURAN = [
  ["schoolName", "UPTD SPF SD Inpres Bira 1"],
  ["schoolCode", "SDI-BIRA1"],
  ["template", "{NO}/{KODE}/{SEKOLAH}/{BULAN_ROMAN}/{TAHUN}"],
  ["jabatanTTD", "Kepala Sekolah"],
  ["namaTTD", "M. Yusuf Tasim,S.Pd."],
  ["nipTTD", "19820315 200801 1 012"],
  ["stempelText", "STEMPEL RESMI UPTD SPF SD INPRES BIRA 1"]
];

/**
 * Pintu API untuk front-end yang di-host di GitHub Pages.
 * Hanya fungsi pada daftar di bawah yang boleh dipanggil dari luar.
 * (setupDatabase, diagnosaSupabase, migrasi, dsb. sengaja TIDAK ada di daftar.)
 */
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const API = {
    getInitialData: getInitialData,
    simpanSurat: simpanSurat,
    hapusSurat: hapusSurat,
    editSurat: editSurat,
    simpanKategori: simpanKategori,
    editKategori: editKategori,
    hapusKategori: hapusKategori,
    resetAllCounters: resetAllCounters,
    simpanPengaturan: simpanPengaturan,
    ubahPassword: ubahPassword,
    simpanTemplate: simpanTemplate,
    hapusTemplate: hapusTemplate,
    getTemplates: getTemplates,
    getPegawai: getPegawai,
    simpanPegawai: simpanPegawai,
    simpanSemuaPegawai: simpanSemuaPegawai,
    hapusPegawai: hapusPegawai,
    getSuratMasuk: getSuratMasuk,
    simpanSuratMasuk: simpanSuratMasuk,
    simpanSemuaSuratMasuk: simpanSemuaSuratMasuk,
    hapusSuratMasuk: hapusSuratMasuk
    };
    const fn = String(req.fn || "");
    if (!Object.prototype.hasOwnProperty.call(API, fn)) {
      throw new Error("Fungsi tidak diizinkan: " + fn);
    }
    const args = Array.isArray(req.args) ? req.args : [];
    const result = API[fn].apply(null, args);
    return ContentService.createTextOutput(JSON.stringify({ ok: true, result: result === undefined ? null : result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err && err.message || err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Main Web App Handler
 */
function doGet(e) {
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('CikA (Cikali Admin) - SD Inpres Bira 1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0');
  } catch (err) {
    return HtmlService.createHtmlOutput('<h3>Terjadi kesalahan sistem: ' + err.message + '</h3>');
  }
}

/* ============================================================
 * UTILITAS UMUM
 * ============================================================ */

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function nowIso_() {
  return new Date().toISOString();
}

function s_(v) {
  return (v === null || v === undefined) ? "" : String(v);
}

function enc_(v) {
  return encodeURIComponent(String(v));
}

/** Cek objek Date yang tahan lintas-konteks (instanceof bisa gagal untuk Date dari Spreadsheet). */
function isDate_(v) {
  return Object.prototype.toString.call(v) === "[object Date]";
}

/** Ubah nilai apa pun menjadi "yyyy-MM-dd" yang valid, atau null bila tidak valid/kosong. */
function toDate_(v) {
  if (isDate_(v)) {
    return isNaN(v.getTime()) ? null : Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v === null || v === undefined ? "" : v).trim());
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (d.getFullYear() !== Number(m[1]) || d.getMonth() !== Number(m[2]) - 1 || d.getDate() !== Number(m[3])) return null;
  return m[0];
}

/* ============================================================
 * KLIEN SUPABASE (PostgREST lewat UrlFetchApp)
 * ============================================================ */

function sbConfig_() {
  const p = PropertiesService.getScriptProperties();
  // Bersihkan salah-tempel yang umum: kutip, spasi/baris baru, garis miring akhir, "/rest/v1"
  const url = String(p.getProperty("SUPABASE_URL") || "").replace(/["'\s]/g, "").replace(/\/rest\/v1\/?$/, "").replace(/\/+$/, "");
  const key = String(p.getProperty("SUPABASE_KEY") || "").replace(/["'\s]/g, "");
  if (!url || !key) {
    throw new Error("Supabase belum dikonfigurasi. Isi SUPABASE_URL dan SUPABASE_KEY di Project Settings > Script Properties.");
  }
  return { url: url, key: key };
}

function sbError_(code, text) {
  let msg = String(text || "");
  let pg = "";
  try {
    const j = JSON.parse(text);
    msg = j.message || j.msg || j.error_description || j.error || msg;
    pg = j.code ? String(j.code) : "";
  } catch (e) { /* bukan JSON */ }

  let friendly = msg;
  if (pg === "42501") {
    friendly = "Izin tabel di Supabase belum diberikan ke service_role. Jalankan bagian GRANT di akhir supabase_schema.sql. (" + msg + ")";
  } else if (code === 401 || code === 403) {
    friendly = "Akses ke Supabase ditolak (HTTP " + code + (pg ? ", kode " + pg : "") + "). Jalankan fungsi diagnosaSupabase untuk melihat penyebabnya. Pesan server: " + msg;
  } else if (pg === "PGRST205" || pg === "42P01") {
    friendly = "Tabel Supabase belum dibuat. Jalankan supabase_schema.sql di SQL Editor. (" + msg + ")";
  } else if (pg === "23505") {
    friendly = "Data duplikat: " + msg;
  }
  const err = new Error(friendly);
  err.pgCode = pg;
  err.httpCode = code;
  return err;
}

/**
 * Permintaan dasar ke Supabase REST.
 * opts: { body, prefer, headers }
 */
function sbRequest_(method, path, opts) {
  opts = opts || {};
  const cfg = sbConfig_();
  const headers = { apikey: cfg.key, Accept: "application/json" };
  // Kunci format baru (sb_secret_...) bukan JWT: cukup dikirim lewat header apikey.
  if (cfg.key.indexOf("sb_") !== 0) headers.Authorization = "Bearer " + cfg.key;
  if (opts.prefer) headers.Prefer = opts.prefer;
  if (opts.headers) Object.keys(opts.headers).forEach(function (k) { headers[k] = opts.headers[k]; });

  const params = { method: method, headers: headers, muteHttpExceptions: true };
  if (opts.body !== undefined) {
    params.contentType = "application/json";
    params.payload = JSON.stringify(opts.body);
  }

  let res, code;
  for (let attempt = 0; attempt < 3; attempt++) {
    res = UrlFetchApp.fetch(cfg.url + "/rest/v1/" + path, params);
    code = res.getResponseCode();
    const bolehUlang = code === 429 || (code >= 500 && method === "GET");
    if (!bolehUlang) break;
    Utilities.sleep(400 * (attempt + 1));
  }

  const text = res.getContentText();
  if (code >= 200 && code < 300) {
    if (!text) return null;
    try { return JSON.parse(text); } catch (e) { return text; }
  }
  throw sbError_(code, text);
}

function sbSelect_(table, query) {
  return sbRequest_("GET", table + (query ? "?" + query : "")) || [];
}

/** Ambil semua baris (otomatis per halaman). query HARUS memuat order agar urutan stabil. */
function sbSelectAll_(table, query) {
  const out = [];
  let offset = 0;
  while (true) {
    const page = sbSelect_(table, query + "&limit=" + SB_PAGE_SIZE + "&offset=" + offset);
    for (let i = 0; i < page.length; i++) out.push(page[i]);
    if (page.length < SB_PAGE_SIZE) break;
    offset += SB_PAGE_SIZE;
  }
  return out;
}

function sbInsert_(table, rows) {
  return sbRequest_("POST", table, { body: rows, prefer: "return=minimal" });
}

function sbUpsert_(table, rows, conflictCol) {
  return sbRequest_("POST", table + "?on_conflict=" + conflictCol, {
    body: rows,
    prefer: "resolution=merge-duplicates,return=minimal"
  });
}

/** Ubah baris yang cocok filter. Mengembalikan array baris yang diubah (kosong = tidak ada yang cocok). */
function sbPatch_(table, filter, body) {
  return sbRequest_("PATCH", table + "?" + filter, { body: body, prefer: "return=representation" }) || [];
}

/** Hapus baris yang cocok filter. Mengembalikan array baris yang terhapus. */
function sbDelete_(table, filter) {
  return sbRequest_("DELETE", table + "?" + filter, { prefer: "return=representation" }) || [];
}

/* ============================================================
 * SETUP & UJI KONEKSI
 * ============================================================ */

/** Uji koneksi + keberadaan semua tabel. Aman dijalankan berkali-kali. */
function cekKoneksiSupabase() {
  sbConfig_(); // lempar galat jelas bila belum diisi
  const hasil = {};
  Object.keys(TBL).forEach(function (k) {
    try {
      sbSelect_(TBL[k], "select=*&limit=1");
      hasil[TBL[k]] = "OK";
    } catch (e) {
      hasil[TBL[k]] = "GAGAL: " + e.message;
    }
  });
  Logger.log(JSON.stringify(hasil, null, 2));
  return hasil;
}

/**
 * Diagnosa koneksi: jalankan dari editor lalu buka Execution log.
 * Menunjukkan jenis kunci (anon / service_role), kecocokan URL-kunci, dan jawaban asli server.
 */
function diagnosaSupabase() {
  const p = PropertiesService.getScriptProperties();
  const urlMentah = String(p.getProperty("SUPABASE_URL") || "");
  const keyMentah = String(p.getProperty("SUPABASE_KEY") || "");
  const lap = [];
  const info = function (t) { lap.push(t); };

  const url = urlMentah.replace(/["'\s]/g, "").replace(/\/rest\/v1\/?$/, "").replace(/\/+$/, "");
  const key = keyMentah.replace(/["'\s]/g, "");
  const mUrl = /^https:\/\/([a-z0-9]+)\.supabase\.co$/.exec(url);

  if (!urlMentah) info("X SUPABASE_URL kosong.");
  else if (!mUrl) info("X SUPABASE_URL tidak berbentuk https://xxxx.supabase.co -> terbaca: " + url);
  else info("OK URL proyek: " + url);

  let refKunci = "";
  if (!keyMentah) {
    info("X SUPABASE_KEY kosong.");
  } else if (key.indexOf("sb_publishable_") === 0) {
    info("X Ini kunci PUBLISHABLE (publik). Ganti dengan kunci SECRET (sb_secret_...) dari Project Settings > API Keys.");
  } else if (key.indexOf("sb_secret_") === 0) {
    info("OK Jenis kunci: secret (format baru).");
  } else if (key.split(".").length === 3) {
    try {
      const payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(key.split(".")[1])).getDataAsString());
      refKunci = payload.ref || "";
      if (payload.role === "service_role") info("OK Jenis kunci: service_role (format lama).");
      else info("X Kunci ini berperan '" + payload.role + "', BUKAN service_role. Salin kunci service_role.");
      if (mUrl && refKunci && refKunci !== mUrl[1]) {
        info("X Kunci ini milik proyek '" + refKunci + "', sedangkan URL proyek '" + mUrl[1] + "'. Pastikan keduanya dari proyek yang sama.");
      }
    } catch (e) {
      info("X Kunci tampak terpotong/rusak (gagal dibaca). Salin ulang seluruhnya.");
    }
  } else {
    info("X Format SUPABASE_KEY tidak dikenali (panjang " + key.length + "). Salin ulang kunci secara utuh.");
  }

  if (mUrl && key) {
    const headers = { apikey: key };
    if (key.indexOf("sb_") !== 0) headers.Authorization = "Bearer " + key;
    const res = UrlFetchApp.fetch(url + "/rest/v1/kategori?select=id&limit=1", { method: "GET", headers: headers, muteHttpExceptions: true });
    const kode = res.getResponseCode();
    info((kode >= 200 && kode < 300 ? "OK" : "X") + " Tes baca tabel kategori -> HTTP " + kode + " " + res.getContentText().slice(0, 300));
  }

  Logger.log(lap.join("\n"));
  return lap;
}

/** Jalankan SEKALI dari editor: uji koneksi lalu isi data awal bila tabel masih kosong. */
function setupDatabase() {
  const h = cekKoneksiSupabase();
  const bermasalah = Object.keys(h).filter(function (k) { return h[k] !== "OK"; });
  if (bermasalah.length) {
    throw new Error("Koneksi/tabel bermasalah: " + JSON.stringify(h));
  }
  ensureDefaults_();
  return { success: true, message: "Supabase terhubung dan data awal siap.", tabel: h };
}

/** Isi kategori & pengaturan bawaan satu kali saja (bila tabel masih kosong). */
function ensureDefaults_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("DB_SEEDED")) return;

  withLock_(function () {
    if (props.getProperty("DB_SEEDED")) return;

    if (!sbSelect_(TBL.KAT, "select=id&limit=1").length) {
      sbInsert_(TBL.KAT, DEFAULT_KATEGORI.map(function (r) {
        return { id: r[0], kode_klasifikasi: r[1], nama_kategori: r[2], last_no: r[3] };
      }));
    }
    if (!sbSelect_(TBL.SET, "select=kunci&limit=1").length) {
      sbInsert_(TBL.SET, DEFAULT_PENGATURAN.map(function (r) {
        return { kunci: r[0], nilai: r[1] };
      }));
    }
    props.setProperty("DB_SEEDED", "1");
  });
}

/* ============================================================
 * DATA AWAL
 * ============================================================ */
function getInitialData() {
  ensureDefaults_();

  const settings = {};
  sbSelectAll_(TBL.SET, "select=kunci,nilai&order=kunci.asc").forEach(function (r) {
    if (r.kunci) settings[r.kunci] = s_(r.nilai);
  });

  const categories = sbSelectAll_(TBL.KAT, "select=id,kode_klasifikasi,nama_kategori,last_no&order=id.asc")
    .map(function (r) {
      return {
        id: s_(r.id),
        code: s_(r.kode_klasifikasi),
        name: s_(r.nama_kategori),
        lastNo: Number(r.last_no) || 0
      };
    });

  const letters = sbSelectAll_(TBL.SURAT, "select=*&order=created_at.desc,id.desc").map(function (r) {
    return {
      id: s_(r.id),
      noSurat: s_(r.no_surat),
      categoryCode: s_(r.kode_kategori),
      categoryName: s_(r.nama_kategori),
      date: s_(r.tanggal),
      perihal: s_(r.perihal),
      tujuan: s_(r.tujuan),
      keterangan: s_(r.keterangan),
      fileUrl: s_(r.file_url),
      fileName: s_(r.file_name),
      createdAt: s_(r.created_at)
    };
  });

  return {
    success: true,
    settings: settings,
    categories: categories,
    letters: letters
  };
}

/* ============================================================
 * SURAT
 * ============================================================ */

/**
 * Menyimpan surat baru & memperbarui counter kategori.
 * Dipakai juga oleh fitur Berkas Word saat mencatat nomor surat.
 */
function simpanSurat(payload) {
  if (!payload || !payload.noSurat || !payload.catId) {
    throw new Error("Data surat tidak lengkap.");
  }

  return withLock_(function () {
    const noSurat = String(payload.noSurat).trim();
    const pesanGanda = "Nomor surat " + noSurat + " sudah terpakai. Muat ulang halaman untuk mendapat nomor terbaru.";

    // Cegah nomor ganda (mis. dua pengguna menerbitkan nomor yang sama bersamaan)
    const ada = sbSelect_(TBL.SURAT, "select=id&no_surat=eq." + enc_(noSurat) + "&limit=1");
    if (ada.length) throw new Error(pesanGanda);

    let fileUrl = "https://drive.google.com/drive/folders/" + DRIVE_FOLDER_ID;
    const fileName = payload.fileName || "";
    let uploaded = null;

    if (payload.fileBase64) {
      try {
        const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
        const decoded = Utilities.base64Decode(payload.fileBase64);
        const blob = Utilities.newBlob(decoded, payload.fileType || "application/pdf", payload.fileName || "Scan_Surat.pdf");
        uploaded = folder.createFile(blob);
        fileUrl = uploaded.getUrl();
      } catch (e) {
        Logger.log("Error Drive Upload: " + e.message);
      }
    }

    const id = "L-" + Date.now();
    const row = {
      id: id,
      no_surat: noSurat,
      kode_kategori: s_(payload.categoryCode),
      nama_kategori: s_(payload.categoryName),
      tanggal: toDate_(payload.date),
      perihal: s_(payload.perihal),
      tujuan: s_(payload.tujuan),
      keterangan: s_(payload.keterangan),
      file_url: fileUrl,
      file_name: fileName,
      created_at: nowIso_()
    };

    try {
      sbInsert_(TBL.SURAT, [row]);
    } catch (e) {
      if (uploaded) { try { uploaded.setTrashed(true); } catch (x) {} }
      if (e.pgCode === "23505") throw new Error(pesanGanda);
      throw e;
    }

    // Update Last No Kategori (bila gagal, batalkan surat agar nomor tidak "hilang")
    try {
      sbPatch_(TBL.KAT, "id=eq." + enc_(payload.catId), { last_no: Number(payload.newLastNo) || 0 });
    } catch (e) {
      try { sbDelete_(TBL.SURAT, "id=eq." + enc_(id)); } catch (x) {}
      if (uploaded) { try { uploaded.setTrashed(true); } catch (x) {} }
      throw e;
    }

    return { success: true, id: id, fileUrl: fileUrl };
  });
}

/**
 * Menghapus surat berdasarkan ID
 */
function hapusSurat(letterId) {
  return withLock_(function () {
    const dihapus = sbDelete_(TBL.SURAT, "id=eq." + enc_(letterId));
    if (!dihapus.length) throw new Error("Surat tidak ditemukan.");
    return { success: true };
  });
}

/**
 * Edit surat dari halaman Riwayat.
 * data = { noSurat, date ("yyyy-MM-dd"), perihal, tujuan }
 */
function editSurat(letterId, data) {
  return withLock_(function () {
    const id = String(letterId || "").trim();
    if (!id) throw new Error("ID surat tidak valid.");

    data = data || {};
    const noSurat = String(data.noSurat || "").trim().replace(/\s+/g, " ");
    const tanggal = String(data.date || "").trim();
    const perihal = String(data.perihal || "").trim();
    const tujuan = String(data.tujuan || "").trim();

    if (!noSurat || !tanggal || !perihal || !tujuan) {
      throw new Error("Nomor, tanggal, perihal, dan tujuan wajib diisi.");
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) throw new Error("Format tanggal harus yyyy-MM-dd.");
    const tglIso = toDate_(tanggal);
    if (!tglIso) throw new Error("Tanggal tidak valid.");

    const rows = sbSelect_(TBL.SURAT, "select=id,no_surat,kode_kategori&id=eq." + enc_(id) + "&limit=1");
    if (!rows.length) throw new Error("Surat tidak ditemukan.");
    const cur = rows[0];

    // Cegah nomor ganda pada surat lain
    const dup = sbSelect_(TBL.SURAT, "select=id&no_surat=eq." + enc_(noSurat) + "&id=neq." + enc_(id) + "&limit=1");
    if (dup.length) throw new Error("Nomor surat sudah dipakai surat lain (" + String(dup[0].id) + ").");

    const nomorBerubah = String(cur.no_surat).trim() !== noSurat;

    try {
      sbPatch_(TBL.SURAT, "id=eq." + enc_(id), {
        no_surat: noSurat,
        tanggal: tglIso,
        perihal: perihal,
        tujuan: tujuan
      });
    } catch (e) {
      if (e.pgCode === "23505") throw new Error("Nomor surat sudah dipakai surat lain.");
      throw e;
    }

    // Jika angka urut nomor baru melebihi counter tertinggi, counter kategori ikut naik
    if (nomorBerubah) {
      const urut = /^\s*(\d+)/.exec(noSurat);
      if (urut) {
        const n = parseInt(urut[1], 10);
        const kat = sbSelectAll_(TBL.KAT, "select=id,kode_klasifikasi,last_no&order=id.asc");
        let maxNo = 0;
        kat.forEach(function (k) { maxNo = Math.max(maxNo, Number(k.last_no) || 0); });
        if (n > maxNo) {
          const target = kat.filter(function (k) { return String(k.kode_klasifikasi) === String(cur.kode_kategori); })[0];
          if (target) sbPatch_(TBL.KAT, "id=eq." + enc_(target.id), { last_no: n });
        }
      }
    }

    return { success: true, id: id };
  });
}

/* ============================================================
 * KATEGORI
 * ============================================================ */

/**
 * Simpan kategori. Jika payload.id terisi dan ditemukan, baris itu diperbarui
 * (aplikasi memakai fungsi yang sama untuk tambah & edit); jika tidak, kategori baru ditambahkan.
 */
function simpanKategori(payload) {
  if (!payload || !payload.code || !payload.name) {
    throw new Error("Kode dan Nama kategori wajib diisi.");
  }

  return withLock_(function () {
    const lastNo = Number(payload.lastNo) || 0;

    if (payload.id) {
      const diubah = sbPatch_(TBL.KAT, "id=eq." + enc_(payload.id), {
        kode_klasifikasi: String(payload.code),
        nama_kategori: String(payload.name),
        last_no: lastNo
      });
      if (diubah.length) {
        return {
          success: true,
          id: String(payload.id),
          category: { id: String(payload.id), code: payload.code, name: payload.name, lastNo: lastNo }
        };
      }
    }

    // ID unik; bila (sangat jarang) bentrok di milidetik yang sama, coba lagi dengan akhiran acak
    let id = "cat-" + Date.now();
    for (let percobaan = 0; ; percobaan++) {
      try {
        sbInsert_(TBL.KAT, [{
          id: id,
          kode_klasifikasi: String(payload.code),
          nama_kategori: String(payload.name),
          last_no: lastNo
        }]);
        break;
      } catch (e) {
        if (e.pgCode !== "23505" || percobaan >= 2) throw e;
        id = "cat-" + Date.now() + "-" + Math.floor(Math.random() * 1000);
      }
    }
    return {
      success: true,
      id: id,
      category: { id: id, code: payload.code, name: payload.name, lastNo: lastNo }
    };
  });
}

/**
 * Edit kategori (tetap disediakan untuk pemanggilan langsung)
 */
function editKategori(payload) {
  if (!payload || !payload.id || !payload.code || !payload.name) {
    throw new Error("ID, Kode, dan Nama kategori wajib diisi.");
  }
  const res = simpanKategori(payload);
  if (String(res.id) !== String(payload.id)) {
    // id tidak ditemukan sehingga simpanKategori menambah baris baru: batalkan
    hapusKategori(res.id);
    throw new Error("Kategori tidak ditemukan di database.");
  }
  return res;
}

/**
 * Hapus kategori
 */
function hapusKategori(categoryId) {
  if (!categoryId) throw new Error("ID Kategori tidak valid.");

  return withLock_(function () {
    const dihapus = sbDelete_(TBL.KAT, "id=eq." + enc_(categoryId));
    if (!dihapus.length) throw new Error("Kategori tidak ditemukan.");
    return { success: true, id: categoryId };
  });
}

/**
 * Reset semua counter kategori ke 0
 */
function resetAllCounters() {
  return withLock_(function () {
    // Filter wajib ada: Supabase menolak UPDATE tanpa WHERE
    sbPatch_(TBL.KAT, "id=not.is.null", { last_no: 0 });
    return { success: true };
  });
}

/* ============================================================
 * PENGATURAN & PASSWORD ADMIN
 * ============================================================ */

/**
 * Simpan pengaturan sekolah. Kunci yang tidak ikut dikirim (mis. adminPassword)
 * dibiarkan apa adanya.
 */
function simpanPengaturan(payload) {
  payload = payload || {};
  return withLock_(function () {
    const rows = [];
    Object.keys(payload).forEach(function (key) {
      if (key === "adminPassword") return; // password hanya lewat ubahPassword
      rows.push({ kunci: key, nilai: s_(payload[key]) });
    });
    if (rows.length) sbUpsert_(TBL.SET, rows, "kunci");
    return { success: true, settings: payload };
  });
}

/**
 * Ubah password admin. payload = { oldPass, newPass }
 */
function ubahPassword(payload) {
  payload = payload || {};
  const oldPass = String(payload.oldPass || "");
  const newPass = String(payload.newPass || "");
  if (!oldPass || !newPass) throw new Error("Password lama dan baru wajib diisi.");
  if (newPass.length < 6) throw new Error("Password baru minimal 6 karakter.");

  return withLock_(function () {
    const rows = sbSelect_(TBL.SET, "select=kunci,nilai&kunci=eq.adminPassword&limit=1");
    let current = DEFAULT_ADMIN_PASSWORD;
    if (rows.length && s_(rows[0].nilai) !== "") current = s_(rows[0].nilai);

    if (oldPass !== current) throw new Error("Password lama Anda salah!");

    sbUpsert_(TBL.SET, [{ kunci: "adminPassword", nilai: newPass }], "kunci");
    return { success: true, message: "Password Admin berhasil diperbarui!" };
  });
}

/* ============================================================
 * TEMPLATE WORD (.docx berkode; berkas di Google Drive, data di Supabase)
 * ============================================================ */

function templateFolder_() {
  const parent = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const it = parent.getFoldersByName(TEMPLATE_FOLDER_NAME);
  return it.hasNext() ? it.next() : parent.createFolder(TEMPLATE_FOLDER_NAME);
}

function trashDriveFile_(fileId) {
  if (!fileId) return;
  try { DriveApp.getFileById(String(fileId)).setTrashed(true); } catch (e) { /* sudah hilang */ }
}

/**
 * Simpan atau perbarui template. p = { id, name, fileName, codes[], size, uploadedAt, data (base64) }
 */
function simpanTemplate(p) {
  if (!p || !p.id || !p.name || !p.data) throw new Error("Data template tidak lengkap.");
  if (String(p.data).length > TEMPLATE_MAX_BASE64) throw new Error("Ukuran template terlalu besar (maksimal ± 3 MB).");

  return withLock_(function () {
    const lama = sbSelect_(TBL.TPL, "select=id,drive_file_id&id=eq." + enc_(p.id) + "&limit=1");
    if (lama.length) trashDriveFile_(lama[0].drive_file_id);

    const blob = Utilities.newBlob(Utilities.base64Decode(p.data), DOCX_MIME, p.fileName || (p.name + ".docx"));
    const file = templateFolder_().createFile(blob);

    try {
      sbUpsert_(TBL.TPL, [{
        id: String(p.id),
        nama_template: String(p.name),
        nama_file: s_(p.fileName),
        kode: p.codes || [],
        ukuran: Number(p.size) || 0,
        uploaded_at: s_(p.uploadedAt || nowIso_()),
        drive_file_id: file.getId()
      }], "id");
    } catch (e) {
      try { file.setTrashed(true); } catch (x) {}
      throw e;
    }

    return { success: true, id: String(p.id) };
  });
}

/**
 * Hapus template (berkas di Drive dipindah ke Sampah)
 */
function hapusTemplate(id) {
  return withLock_(function () {
    const rows = sbSelect_(TBL.TPL, "select=id,drive_file_id&id=eq." + enc_(id) + "&limit=1");
    if (!rows.length) throw new Error("Template tidak ditemukan.");
    trashDriveFile_(rows[0].drive_file_id);
    sbDelete_(TBL.TPL, "id=eq." + enc_(id));
    return { success: true };
  });
}

/**
 * Pasang template bawaan (SPPD) ke server bila belum pernah dipasang.
 * Dipanggil otomatis oleh getTemplates saat daftar template masih kosong.
 * Jika admin menghapus template ini, tidak dipasang ulang otomatis
 * (jalankan pasangTemplateSPPD dari editor bila ingin memasangnya lagi).
 */
function seedTemplateBawaan_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("TPL_SPPD_SEEDED")) return;
  if (sbSelect_(TBL.TPL, "select=id&limit=1").length) {
    props.setProperty("TPL_SPPD_SEEDED", "1");
    return;
  }
  installTemplateSPPD_();
  props.setProperty("TPL_SPPD_SEEDED", "1");
}

function installTemplateSPPD_() {
  const b64 = TEMPLATE_SPPD_B64.join("");

  const lama = sbSelect_(TBL.TPL, "select=id,drive_file_id&id=eq.TPL-SPPD&limit=1");
  if (lama.length) trashDriveFile_(lama[0].drive_file_id);

  const bytes = Utilities.base64Decode(b64);
  const file = templateFolder_().createFile(Utilities.newBlob(bytes, DOCX_MIME, "SPPD_template_berkode.docx"));

  sbUpsert_(TBL.TPL, [{
    id: "TPL-SPPD",
    nama_template: "SPPD",
    nama_file: "SPPD_template_berkode.docx",
    kode: TEMPLATE_SPPD_CODES,
    ukuran: bytes.length,
    uploaded_at: nowIso_(),
    drive_file_id: file.getId()
  }], "id");
}

/**
 * Jalankan manual dari editor untuk (kembali) memasang template SPPD bawaan di server.
 */
function pasangTemplateSPPD() {
  return withLock_(function () {
    installTemplateSPPD_();
    PropertiesService.getScriptProperties().setProperty("TPL_SPPD_SEEDED", "1");
    return { success: true, message: "Template SPPD terpasang di server." };
  });
}

/**
 * Ambil semua template beserta isi berkasnya (base64) untuk dibuat di browser
 */
function getTemplates() {
  ensureDefaults_();
  withLock_(seedTemplateBawaan_);

  const rows = sbSelectAll_(TBL.TPL, "select=*&order=nama_template.asc,id.asc");
  const list = [];
  rows.forEach(function (r) {
    try {
      const data = Utilities.base64Encode(DriveApp.getFileById(String(r.drive_file_id)).getBlob().getBytes());
      let codes = r.kode;
      if (typeof codes === "string") {
        try { codes = JSON.parse(codes); } catch (e) { codes = []; }
      }
      if (!Array.isArray(codes)) codes = [];
      list.push({
        id: s_(r.id),
        name: s_(r.nama_template),
        fileName: s_(r.nama_file),
        codes: codes,
        size: Number(r.ukuran) || 0,
        uploadedAt: s_(r.uploaded_at),
        data: data
      });
    } catch (e) {
      Logger.log("Template " + r.id + " dilewati: " + e.message);
    }
  });
  return { success: true, templates: list };
}

/* ============================================================
 * BIODATA PEGAWAI
 * Tambah & ubah: bebas. Hapus: wajib password admin (dicek di server).
 * Tabel Supabase: pegawai (lihat supabase_pegawai.sql)
 * ============================================================ */

/** Password admin yang berlaku saat ini (sama dengan logika ubahPassword). */
function adminPasswordSaatIni_() {
  const rows = sbSelect_(TBL.SET, "select=kunci,nilai&kunci=eq.adminPassword&limit=1");
  if (rows.length && s_(rows[0].nilai) !== "") return s_(rows[0].nilai);
  return DEFAULT_ADMIN_PASSWORD;
}

function pegawaiKeObjek_(r) {
  return {
    id: s_(r.id),
    nama: s_(r.nama),
    nip: s_(r.nip),
    jabatan: s_(r.jabatan),
    pangkatGol: s_(r.pangkat_gol),
    createdAt: s_(r.created_at),
    updatedAt: s_(r.updated_at)
  };
}

function pegawaiKeBaris_(p) {
  return {
    id: String(p.id),
    nama: String(p.nama).trim(),
    nip: s_(p.nip).trim(),
    jabatan: String(p.jabatan).trim(),
    pangkat_gol: s_(p.pangkatGol).trim(),
    created_at: p.createdAt ? s_(p.createdAt) : nowIso_(),
    updated_at: p.updatedAt ? s_(p.updatedAt) : null
  };
}

function cekPegawai_(p) {
  if (!p || !p.id || !s_(p.nama).trim() || !s_(p.jabatan).trim()) {
    throw new Error("Nama dan Jabatan pegawai wajib diisi.");
  }
}

function getPegawai() {
  const rows = sbSelectAll_(TBL.PEG, "select=*&order=nama.asc,id.asc");
  return { success: true, pegawai: rows.map(pegawaiKeObjek_) };
}

function simpanPegawai(p) {
  cekPegawai_(p);
  return withLock_(function () {
    const row = pegawaiKeBaris_(p);

    // Cegah NIP ganda (spasi diabaikan)
    const nipKey = row.nip.replace(/\s+/g, "");
    if (nipKey) {
      const semua = sbSelectAll_(TBL.PEG, "select=id,nama,nip&order=id.asc");
      const bentrok = semua.filter(function (x) {
        return String(x.id) !== row.id && s_(x.nip).replace(/\s+/g, "") === nipKey;
      })[0];
      if (bentrok) throw new Error("NIP sudah terdaftar atas nama " + s_(bentrok.nama) + ".");
    }

    // created_at hanya diisi saat baru; saat ubah, jangan menimpa tanggal awal
    const ada = sbSelect_(TBL.PEG, "select=id&id=eq." + enc_(row.id) + "&limit=1");
    if (ada.length) {
      delete row.created_at;
      row.updated_at = nowIso_();
      sbPatch_(TBL.PEG, "id=eq." + enc_(row.id), row);
    } else {
      row.updated_at = null;
      sbInsert_(TBL.PEG, [row]);
    }
    return { success: true, id: row.id };
  });
}

/** Unggah massal (dipakai sekali oleh aplikasi saat tabel masih kosong). */
function simpanSemuaPegawai(list) {
  list = Array.isArray(list) ? list : [];
  return withLock_(function () {
    if (sbSelect_(TBL.PEG, "select=id&limit=1").length) return { success: true, dilewati: true };
    const dipakai = {};
    const rows = [];
    list.forEach(function (p) {
      try { cekPegawai_(p); } catch (e) { return; }
      const r = pegawaiKeBaris_(p);
      const k = r.nip.replace(/\s+/g, "");
      if (k) { if (dipakai[k]) return; dipakai[k] = true; }
      rows.push(r);
    });
    if (rows.length) sbUpsert_(TBL.PEG, rows, "id");
    return { success: true, jumlah: rows.length };
  });
}

/**
 * Hapus pegawai. KHUSUS ADMIN: arg = { id, password }.
 * Password dicocokkan dengan password admin di server, bukan hanya di aplikasi.
 */
function hapusPegawai(arg) {
  arg = arg || {};
  const id = String(arg.id || "").trim();
  if (!id) throw new Error("ID pegawai tidak valid.");
  return withLock_(function () {
    if (String(arg.password || "") !== adminPasswordSaatIni_()) {
      throw new Error("Hanya admin yang boleh menghapus biodata pegawai (password salah).");
    }
    const dihapus = sbDelete_(TBL.PEG, "id=eq." + enc_(id));
    if (!dihapus.length) throw new Error("Pegawai tidak ditemukan.");
    return { success: true };
  });
}

/* ============================================================
 * SURAT MASUK
 * Catat & ubah: bebas. Hapus: wajib password admin (dicek di server).
 * Nomor agenda diberikan server, berulang dari 1 tiap tahun (berdasar tanggal diterima).
 * Tabel Supabase: surat_masuk (lihat supabase_surat_masuk.sql)
 * ============================================================ */

function masukKeObjek_(r) {
  return {
    id: s_(r.id),
    noAgenda: Number(r.no_agenda) || 0,
    noSurat: s_(r.no_surat),
    tglSurat: s_(r.tgl_surat),
    tglTerima: s_(r.tgl_terima),
    asal: s_(r.asal),
    perihal: s_(r.perihal),
    tujuan: s_(r.tujuan),
    keterangan: s_(r.keterangan),
    createdAt: s_(r.created_at),
    updatedAt: s_(r.updated_at)
  };
}

function cekSuratMasuk_(p) {
  if (!p || !p.id) throw new Error("Data surat masuk tidak lengkap.");
  if (!toDate_(p.tglTerima)) throw new Error("Tanggal diterima tidak valid.");
  if (!s_(p.asal).trim() || !s_(p.perihal).trim()) throw new Error("Asal surat dan perihal wajib diisi.");
}

function masukKeBaris_(p) {
  return {
    id: String(p.id),
    no_agenda: Number(p.noAgenda) || 0,
    no_surat: s_(p.noSurat).trim(),
    tgl_surat: toDate_(p.tglSurat),
    tgl_terima: toDate_(p.tglTerima),
    asal: String(p.asal).trim(),
    perihal: String(p.perihal).trim(),
    tujuan: s_(p.tujuan).trim(),
    keterangan: s_(p.keterangan).trim(),
    created_at: p.createdAt ? s_(p.createdAt) : nowIso_(),
    updated_at: p.updatedAt ? s_(p.updatedAt) : null
  };
}

function getSuratMasuk() {
  const rows = sbSelectAll_(TBL.MSK, "select=*&order=tgl_terima.desc,no_agenda.desc,id.desc");
  return { success: true, masuk: rows.map(masukKeObjek_) };
}

function simpanSuratMasuk(p) {
  cekSuratMasuk_(p);
  return withLock_(function () {
    const row = masukKeBaris_(p);
    const ada = sbSelect_(TBL.MSK, "select=id,no_agenda&id=eq." + enc_(row.id) + "&limit=1");

    if (ada.length) {
      // Ubah: nomor agenda & tanggal buat tidak berubah
      row.no_agenda = Number(ada[0].no_agenda) || 0;
      delete row.created_at;
      row.updated_at = nowIso_();
      sbPatch_(TBL.MSK, "id=eq." + enc_(row.id), row);
    } else {
      // Baru: nomor agenda berikutnya pada tahun tanggal diterima
      const thn = row.tgl_terima.slice(0, 4);
      const terakhir = sbSelect_(TBL.MSK,
        "select=no_agenda&tgl_terima=gte." + thn + "-01-01&tgl_terima=lte." + thn + "-12-31&order=no_agenda.desc&limit=1");
      row.no_agenda = (terakhir.length ? Number(terakhir[0].no_agenda) || 0 : 0) + 1;
      row.updated_at = null;
      sbInsert_(TBL.MSK, [row]);
    }
    const item = masukKeObjek_(row);
    if (!item.createdAt) item.createdAt = s_(p.createdAt);
    return { success: true, id: row.id, item: item };
  });
}

/** Unggah massal (sekali, saat tabel masih kosong): nomor agenda dari perangkat dipertahankan. */
function simpanSemuaSuratMasuk(list) {
  list = Array.isArray(list) ? list : [];
  return withLock_(function () {
    if (sbSelect_(TBL.MSK, "select=id&limit=1").length) return { success: true, dilewati: true };
    const rows = [];
    list.forEach(function (p) {
      try { cekSuratMasuk_(p); } catch (e) { return; }
      rows.push(masukKeBaris_(p));
    });
    if (rows.length) sbUpsert_(TBL.MSK, rows, "id");
    return { success: true, jumlah: rows.length };
  });
}

/** Hapus surat masuk. KHUSUS ADMIN: arg = { id, password }. */
function hapusSuratMasuk(arg) {
  arg = arg || {};
  const id = String(arg.id || "").trim();
  if (!id) throw new Error("ID surat masuk tidak valid.");
  return withLock_(function () {
    if (String(arg.password || "") !== adminPasswordSaatIni_()) {
      throw new Error("Hanya admin yang boleh menghapus surat masuk (password salah).");
    }
    const dihapus = sbDelete_(TBL.MSK, "id=eq." + enc_(id));
    if (!dihapus.length) throw new Error("Surat masuk tidak ditemukan.");
    return { success: true };
  });
}

/* ============================================================
 * MIGRASI DATA LAMA: Spreadsheet  ->  Supabase  (jalankan sekali, opsional)
 * Aman diulang: data dengan ID yang sama hanya diperbarui, tidak digandakan.
 * ============================================================ */

function isoOrNow_(v) {
  if (isDate_(v)) return isNaN(v.getTime()) ? nowIso_() : v.toISOString();
  const t = s_(v).trim();
  if (!t) return nowIso_();
  const d = new Date(t);
  return isNaN(d.getTime()) ? nowIso_() : d.toISOString();
}

function jsonArr_(v) {
  if (Array.isArray(v)) return v;
  try {
    const a = JSON.parse(s_(v) || "[]");
    return Array.isArray(a) ? a : [];
  } catch (e) {
    return [];
  }
}

function upsertBertahap_(table, rows, conflictCol, label, report) {
  const rep = { total: rows.length, berhasil: 0, gagal: 0, galat: [] };
  for (let i = 0; i < rows.length; i += 500) {
    const chunk = rows.slice(i, i + 500);
    try {
      sbUpsert_(table, chunk, conflictCol);
      rep.berhasil += chunk.length;
    } catch (e) {
      // Satu baris bermasalah tidak boleh menggagalkan seluruh kelompok
      chunk.forEach(function (row) {
        try {
          sbUpsert_(table, [row], conflictCol);
          rep.berhasil++;
        } catch (e2) {
          rep.gagal++;
          if (rep.galat.length < 10) rep.galat.push(s_(row[conflictCol]) + " -> " + e2.message);
        }
      });
    }
  }
  report[label] = rep;
}

function migrasiDariSpreadsheet() {
  sbConfig_();
  const ss = MIGRASI_SPREADSHEET_ID
    ? SpreadsheetApp.openById(MIGRASI_SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("Script ini tidak terikat ke Spreadsheet. Isi MIGRASI_SPREADSHEET_ID di bagian atas kode.");
  }
  const h = cekKoneksiSupabase();
  Object.keys(h).forEach(function (k) {
    if (h[k] !== "OK") throw new Error("Tabel " + k + " belum siap: " + h[k]);
  });

  const baca = function (nama) {
    const sh = ss.getSheetByName(nama);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getDataRange().getValues().slice(1).filter(function (r) {
      return r[0] !== "" && r[0] !== null && r[0] !== undefined;
    });
  };

  const report = {};

  const kat = baca("Kategori").map(function (r) {
    return { id: s_(r[0]), kode_klasifikasi: s_(r[1]), nama_kategori: s_(r[2]), last_no: parseInt(r[3], 10) || 0 };
  });
  upsertBertahap_(TBL.KAT, kat, "id", "Kategori", report);

  const set = baca("Pengaturan").map(function (r) {
    return { kunci: s_(r[0]), nilai: s_(r[1]) };
  });
  upsertBertahap_(TBL.SET, set, "kunci", "Pengaturan", report);

  const surat = baca("SuratKeluar").map(function (r) {
    return {
      id: s_(r[0]),
      no_surat: s_(r[1]).trim(),
      kode_kategori: s_(r[2]),
      nama_kategori: s_(r[3]),
      tanggal: toDate_(r[4]),
      perihal: s_(r[5]),
      tujuan: s_(r[6]),
      keterangan: s_(r[7]),
      file_url: s_(r[8]),
      file_name: s_(r[9]),
      created_at: isoOrNow_(r[10])
    };
  });
  upsertBertahap_(TBL.SURAT, surat, "id", "SuratKeluar", report);

  const tpl = baca("TemplateWord").map(function (r) {
    return {
      id: s_(r[0]),
      nama_template: s_(r[1]),
      nama_file: s_(r[2]),
      kode: jsonArr_(r[3]),
      ukuran: Number(r[4]) || 0,
      uploaded_at: s_(r[5]),
      drive_file_id: s_(r[6])
    };
  });
  upsertBertahap_(TBL.TPL, tpl, "id", "TemplateWord", report);

  // Data lama sudah masuk: jangan timpa dengan data bawaan
  const props = PropertiesService.getScriptProperties();
  props.setProperty("DB_SEEDED", "1");
  if (tpl.length) props.setProperty("TPL_SPPD_SEEDED", "1");

  Logger.log(JSON.stringify(report, null, 2));
  return { success: true, laporan: report };
}

/* ============================================================
 * DATA TEMPLATE BAWAAN — SPPD (.docx berkode, base64)
 * Jangan diubah manual. Template baru cukup diunggah admin lewat aplikasi.
 * ============================================================ */
const TEMPLATE_SPPD_CODES = ["NOMOR_SURAT", "NAMA", "NIP", "PANGKAT_GOL", "JABATAN", "INSTANSI", "PERIHAL", "TEMPAT_BERANGKAT", "TEMPAT_TUJUAN", "LAMA_PERJALANAN", "TGL_BERANGKAT", "TGL_KEMBALI", "TEMPAT_SURAT", "TGL_SURAT"];
const TEMPLATE_SPPD_B64 = [
  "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"
];