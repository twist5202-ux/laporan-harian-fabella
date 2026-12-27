/*  LAPORAN HARIAN FABELLA - versi 4.5 (Performance Update)
    Data tersimpan di Google Sheet milik klinik. Staf masuk dengan nama dan PIN, tanpa akun Google.
    Jangan ubah file ini untuk mengganti pertanyaan: pakai menu Pertanyaan di dashboard. */
var SHEET_ID = '', ZONA = 'Asia/Jakarta';

// Gunakan ID privat dari Script Properties; instalasi terikat spreadsheet cukup dijalankan sekali.
function idSheet_() {
  var id = SHEET_ID || PropertiesService.getScriptProperties().getProperty('FABELLA_SHEET_ID');
  if (!id) throw new Error('Database belum disiapkan. Jalankan siapkanAwal_ dari editor.');
  return id;
}

function doGet() {
  return HtmlService.createHtmlOutput(HALAMAN).setTitle('Laporan Harian Fabella')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
var BACA_SAJA = ['form', 'dasbor', 'aiExportOptions', 'aiExport', 'customHistory', 'customLayoutGet'];
function api(aksi, token, data) {
  if (BACA_SAJA.indexOf(aksi) >= 0) return jalankan_(aksi, token, data);
  var kunci = LockService.getScriptLock();
  if (!kunci.tryLock(25000)) return JSON.stringify({ ok: false, kode: '', pesan: 'Sedang ramai yang mengirim. Coba lagi beberapa detik lagi.' });
  try { var h = jalankan_(aksi, token, data); SpreadsheetApp.flush(); return h; } finally { kunci.releaseLock(); }
}
// Jalankan sekali dari editor untuk memberi izin dan memeriksa sambungan ke Sheet.
function tesSambungan_() {
  Object.keys(KOLOM).forEach(function (t) { DB._tab(t); });
  Logger.log('Siap. Staf aktif: ' + DB.baca('STAF').filter(function (s) { return s.Aktif === 'Ya'; }).length + ', pertanyaan: ' + DB.baca('PERTANYAAN').length);
}
var DB = {
  _ss: null, _kepala: {},
  _buka: function () { return this._ss || (this._ss = SpreadsheetApp.openById(idSheet_())); },
  _tab: function (n) {
    var s = this._buka().getSheetByName(n);
    if (!s) { s = this._buka().insertSheet(n); s.getRange(1, 1, 1, KOLOM[n].length).setValues([KOLOM[n]]).setFontWeight('bold'); s.setFrozenRows(1); }
    if (!this._kepala[n]) {
      var h = s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0].map(function (x) { return String(x).trim(); });
      KOLOM[n].forEach(function (k) { if (h.indexOf(k) < 0) { s.getRange(1, h.length + 1).setValue(k); h.push(k); } });
      this._kepala[n] = h;
    }
    return s;
  },
  _isi: function (x) { return x instanceof Date ? Utilities.formatDate(x, ZONA, 'yyyy-MM-dd') : String(x == null ? '' : x).trim(); },
  _aman: function (x) { x = String(x == null ? '' : x); return /^[=+\-@']/.test(x) ? "'" + x : x; },
  _objek: function (h, v, r) { var o = { _r: r }, k = this; h.forEach(function (n, i) { if (n) o[n] = k._isi(v[i]); }); return o; },
  _baris: function (n, awal, jumlah, tab) {
    if (jumlah < 1) return [];
    var s = tab || this._tab(n), h = this._kepala[n], k = this;
    return s.getRange(awal, 1, jumlah, h.length).getValues().map(function (v, i) { return k._objek(h, v, awal + i); }).filter(function (o) { return o[KOLOM[n][0]] !== ''; });
  },
  baca: function (n) { var s = this._tab(n); return this._baris(n, 2, s.getLastRow() - 1, s); },
  // Hanya membaca blok baris yang memuat rentang tanggal, supaya tetap cepat setelah bertahun-tahun.
  bacaLaporan: function (dari, sampai) {
    var s = this._tab('LAPORAN'), n = s.getLastRow() - 1, k = this; if (n < 1) return [];
    // Wide queries on a bounded sheet avoid a separate date-column round trip.
    // A filter still runs on every row; no assumption about ordering or continuous dates.
    if (tglSah_(dari) && tglSah_(sampai) && dari <= hariLalu_(sampai, 59) && n <= 3500 && n * this._kepala.LAPORAN.length <= 70000) {
      return this._baris('LAPORAN', 2, n, s).filter(function (o) { return o.Tanggal >= dari && o.Tanggal <= sampai; });
    }
    var kol = this._kepala.LAPORAN.indexOf('Tanggal') + 1, t = s.getRange(2, kol, n, 1).getValues(), a = -1, b = -1;
    t.forEach(function (x, i) { var d = k._isi(x[0]); if (d >= dari && d <= sampai) { if (a < 0) a = i; b = i; } });
    return a < 0 ? [] : this._baris('LAPORAN', a + 2, b - a + 1, s).filter(function (o) { return o.Tanggal >= dari && o.Tanggal <= sampai; });
  },
  cariLaporan: function (id) {
    var s = this._tab('LAPORAN'), n = s.getLastRow() - 1; if (n < 1) return null;
    var t = s.getRange(2, this._kepala.LAPORAN.indexOf('ID') + 1, n, 1).getValues();
    for (var i = n - 1; i >= 0; i--) if (String(t[i][0]) === String(id)) return this._baris('LAPORAN', i + 2, 1, s)[0];
    return null;
  },
  tambah: function (n, o) {
    var s = this._tab(n), h = this._kepala[n], k = this, r = s.getLastRow() + 1;
    if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 200);
    s.getRange(r, 1, 1, h.length).setNumberFormat('@').setValues([h.map(function (c) { return k._aman(o[c]); })]);
  },
  ubah: function (n, r, o) {
    var s = this._tab(n), h = this._kepala[n], k = this, g = s.getRange(r, 1, 1, h.length), v = g.getValues()[0];
    g.setNumberFormat('@').setValues([h.map(function (c, i) { return k._aman(o[c] === undefined ? k._isi(v[i]) : o[c]); })]);
  },
  kini: function () { var d = new Date(); return { tgl: Utilities.formatDate(d, ZONA, 'yyyy-MM-dd'), jam: Utilities.formatDate(d, ZONA, 'HH:mm') }; },
  kunciPin: function (nama, pin) {
    var p = PropertiesService.getScriptProperties(), rahasia = p.getProperty('FABELLA_PIN_PEPPER');
    if (!rahasia) { rahasia = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('FABELLA_PIN_PEPPER', rahasia); }
    return 'h1:' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(nama + ':' + pin, rahasia));
  },
  cocokPin: function (u, pin) { return /^h1:/.test(u.PIN) ? u.PIN === this.kunciPin(u.Nama, pin) : u.PIN === pin; },
  pinAcak: function () { var p; do { p = String(100000 + parseInt(Utilities.getUuid().slice(0,8),16) % 900000); } while (/^(\d)\1+$/.test(p) || p === '123456'); return p; },
  buatSesi: function (u) { var t = Utilities.getUuid() + Utilities.getUuid(); CacheService.getScriptCache().put('sesi:' + t, JSON.stringify({nama:u.Nama,pin:u.PIN}), JAM_SESI * 3600); return t; },
  sesi: function (t) { try { return JSON.parse(t ? CacheService.getScriptCache().get('sesi:' + String(t).slice(0, 100)) : null); } catch(e) { return null; } },
  hapusSesi: function (t) { CacheService.getScriptCache().remove('sesi:' + String(t).slice(0,100)); },
  ingat: function (k) { return CacheService.getScriptCache().get(k); },
  simpanIngat: function (k, v, detik) { CacheService.getScriptCache().put(k, String(v), detik); },
  tautan: function () { return this._buka().getUrl(); },
  galat: function (e) { console.error(e && e.stack || e); }
};

// Jalankan manual dari editor (bukan melalui API web) setelah mencadangkan data.
function migrasiPin_() {
  var k = LockService.getScriptLock(); k.waitLock(25000);
  try {
    var jumlah = 0; DB.baca('STAF').forEach(function(u) {
      if (/^\d{6}$/.test(u.PIN)) { DB.ubah('STAF',u._r,{PIN:DB.kunciPin(u.Nama,u.PIN)}); jumlah++; }
    }); SpreadsheetApp.flush(); Logger.log('PIN dimigrasikan: ' + jumlah);
  } finally { k.releaseLock(); }
}

// Inisialisasi data contoh pertanyaan pada Sheet baru. Tidak menyentuh tabel yang sudah berisi data.
function siapkanAwal_() {
  var k = LockService.getScriptLock(); k.waitLock(25000);
  try {
    var props = PropertiesService.getScriptProperties();
    if (!SHEET_ID && !props.getProperty('FABELLA_SHEET_ID')) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) throw new Error('Buka editor Apps Script dari spreadsheet database, lalu jalankan ulang.');
      props.setProperty('FABELLA_SHEET_ID', ss.getId());
    }
    Object.keys(KOLOM).forEach(function(t){DB._tab(t);});
    if (!DB.baca('PERTANYAAN').length) BANK.forEach(function(q){DB.tambah('PERTANYAAN',q);});
    var defaults = {Cabang:'Cimanggis | Gunung Putri', Shift:'Pagi | Siang | Full', Divisi:DIVISI.slice(1).join(' | ')};
    var ada = DB.baca('SETELAN'); Object.keys(defaults).forEach(function(n){if(!ada.some(function(x){return x.Kunci===n;}))DB.tambah('SETELAN',{Kunci:n,Nilai:defaults[n]});});
    SpreadsheetApp.flush();
    Logger.log('Periksa SETELAN dan STAF. Untuk Sheet baru, buat akun Direktur pertama secara manual sebelum deploy.');
  } finally { k.releaseLock(); }
}
/* ===== ATURAN BERSAMA: dipakai server dan halaman, jadi hasilnya selalu sama ===== */
function pecah(s) { return String(s == null ? '' : s).split('|').map(function (x) { return x.trim(); }).filter(String); }
function kosong(v) { return v == null || v === '' || (Array.isArray(v) && !v.length); }
// Nilai angka dari sebuah jawaban. Ceklis = persen butir yang dicentang.
function angkaDari(q, v) {
  if (kosong(v) && q.Tipe !== 'ceklist') return null;
  if (q.Tipe === 'ceklist') { var o = pecah(q.Pilihan); if (!o.length || v == null) return null; return Math.round(o.filter(function (x) { return v.indexOf(x) >= 0; }).length / o.length * 100); }
  if (q.Tipe === 'yatidak') return v === 'Ya' ? 100 : 0;
  if (q.Tipe === 'angka' || q.Tipe === 'rupiah' || q.Tipe === 'skala') { var n = Number(v); return isFinite(n) ? n : null; }
  return null;
}
// Aturan: =A,B  !=A  >5  <90  kurang (ceklis belum lengkap)  isi (ada isinya)
function cocok(aturan, q, v) {
  aturan = String(aturan || '').trim();
  if (!aturan) return false;
  if (aturan === 'kurang') { var p = angkaDari(q, v || []); return p != null && p < 100; }
  if (kosong(v)) return false;
  if (aturan === 'isi') return !/^[\s\-.]*(tidak ada|tdk ada|ga ada|gak ada|nggak ada|nihil|aman|no|kosong|tidak|sudah aman)?[\s\-.]*$/i.test(String(v));
  var m = aturan.match(/^(!=|>|<|=)(.*)$/); if (!m) return false;
  var d = m[2].split(',').map(function (x) { return x.trim(); });
  if (m[1] === '=') return d.indexOf(String(v)) >= 0;
  if (m[1] === '!=') return d.indexOf(String(v)) < 0;
  var n = angkaDari(q, v), b = Number(m[2]);
  return n != null && (m[1] === '>' ? n > b : n < b);
}
// TampilJika: ID=nilai, ID!=nilai, ID>angka. Induk yang tidak tampil membuat anaknya ikut tersembunyi.
function tampil(q, daftar, jawab, dalam) {
  var s = String(q.TampilJika || '').trim(); if (!s) return true;
  var m = s.match(/^([A-Za-z0-9_]+)\s*(!=|=|>|<)(.*)$/); if (!m) return true;
  var induk = daftar.filter(function (x) { return x.ID === m[1]; })[0];
  if (!induk || (dalam || 0) > 5) return false;
  if (!tampil(induk, daftar, jawab, (dalam || 0) + 1)) return false;
  return cocok(m[2] + m[3], induk, jawab[induk.ID]);
}
function adaDataPribadi(s) {
  var t = String(s || '').replace(/(\d)[ .\-](?=\d)/g, '$1');
  return /(?:\+?62|0)8\d{7,}/.test(t) || /\d{16}/.test(t);
}

/* V3: entri operasional pasien. Referensi P-001 hanya nomor urut laporan, bukan nomor rekam medis. */
var V3_FIELDS = {
  V3_DOK_ENTRI: [['kode','Kode entri'],['tindakan','Tindakan (custom)'],['tujuan','Tujuan tindakan (umum)'],['anamnesis','Anamnesis', 'status'],['skincare','Edukasi skincare','status'],['kesan','Kesan pasien','kesan'],['lifestyle','Edukasi lifestyle','status'],['followup','Follow up','followup'],['other','Catatan operasional']],
  V3_TRP_ENTRI: [['kode','Kode entri'],['tindakan','Treatment / tindakan'],['anamnesis','Anamnesis','status'],['skincare','Edukasi skincare','status'],['kesan','Kesan pasien','kesan'],['lifestyle','Edukasi lifestyle','status'],['followup','Follow up','followup'],['other','Catatan operasional']],
  V3_PRW_ENTRI: [['kode','Kode entri'],['tindakan','Tindakan'],['kesan','Kesan pasien','kesan'],['anamnesis','Anamnesis','status'],['tujuan','Tujuan treatment (umum)'],['other','Catatan operasional']],
  V3_CS_ENTRI: [['kode','Kode entri'],['hasil','Hasil komunikasi','hasil'],['followup','Follow up','followup'],['respon','Respons tidak dibuka','ya'],['baru','Pasien baru','ya'],['other','Catatan operasional']]
};
V3_FIELDS.V4_KNS_ENTRI = V3_FIELDS.V4_FO_ENTRI = [['kode','Kode entri pasien (pengganti nama)'],['tindakan','Tindakan (umum)'],['skin_goal','Skin goal (umum)'],['anamnesis','Anamnesis','status'],['complaint','Complaint','complaint'],['komentar','Komentar pasien (umum)'],['kesan','Kesan pasien','kesan'],['other','Masukan untuk dokter (operasional)']];
var V3_OPSI = {status:['Sudah dicatat','Belum dicatat','Tidak berlaku'], kesan:['Puas','Netral','Perlu tindak lanjut','Belum diketahui'], followup:['Sudah','Terjadwal','Perlu follow up','Tidak berlaku'], hasil:['Booking','Belum booking','Batal','Belum ada respons','Selesai'], ya:['Ya','Tidak'], complaint:['Tidak ada','Ada, diteruskan ke tim terkait','Ada, perlu tindak lanjut']};
function v3Valid(id, rows) {
  var f=V3_FIELDS[id]; if(!f || !Array.isArray(rows) || rows.length>30) return false;
  var seen=Object.create(null);
  return rows.every(function(r) {
    if(!r || typeof r!=='object' || Array.isArray(r) || Object.keys(r).some(function(k){return !f.some(function(x){return x[0]===k;});})) return false;
    if(typeof r.kode!=='string' || !/^P-[0-9]{3}$/.test(r.kode) || seen[r.kode]) return false; seen[r.kode]=true;
    return f.every(function(x){var v=r[x[0]]; if(x[0]==='kode')return true;
      if(v==null || v==='')return x[0]==='other';
      if(typeof v!=='string' || v.length>120 || adaDataPribadi(v) || /[\w.+-]+@[\w.-]+\.[a-z]{2,}/i.test(v))return false;
      return !x[2] || V3_OPSI[x[2]].indexOf(v)>=0;
    });
  });
}
function v4ManagerOnly(daftar, divisi) {return divisi.length===1 && divisi[0]==='Manager Klinik' && daftar.some(function(q){return q.Divisi==='Manager Klinik' && /^V4_MGR_/.test(q.ID);});}
function v4FormQuestions(daftar,divisi){var custom=divisi.indexOf('Manager Klinik')>=0&&daftar.some(function(q){return q.Divisi==='Manager Klinik'&&/^V4_MGR_/.test(q.ID);});return daftar.filter(function(q){if(q.Divisi==='Semua Staf')return !v4ManagerOnly(daftar,divisi);if(divisi.indexOf(q.Divisi)<0)return false;return !(custom&&q.Divisi==='Manager Klinik'&&!/^V4_MGR_/.test(q.ID));});}
function v3Ringkas(j){return (Array.isArray(j.v)?j.v.length:Number(j.n)||0)+' entri';}
function v3Selisih(q,jawab){var p=q.ID.replace(/_SELISIH$/,'');var a=jawab[p+'_REVENUE'], b=jawab[p+'_BUDGET'];return kosong(a)||kosong(b)||!isFinite(Number(a))||!isFinite(Number(b))?null:Number(a)-Number(b);}

/* ===== LOGIKA SERVER ===== */
var KOLOM = {
  LAPORAN: ['ID', 'Tanggal', 'Jam', 'Nama', 'Divisi', 'Cabang', 'Shift', 'Ringkasan', 'Tanda', 'Status', 'CatatanAtasan', 'DicekOleh', 'Revisi', 'Susulan', 'PesanRahasia', 'Data'],
  PERTANYAAN: ['ID', 'Divisi', 'Urutan', 'Pertanyaan', 'Tipe', 'Pilihan', 'Satuan', 'Rekap', 'Wajib', 'Target', 'Arah', 'TindakLanjut', 'Prioritas', 'TampilJika', 'Keterangan', 'Aktif'],
  STAF: ['Nama', 'PIN', 'Jabatan', 'Divisi', 'Akses', 'Lingkup', 'HomeBase', 'HariLibur', 'WajibHarian', 'Aktif', 'Catatan'],
  KEHADIRAN: ['Tanggal', 'Nama', 'Status', 'Oleh'],
  TINDAKLANJUT: ['ID', 'Tanggal', 'LaporanID', 'PertanyaanID', 'Nama', 'Divisi', 'Cabang', 'Masalah', 'Uraian', 'Prioritas', 'Status', 'PIC', 'Deadline', 'Catatan', 'Diubah'],
  SETELAN: ['Kunci', 'Nilai', 'Keterangan'],
  LOG: ['Waktu', 'Oleh', 'Aksi', 'Rincian']
};
var SEMUA = 'Semua Staf', JAM_SESI = 6, MUNDUR = 2;

function gagal_(p, kode) { var e = new Error(p); e.halus = true; e.kode = kode || ''; throw e; }
function idBaru_(a) { return a + '-' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36); }
function hariLalu_(tgl, n) { var d = new Date(tgl + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() - n); return d.toISOString().slice(0, 10); }
function tglSah_(t) { var d = new Date(t + 'T12:00:00Z'); return /^\d{4}-\d{2}-\d{2}$/.test(String(t || '')) && !isNaN(d) && d.toISOString().slice(0,10) === t; }
function teks_(s, n) { return String(s == null ? '' : s).trim().slice(0, n || 1000); }
function daftarDivisi_(s) { return String(s || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function setelan_() { var o = Object.create(null); DB.baca('SETELAN').forEach(function (r) { o[r.Kunci] = r.Nilai; }); return o; }
function catat_(oleh, aksi, rinci) { DB.tambah('LOG', { Waktu: DB.kini().tgl + ' ' + DB.kini().jam, Oleh: oleh, Aksi: aksi, Rincian: teks_(rinci, 40000) }); }
function pusat_(u) { return u.Akses === 'Direktur' || u.Akses === 'Manager'; }
function atasan_(u) { return ['Direktur','Manager','Supervisor','Koordinator'].indexOf(u.Akses) >= 0; }
function boleh_(u, r) {
  if (pusat_(u)) return true;
  if (u.Akses === 'Supervisor') return r.Cabang === u.Lingkup || r.Nama === u.Nama;
  if (u.Akses === 'Koordinator') { var l = daftarDivisi_(u.Lingkup); return r.Nama === u.Nama || daftarDivisi_(r.Divisi).some(function (d) { return l.indexOf(d) >= 0; }); }
  return r.Nama === u.Nama;
}
function siapa_(token,memo) {
  var sesi = DB.sesi(token); if (!sesi) gagal_('Sesi habis. Silakan masuk lagi, isian Anda tetap tersimpan di HP ini.', 'LOGIN');
  var rows=DB.baca('STAF');if(memo)memo.staf=rows;var u=rows.filter(function(s){return s.Nama===sesi.nama&&s.Aktif==='Ya';})[0];
  if (!u || u.PIN !== sesi.pin) gagal_('Akun berubah atau tidak aktif. Hubungi Manager.', 'LOGIN');
  return u;
}
function profil_(u) { return { nama: u.Nama, jabatan: u.Jabatan, divisi: daftarDivisi_(u.Divisi), akses: u.Akses || 'Staf', lingkup: u.Lingkup, homeBase: u.HomeBase }; }
function tanyaAktif_() { return DB.baca('PERTANYAAN').filter(function (q) { return q.Aktif === 'Ya'; }).sort(function (a, b) { return a.Urutan - b.Urutan; }); }
function rapikan_(r, u) {
  var d; try { d = JSON.parse(r.Data || '[]'); } catch (e) { d = []; }
  if(!Array.isArray(d))d=[]; if(r.Nama!==u.Nama) d=d.map(function(j){return j.jenis==='entri'?Object.assign({},j,{v:null}):j;});
  return { ID: r.ID, Tanggal: r.Tanggal, Jam: r.Jam, Nama: r.Nama, Divisi: r.Divisi, Cabang: r.Cabang, Shift: r.Shift, Tanda: Number(r.Tanda) || 0, Status: r.Status, CatatanAtasan: r.CatatanAtasan, DicekOleh: r.DicekOleh, Revisi: Number(r.Revisi) || 0, Susulan: r.Susulan,
    PesanRahasia: (u.Akses === 'Direktur' || r.Nama === u.Nama) ? r.PesanRahasia : '', jawab: d };
}

var AKSI = {
  masuk: function (_, d) {
    var nama = teks_(d.nama, 60).toLowerCase(), kunci = 'gagal:' + nama;
    if (Number(DB.ingat(kunci) || 0) >= 5) gagal_('Terlalu banyak salah PIN. Coba lagi 15 menit lagi atau minta PIN baru ke Direktur.');
    var u = DB.baca('STAF').filter(function (s) { return s.Aktif === 'Ya' && s.Nama.toLowerCase() === nama; })[0];
    if (!u || !u.PIN || !DB.cocokPin(u, teks_(d.pin, 20))) { DB.simpanIngat(kunci, Number(DB.ingat(kunci) || 0) + 1, 900); gagal_('Nama atau PIN salah.'); }
    DB.simpanIngat(kunci, 0, 1);
    var aman = DB.kunciPin(u.Nama, teks_(d.pin, 20));
    if (aman !== u.PIN) { DB.ubah('STAF', u._r, { PIN: aman }); u.PIN = aman; }
    return { token: DB.buatSesi(u), profil: profil_(u) };
  },
  keluar: function (u, d, token) { DB.hapusSesi(token); return {}; },
  form: function (u, d) {
    var kini = DB.kini(), s = setelan_(), tgl = tglSah_(d.tanggal) ? d.tanggal : kini.tgl;
    return { profil: profil_(u), kini: kini, tanggal: tgl, mundur: MUNDUR, cabang: pecah(s.Cabang), shift: pecah(s.Shift), divisi: pecah(s.Divisi), pertanyaan: tanyaAktif_(),
      riwayat: DB.bacaLaporan(hariLalu_(kini.tgl, 13), kini.tgl).filter(function (r) { return r.Nama === u.Nama; }).map(function (r) { return rapikan_(r, u); }) };
  },
  kirim: function (u, d) {
    var kini = DB.kini(), s = setelan_(), punya = daftarDivisi_(u.Divisi), jawab = d.jawab || {};
    if (!tglSah_(d.tanggal) || d.tanggal > kini.tgl || d.tanggal < hariLalu_(kini.tgl, MUNDUR)) gagal_('Laporan hanya bisa untuk hari ini sampai ' + MUNDUR + ' hari ke belakang.');
    if (pecah(s.Cabang).indexOf(d.cabang) < 0) gagal_('Pilih cabang dulu.');
    if (pecah(s.Shift).indexOf(d.shift) < 0) gagal_('Pilih shift dulu.');
    var divisi = punya.filter(function (x) { return Array.isArray(d.divisi) && d.divisi.indexOf(x) >= 0; });
    if (!divisi.length) gagal_('Pilih tugas hari ini dulu.');
    var aktif = tanyaAktif_(), tanya = v4FormQuestions(aktif,divisi), tersembunyi=[];
    
    var data = [], tanda = [], ringkas = [];
    tanya.forEach(function (q) {
      if (!tampil(q, tanya, jawab)) return;
      var v = jawab[q.ID];
      if (q.Tipe === 'entri') {
        if (!v3Valid(q.ID,v)) gagal_('Lengkapi setiap entri pasien atau pilih Tidak ada pasien: '+q.Pertanyaan);
        data.push({i:q.ID,q:q.Pertanyaan,d:q.Divisi,v:v,n:v.length,t:0,jenis:'entri'});
        ringkas.push(q.Pertanyaan+': '+v.length+' entri'); return;
      }
      if (q.Tipe === 'selisih') {
        v=v3Selisih(q,jawab); if(v===null) gagal_('Isi revenue dan budget terlebih dahulu.');
        data.push({i:q.ID,q:q.Pertanyaan,d:q.Divisi,v:v,n:v,t:0,jenis:'selisih'});
        ringkas.push(q.Pertanyaan+': '+v); return;
      }
      if (v != null && (q.Tipe === 'ceklist' ? !Array.isArray(v) : ['string','number'].indexOf(typeof v) < 0)) gagal_('Format jawaban tidak sah: ' + q.Pertanyaan);
      if (Array.isArray(v)) v = pecah(q.Pilihan).filter(function (o) { return v.indexOf(o) >= 0; });
      else if (v != null) v = teks_(v);
      if (q.Tipe === 'ceklist' && q.Wajib === 'Ya' && !Array.isArray(v)) gagal_('Belum diisi: ' + q.Pertanyaan);
      if (kosong(v) && !Array.isArray(v)) { if (q.Wajib === 'Ya') gagal_('Belum diisi: ' + q.Pertanyaan); return; }
      if (['angka', 'rupiah', 'skala'].indexOf(q.Tipe) >= 0 && (!isFinite(Number(v)) || Number(v) < 0)) gagal_('Harus angka: ' + q.Pertanyaan);
      if (/^V4_/.test(q.ID) && q.Tipe==='angka' && !Number.isSafeInteger(Number(v))) gagal_('Isi jumlah bulat: '+q.Pertanyaan);
      if (q.Tipe === 'skala' && [1,2,3,4,5].indexOf(Number(v)) < 0) gagal_('Skala harus 1 sampai 5: ' + q.Pertanyaan);
      if ((q.Tipe === 'pilihan' && pecah(q.Pilihan).indexOf(v) < 0) || (q.Tipe === 'yatidak' && ['Ya', 'Tidak'].indexOf(v) < 0)) gagal_('Pilihan sudah berubah, isi ulang: ' + q.Pertanyaan);
      if (q.Tipe === 'teks' && (adaDataPribadi(v) || (/^V4_/.test(q.ID) && /[\w.+-]+@[\w.-]+\.[a-z]{2,}/i.test(v)))) gagal_('Hapus nomor HP atau NIK dari: ' + q.Pertanyaan);
      if (q.Tipe === 'angka' || q.Tipe === 'rupiah' || q.Tipe === 'skala') v = Number(v);
      var t = cocok(q.TindakLanjut, q, v);
      data.push({ i: q.ID, q: q.Pertanyaan, d: q.Divisi, v: v, n: angkaDari(q, v), t: t ? 1 : 0 });
      ringkas.push(q.Pertanyaan + ': ' + (Array.isArray(v) ? v.length + '/' + pecah(q.Pilihan).length + ' butir' : v));
      if (t) tanda.push(q);
    });
    if (adaDataPribadi(d.rahasia)) gagal_('Hapus nomor HP atau NIK dari pesan untuk Direktur.');
    var semua = DB.bacaLaporan(d.tanggal, d.tanggal).filter(function (r) { return r.Nama === u.Nama; });
    var lama = semua.filter(function (r) { return r.Cabang === d.cabang; })[0];
    if (d.id && (!lama || lama.ID !== d.id)) gagal_('Cabang atau tanggal laporan tidak bisa diganti. Buat laporan baru untuk cabang lain.');
    if (lama && lama.Status === 'Dicek') gagal_('Laporan ini sudah dicek atasan, jadi tidak bisa diubah lagi.');
    if(lama){var lamaData;try{lamaData=JSON.parse(lama.Data||'[]');}catch(e){gagal_('Riwayat lama tidak dapat dibaca; hubungi admin.');}if(!Array.isArray(lamaData))gagal_('Riwayat lama tidak sah.');tersembunyi=lamaData.filter(function(j){return j && typeof j.i==='string' && !tanya.some(function(q){return q.ID===j.i;});});data=data.concat(tersembunyi);}
    var isi = { ID: lama ? lama.ID : idBaru_('L'), Tanggal: d.tanggal, Jam: kini.jam, Nama: u.Nama, Divisi: divisi.join(', '), Cabang: d.cabang, Shift: d.shift, Ringkasan: teks_(ringkas.join(' | '), 20000), Tanda: tanda.length+tersembunyi.filter(function(j){return j.t;}).length,
      Status: 'Baru', CatatanAtasan: lama ? lama.CatatanAtasan : '', DicekOleh: '', Revisi: lama ? (Number(lama.Revisi) || 0) + 1 : 0, Susulan: lama ? lama.Susulan : (d.tanggal < kini.tgl ? 'Ya' : 'Tidak'), PesanRahasia: v4ManagerOnly(aktif,divisi)&&lama?lama.PesanRahasia:teks_(d.rahasia), Data: JSON.stringify(data) };
    if (isi.Data.length>45000) gagal_('Laporan terlalu panjang. Ringkas catatan operasional.');
    if (lama) { var arsip;try{arsip=JSON.parse(lama.Data||'[]').map(function(j){return j.jenis==='entri'?Object.assign({},j,{v:null}):j;});}catch(e){arsip=[];} catat_(u.Nama, 'Ubah laporan', JSON.stringify(arsip)); DB.ubah('LAPORAN', lama._r, isi); } else DB.tambah('LAPORAN', isi);
    // Tindak lanjut otomatis dari jawaban yang memenuhi aturan
    var tl = lama ? DB.baca('TINDAKLANJUT').filter(function (t) { return t.LaporanID === isi.ID; }) : [];
    tanda.forEach(function (q) {
      var v = jawab[q.ID], uraian = data.filter(function (a) { var x = tanya.filter(function (z) { return z.ID === a.i; })[0]; return x && x.Tipe === 'teks' && String(x.TampilJika).split(/!=|=|>|</)[0].trim() === q.ID; }).map(function (a) { return a.v; }).join(' ');
      var jwb = q.Tipe === 'ceklist' ? 'Belum: ' + pecah(q.Pilihan).filter(function (o) { return (v || []).indexOf(o) < 0; }).join(', ') : String(v) + (q.Tipe === 'angka' && q.Satuan ? ' ' + q.Satuan : '');
      var baris = { ID: idBaru_('T'), Tanggal: d.tanggal, LaporanID: isi.ID, PertanyaanID: q.ID, Nama: u.Nama, Divisi: q.Divisi === SEMUA ? divisi[0] : q.Divisi, Cabang: d.cabang, Masalah: q.Pertanyaan, Uraian: teks_(jwb + (uraian ? '. ' + uraian : '')), Prioritas: q.Prioritas || 'P3', Status: 'Baru', PIC: '', Deadline: '', Catatan: '', Diubah: kini.tgl + ' ' + kini.jam };
      var ada = tl.filter(function (t) { return t.PertanyaanID === q.ID; })[0];
      if (ada) { ada.pakai = 1; if (ada.Uraian !== baris.Uraian) DB.ubah('TINDAKLANJUT', ada._r, { Uraian: baris.Uraian, Cabang: d.cabang, Diubah: baris.Diubah }); } else DB.tambah('TINDAKLANJUT', baris);
    });
    tl.filter(function (t) { return !t.pakai && t.Status === 'Baru' && !tersembunyi.some(function(j){return j.i===t.PertanyaanID;}); }).forEach(function (t) { DB.ubah('TINDAKLANJUT', t._r, { Status: 'Selesai', Catatan: 'Ditutup otomatis: jawaban diperbaiki pelapor.', Diubah: kini.tgl + ' ' + kini.jam }); });
    return { id: isi.ID, revisi: isi.Revisi, tanda: tanda.length };
  },
  gantiPin: function (u, d) {
    var p = teks_(d.baru, 20); if (!DB.cocokPin(u, teks_(d.lama, 20))) gagal_('PIN lama salah.');
    if (!/^\d{6}$/.test(p)) gagal_('PIN baru harus 6 angka.');
    if (/^(\d)\1+$/.test(p) || p === '123456' || DB.cocokPin(u,p)) gagal_('PIN terlalu mudah ditebak.');
    DB.ubah('STAF', u._r, { PIN: DB.kunciPin(u.Nama,p) }); catat_(u.Nama, 'Ganti PIN', ''); return {};
  },
  dasbor: function (u, d, token, memo) {
    if (!atasan_(u)) gagal_('Halaman ini khusus atasan.');
    var kini = DB.kini(), sampai = tglSah_(d.sampai) ? d.sampai : kini.tgl, dari = tglSah_(d.dari) ? d.dari : hariLalu_(sampai, 13);
    if (sampai > kini.tgl || dari > sampai) gagal_('Rentang tanggal tidak sah.');
    if (dari < hariLalu_(sampai, 92)) dari = hariLalu_(sampai, 92);
    var s = setelan_(), lap = DB.bacaLaporan(dari, sampai).filter(function (r) { return boleh_(u, r); });
    var staf = (memo&&memo.staf?memo.staf:DB.baca('STAF')).filter(function (x) {
      if (u.Akses !== 'Direktur' && x.Aktif !== 'Ya') return false;
      if (pusat_(u)) return true;
      if (u.Akses === 'Supervisor') return x.Nama === u.Nama || (!pusat_(x) && x.Akses !== 'Supervisor' && (x.HomeBase === u.Lingkup || !x.HomeBase || x.HomeBase === 'Rolling'));
      return boleh_(u, { Nama: x.Nama, Divisi: x.Divisi });
    }).map(function (x) { var o = {}; KOLOM.STAF.forEach(function (k) { o[k] = x[k]; }); delete o.PIN; if (u.Akses !== 'Direktur') delete o.Catatan; return o; });
    return { profil: profil_(u), kini: kini, dari: dari, sampai: sampai, laporan: lap.map(function (r) { return rapikan_(r, u); }), staf: staf,
      hadir: DB.baca('KEHADIRAN').filter(function (h) { return h.Tanggal >= dari && h.Tanggal <= sampai && staf.some(function (x) { return x.Nama === h.Nama; }); }),
      tl: DB.baca('TINDAKLANJUT').filter(function (t) { return boleh_(u, t) && (t.Status !== 'Selesai' || (t.Tanggal >= dari && t.Tanggal <= sampai)); }),
      pertanyaan: DB.baca('PERTANYAAN').sort(function (a, b) { return a.Urutan - b.Urutan; }), setelan: s, link: u.Akses === 'Direktur' ? DB.tautan() : '' };
  },
  cek: function (u, d) {
    if (!atasan_(u) || u.Akses === 'Koordinator') gagal_('Hanya Supervisor, Manager, atau Direktur yang bisa memeriksa laporan.');
    var r = DB.cariLaporan(d.id); if (!r || !boleh_(u, r)) gagal_('Laporan tidak ditemukan.');
    if (r.Nama === u.Nama && u.Akses !== 'Direktur') gagal_('Laporan sendiri harus diperiksa atasan Anda.');
    if (['Baru', 'Dicek', 'Perlu klarifikasi'].indexOf(d.status) < 0) gagal_('Status tidak dikenal.');
    if (d.status === 'Perlu klarifikasi' && !teks_(d.catatan)) gagal_('Tulis dulu apa yang perlu diklarifikasi.');
    DB.ubah('LAPORAN', r._r, { Status: d.status, CatatanAtasan: teks_(d.catatan), DicekOleh: u.Nama }); catat_(u.Nama, 'Periksa laporan', r.ID + ' ' + d.status); return {};
  },
  hadir: function (u, d) {
    if (!atasan_(u) || u.Akses === 'Koordinator') gagal_('Tidak punya akses.');
    if (!tglSah_(d.tanggal) || d.tanggal > DB.kini().tgl || ['Masuk', 'Libur', 'Cuti', 'Sakit', 'Izin'].indexOf(d.status) < 0) gagal_('Data tidak lengkap.');
    var target = DB.baca('STAF').filter(function (x) { return x.Nama === d.nama && x.Aktif === 'Ya'; })[0];
    if (!target || (!pusat_(u) && !(target.Nama === u.Nama || (!pusat_(target) && target.Akses !== 'Supervisor' && (target.HomeBase === u.Lingkup || !target.HomeBase || target.HomeBase === 'Rolling'))))) gagal_('Staf tidak ditemukan dalam lingkup akses Anda.');
    var a = DB.baca('KEHADIRAN').filter(function (h) { return h.Tanggal === d.tanggal && h.Nama === d.nama; })[0];
    if (a) DB.ubah('KEHADIRAN', a._r, { Status: d.status, Oleh: u.Nama }); else DB.tambah('KEHADIRAN', { Tanggal: d.tanggal, Nama: d.nama, Status: d.status, Oleh: u.Nama });
    return {};
  },
  tindak: function (u, d) {
    if (!atasan_(u)) gagal_('Tidak punya akses.');
    var t = DB.baca('TINDAKLANJUT').filter(function (x) { return x.ID === d.id; })[0]; if (!t || !boleh_(u, t)) gagal_('Data tidak ditemukan.');
    if (['Baru', 'Diproses', 'Selesai'].indexOf(d.status) < 0 || ['P0', 'P1', 'P2', 'P3'].indexOf(d.prioritas) < 0) gagal_('Status atau prioritas tidak dikenal.');
    if (d.status === 'Selesai' && !teks_(d.catatan)) gagal_('Tulis hasil penyelesaiannya dulu.');
    if (d.deadline && !tglSah_(d.deadline)) gagal_('Tanggal deadline tidak sah.');
    var k = DB.kini(); DB.ubah('TINDAKLANJUT', t._r, { Status: d.status, Prioritas: d.prioritas, PIC: teks_(d.pic, 60), Deadline: teks_(d.deadline, 10), Catatan: teks_(d.catatan), Diubah: k.tgl + ' ' + k.jam + ' ' + u.Nama }); return {};
  },
  simpanTanya: function (u, d) {
    customGuard_(u);
    var q = d.q || {}, semua = DB.baca('PERTANYAAN'), lama = semua.filter(function (x) { return x.ID === q.ID; })[0], o = {};
    KOLOM.PERTANYAAN.forEach(function (k) { o[k] = teks_(q[k] == null && lama ? lama[k] : q[k], 2000); });
    if (!o.Pertanyaan) gagal_('Isi pertanyaannya dulu.');
    if (o.Divisi !== SEMUA && pecah(setelan_().Divisi).indexOf(o.Divisi) < 0) gagal_('Divisi tidak dikenal.');
    if (lama && ['entri','selisih'].indexOf(lama.Tipe)>=0) {
      if(o.Tipe!==lama.Tipe || o.Divisi!==lama.Divisi || o.TindakLanjut || o.TampilJika) gagal_('Tipe dan divisi formulir sistem V3 tidak bisa diganti.');
    }
    if (['entri','selisih'].indexOf(o.Tipe)>=0 && (!lama || lama.Tipe!==o.Tipe)) gagal_('Tipe ini dikelola sistem.');
    if (['angka', 'rupiah', 'pilihan', 'yatidak', 'ceklist', 'skala', 'teks','entri','selisih'].indexOf(o.Tipe) < 0) gagal_('Jenis jawaban tidak dikenal.');
    if (['pilihan', 'ceklist'].indexOf(o.Tipe) >= 0 && pecah(o.Pilihan).length < 2) gagal_('Isi minimal 2 pilihan jawaban.');
    if (o.Target && !isFinite(Number(o.Target))) gagal_('Target harus angka.');
    o.Pilihan = pecah(o.Pilihan).join(' | '); o.Wajib = o.Wajib === 'Tidak' ? 'Tidak' : 'Ya'; o.Aktif = o.Aktif === 'Tidak' ? 'Tidak' : 'Ya';
    if (o.TampilJika.split(/!=|=|>|</)[0].trim() === o.ID && o.ID) gagal_('Pertanyaan tidak bisa bergantung pada dirinya sendiri.');
    if (!lama) { o.ID = (o.Divisi === 'Manager Klinik' ? 'V4_MGR_CUSTOM_' : 'V4_CUSTOM_') + Utilities.getUuid().replace(/-/g, '').toUpperCase(); if (!o.Urutan) o.Urutan = String(semua.filter(function (x) { return x.Divisi === o.Divisi; }).reduce(function (m, x) { return Math.max(m, Number(x.Urutan) || 0); }, 0) + 10); DB.tambah('PERTANYAAN', o); }
    else DB.ubah('PERTANYAAN', lama._r, o);
    catat_(u.Nama, lama ? 'Ubah pertanyaan' : 'Tambah pertanyaan', JSON.stringify(lama || o)); return { id: o.ID };
  },
  urutTanya: function (u, d) {
    customGuard_(u);
    var semua = DB.baca('PERTANYAAN'); (d.ids || []).forEach(function (id, i) { var q = semua.filter(function (x) { return x.ID === id; })[0]; if (q && Number(q.Urutan) !== (i + 1) * 10) DB.ubah('PERTANYAAN', q._r, { Urutan: String((i + 1) * 10) }); }); return {};
  },
  simpanStaf: function (u, d) {
    if (u.Akses !== 'Direktur') gagal_('Hanya Direktur yang bisa mengubah data staf.');
    var s = d.s || {}, semua = DB.baca('STAF'), lama = semua.filter(function (x) { return x.Nama === d.lama; })[0], o = {}, st = setelan_();
    ['Nama', 'Jabatan', 'Divisi', 'Akses', 'Lingkup', 'HomeBase', 'HariLibur', 'WajibHarian', 'Aktif', 'Catatan'].forEach(function (k) { o[k] = teks_(s[k], 200); });
    if (!o.Nama) gagal_('Isi nama panggilan dulu.');
    if (lama && lama.Nama !== o.Nama) gagal_('Nama tidak bisa diganti karena terhubung ke riwayat. Nonaktifkan lalu buat akun baru.');
    if (!lama && semua.some(function (x) { return x.Nama.toLowerCase() === o.Nama.toLowerCase(); })) gagal_('Nama ini sudah ada. Pakai pembeda, misalnya "Dini FO".');
    if (['Direktur', 'Manager', 'Supervisor', 'Koordinator', 'Leader', 'Staf'].indexOf(o.Akses) < 0) gagal_('Pilih hak akses.');
    if(o.Akses==='Leader' && daftarDivisi_(o.Divisi).indexOf('Leader')<0) gagal_('Pilih divisi Leader untuk akses Leader.');
    var dv = pecah(st.Divisi); if (o.Aktif === 'Ya' && o.Akses !== 'Direktur' && !daftarDivisi_(o.Divisi).length) gagal_('Pilih minimal satu divisi.');
    if (daftarDivisi_(o.Divisi).some(function (x) { return dv.indexOf(x) < 0; })) gagal_('Divisi tidak dikenal.');
    if (o.Akses === 'Supervisor' && pecah(st.Cabang).indexOf(o.Lingkup) < 0) gagal_('Supervisor harus punya cabang yang dipimpin.');
    if (lama && lama.Nama === u.Nama && (o.Akses !== 'Direktur' || o.Aktif !== 'Ya')) gagal_('Anda tidak bisa mencabut akses Direktur milik sendiri.');
    var pin = ''; if (!lama || d.resetPin) { pin = DB.pinAcak(); o.PIN = DB.kunciPin(o.Nama, pin); }
    if (lama) DB.ubah('STAF', lama._r, o); else DB.tambah('STAF', o);
    catat_(u.Nama, lama ? 'Ubah staf' : 'Tambah staf', o.Nama + (d.resetPin ? ' (PIN baru)' : '')); return { pin: pin };
  },
  simpanSetelan: function (u, d) {
    if (u.Akses !== 'Direktur') gagal_('Hanya Direktur yang bisa mengubah pengaturan.');
    var ada = DB.baca('SETELAN');
    ['Cabang', 'Shift', 'Divisi'].forEach(function (k) { if (d.s[k] != null && !pecah(d.s[k]).length) gagal_(k + ' tidak boleh kosong.'); });
    Object.keys(d.s || {}).forEach(function (k) {
      if (!/^(Cabang|Shift|Divisi|Batas Jam Lapor|Budget .{1,40})$/.test(k)) return;
      var v = teks_(d.s[k], 2000), r = ada.filter(function (x) { return x.Kunci === k; })[0];
      if (/^Budget/.test(k)) v = v.replace(/\D/g, '');
      if (r) { if (r.Nilai !== v) DB.ubah('SETELAN', r._r, { Nilai: v }); } else DB.tambah('SETELAN', { Kunci: k, Nilai: v, Keterangan: '' });
    }); catat_(u.Nama, 'Ubah pengaturan', JSON.stringify(d.s)); return {};
  }
};
function pinBaru_(semua) { var p; do { p = String(100000 + Math.floor(Math.random() * 900000)); } while (/^(\d)\1+$/.test(p) || semua.some(function (x) { return x.PIN === p; })); return p; }
function jalankan_(aksi, token, data) {
  try {
    if (!Object.prototype.hasOwnProperty.call(AKSI, aksi)) gagal_('Perintah tidak dikenal.');
    var memo=aksi==='dasbor'?{}:null;var u=aksi==='masuk'?null:siapa_(token,memo);return JSON.stringify({ok:true,data:AKSI[aksi](u,data||{},token,memo)});
  } catch (e) { if (!e.halus) DB.galat(e); return JSON.stringify({ ok: false, kode: e.kode || '', pesan: e.halus ? e.message : 'Ada gangguan di server. Coba lagi sebentar.' }); }
}
// BANK PERTANYAAN AWAL (DRAF). Setelah terpasang, sumber aslinya adalah tab PERTANYAAN di Google Sheet.
const YT='yatidak';
const B={};let _d;
const D=(n,f)=>{_d=n;B[n]=[];f()};
// T(id,teks,tipe,{o:pilihan,s:satuan,r:rekap,w:wajib,f:aturan tindak lanjut,p:prioritas,j:tampil jika,k:keterangan})
const T=(id,teks,tipe,x={})=>B[_d].push({ID:id,Divisi:_d,Urutan:(B[_d].length+1)*10,Pertanyaan:teks,Tipe:tipe,Pilihan:(x.o||[]).join(' | '),Satuan:x.s||'',Rekap:x.r||(['angka','rupiah'].includes(tipe)?'Jumlah':''),Wajib:x.w===0?'Tidak':'Ya',Target:'',Arah:x.a||'',TindakLanjut:x.f||'',Prioritas:x.p||'',TampilJika:x.j||'',Keterangan:x.k||'',Aktif:'Ya'});

D('Semua Staf',()=>{
T('UMM_UTAMA','Pekerjaan utama hari ini selesai?','pilihan',{o:['Selesai semua','Sebagian','Belum'],f:'=Belum',p:'P2'});
T('UMM_SISA','Apa yang belum selesai, dan kapan diselesaikan?','teks',{j:'UMM_UTAMA!=Selesai semua'});
T('UMM_KENDALA','Kendala terbesar hari ini','pilihan',{o:['Tidak ada','Alat rusak','Bahan atau stok habis','Kurang orang','Jadwal bentrok','SOP tidak jelas','Sistem atau internet','Pasien atau komplain','Lainnya'],f:'!=Tidak ada',p:'P2'});
T('UMM_KENDALA_DET','Ceritakan singkat: apa, di mana, sudah diapakan?','teks',{j:'UMM_KENDALA!=Tidak ada',k:'Jangan tulis nama atau nomor HP pasien.'});
T('UMM_KEJADIAN','Ada kejadian yang membahayakan pasien atau staf?',YT,{f:'=Ya',p:'P0',k:'Termasuk nyaris celaka. Melapor bukan untuk mencari siapa yang salah.'});
T('UMM_KEJADIAN_DET','Apa yang terjadi dan siapa yang sudah diberi tahu?','teks',{j:'UMM_KEJADIAN=Ya',k:'Darurat: lapor langsung ke dokter dan Supervisor, jangan menunggu laporan ini.'});
T('UMM_BANTUAN','Butuh bantuan atau keputusan atasan?','teks',{w:0,f:'isi',p:'P2',k:'Kosongkan bila tidak ada.'});
T('UMM_BEBAN','Beban kerja hari ini','pilihan',{o:['Ringan','Pas','Berat','Terlalu berat'],f:'=Terlalu berat',p:'P3'});
T('UMM_BESOK','Prioritas utama besok','teks',{w:0});
});
D('Manager Klinik',()=>{
T('MGR_CABANG','Cabang yang dipantau hari ini','pilihan',{o:['Cimanggis','Gunung Putri','Keduanya','Tidak ada kunjungan']});
T('MGR_LAPORAN','Laporan staf yang sudah dicek','angka',{s:'laporan'});
T('MGR_KOMPLAIN','Komplain naik dari Supervisor','angka',{s:'komplain'});
T('MGR_KOMPLAIN_SELESAI','Komplain yang ditutup hari ini','angka',{s:'komplain'});
T('MGR_SHIFT','Jadwal shift besok di kedua cabang sudah aman?',YT,{f:'=Tidak',p:'P1'});
T('MGR_COACHING','Sesi coaching atau pembinaan','angka',{s:'sesi'});
T('MGR_KEUANGAN','Laporan kas kedua cabang sudah dicocokkan?',YT,{f:'=Tidak',p:'P1'});
T('MGR_TEMUAN','Temuan terpenting hari ini dan tindakannya','teks');
T('MGR_KEPUTUSAN','Hal yang perlu diputuskan Direktur','teks',{w:0,f:'isi',p:'P1'});
});
D('Supervisor Cabang',()=>{
T('SPV_BUKA','Ceklis buka dan tutup cabang','ceklist',{o:['Briefing pagi','Cek booking hari ini','Area kasir rapi','Ruang treatment siap','Alat dicek','Cabang ditutup sesuai prosedur'],f:'kurang',p:'P2'});
T('SPV_STAF_JADWAL','Staf terjadwal hari ini','angka',{s:'orang'});
T('SPV_STAF_HADIR','Staf yang hadir','angka',{s:'orang'});
T('SPV_TELAT','Staf terlambat','angka',{s:'orang',a:'Turun'});
T('SPV_PASIEN','Total pasien datang','angka',{s:'pasien'});
T('SPV_TUNGGU','Waktu tunggu terlama','angka',{s:'menit',r:'Rata-rata',a:'Turun',k:'Dari daftar sampai masuk ruangan.'});
T('SPV_KOMPLAIN','Komplain diterima','angka',{s:'komplain',a:'Turun'});
T('SPV_KOMPLAIN_SELESAI','Komplain selesai hari ini','angka',{s:'komplain',j:'SPV_KOMPLAIN>0'});
T('SPV_ALAT','Alat rusak atau tidak aman dipakai?',YT,{f:'=Ya',p:'P1'});
T('SPV_ALAT_DET','Alat apa, rusaknya apa, sudah berhenti dipakai?','teks',{j:'SPV_ALAT=Ya'});
T('SPV_OBSERVASI','Staf yang diobservasi atau dibina','angka',{s:'orang'});
T('SPV_SAMPEL','Laporan staf yang dicek acak dan cocok dengan kenyataan','pilihan',{o:['Cocok','Ada yang tidak cocok','Belum dicek'],f:'=Ada yang tidak cocok',p:'P1'});
});
D('Koordinator & Kepala Tim',()=>{
T('KOR_CEKLIST','Ceklis harian tim yang saya periksa lengkap?',YT,{f:'=Tidak',p:'P2'});
T('KOR_DAMPING','Staf yang didampingi atau dilatih','angka',{s:'orang'});
T('KOR_MATERI','Materi yang dilatih','teks',{j:'KOR_DAMPING>0'});
T('KOR_TEMUAN','Temuan yang tidak sesuai standar','angka',{s:'temuan',a:'Turun'});
T('KOR_TEMUAN_DET','Temuan dan perbaikannya','teks',{j:'KOR_TEMUAN>0',k:'Tulis perilaku dan hasil yang terlihat, bukan kesan pribadi.'});
});
D('Dokter',()=>{
T('DOK_KONSUL','Pasien konsultasi','angka',{s:'pasien'});
T('DOK_TINDAKAN','Tindakan dikerjakan','angka',{s:'tindakan'});
T('DOK_LANJUTAN','Di antaranya tindakan lanjutan','angka',{s:'tindakan',k:'Botox, filler, tanam benang, dan sejenisnya.'});
T('DOK_CONSENT','Informed consent lengkap untuk semua tindakan?','pilihan',{o:['Ya, semua','Ada yang kurang','Tidak ada tindakan'],f:'=Ada yang kurang',p:'P1'});
T('DOK_RM','Rekam medis hari ini selesai diisi?',YT,{f:'=Tidak',p:'P1'});
T('DOK_RENCANA','Pasien yang diberi rencana perawatan tertulis','angka',{s:'pasien',k:'Hanya bila ada indikasi medis.'});
T('DOK_KONTROL','Pasien kontrol pasca tindakan','angka',{s:'pasien'});
T('DOK_EFEK','Keluhan atau efek samping yang ditangani','angka',{s:'kasus',f:'>0',p:'P1',a:'Turun'});
T('DOK_EFEK_DET','Jenis keluhan dan rencana tindak lanjut','teks',{j:'DOK_EFEK>0',k:'Tanpa identitas pasien. Detail medis tetap di rekam medis.'});
T('DOK_JADWAL','Mulai praktik sesuai jadwal?',YT);
});
D('Perawat',()=>{
T('PRW_STERIL','Ceklis kesiapan dan sterilisasi','ceklist',{o:['Alat disterilkan','Ruang tindakan siap','Troli dan bahan lengkap','Limbah medis dan jarum dibuang benar','Alat emergensi dicek'],f:'kurang',p:'P1'});
T('PRW_ASISTEN','Tindakan dokter yang diasisteni','angka',{s:'tindakan'});
T('PRW_MANDIRI','Tindakan perawat yang dikerjakan','angka',{s:'tindakan',k:'Sesuai kewenangan dan instruksi dokter.'});
T('PRW_DOK','Dokumentasi asuhan lengkap?',YT,{f:'=Tidak',p:'P1'});
T('PRW_IDENTITAS','Identitas dan alergi pasien dicek sebelum tindakan?','pilihan',{o:['Ya, semua','Ada yang terlewat','Tidak ada tindakan'],f:'=Ada yang terlewat',p:'P0'});
T('PRW_FU','Follow up pasca tindakan','angka',{s:'pasien'});
T('PRW_KELUHAN','Keluhan pasca tindakan diteruskan ke dokter','angka',{s:'kasus',a:'Turun'});
T('PRW_BAHAN','Bahan yang hampir habis','teks',{w:0,f:'isi',p:'P2'});
});
D('Terapis',()=>{
T('TRP_JUMLAH','Treatment dikerjakan','angka',{s:'treatment'});
T('TRP_JENIS','Jenis treatment hari ini','ceklist',{o:['Facial','Peeling','Laser atau IPL','Microneedling','Body treatment','Hair atau eyelash','Lainnya'],w:0,k:'Centang yang dikerjakan.'});
T('TRP_ALAT','Alat dan ruangan dibersihkan setiap ganti pasien?',YT,{f:'=Tidak',p:'P1'});
T('TRP_AFTERCARE','Pasien yang diberi edukasi aftercare','angka',{s:'pasien'});
T('TRP_ULANG','Pasien yang membuat jadwal kunjungan berikutnya','angka',{s:'pasien'});
T('TRP_KELUHAN','Keluhan saat atau setelah treatment','angka',{s:'keluhan',f:'>0',p:'P1',a:'Turun'});
T('TRP_KELUHAN_DET','Keluhannya apa dan sudah dilaporkan ke siapa?','teks',{j:'TRP_KELUHAN>0',k:'Tanpa nama pasien.'});
T('TRP_KOSONG','Waktu kosong tanpa pasien','angka',{s:'jam',r:'Rata-rata',a:'Turun'});
T('TRP_ISI','Kegiatan saat waktu kosong','teks',{w:0,j:'TRP_KOSONG>0'});
});
D('Farmasi & Depo',()=>{
T('FAR_RESEP','Resep atau permintaan dilayani','angka',{s:'resep'});
T('FAR_RACIK','Racikan dikerjakan','angka',{s:'racikan'});
T('FAR_SUHU','Suhu penyimpanan dicatat dan dalam batas?','pilihan',{o:['Ya','Di luar batas','Belum dicatat'],f:'=Di luar batas,Belum dicatat',p:'P1'});
T('FAR_STOK','Kartu stok cocok dengan fisik (sampel hari ini)?','pilihan',{o:['Cocok','Ada selisih','Tidak dicek'],f:'=Ada selisih',p:'P1'});
T('FAR_STOK_DET','Barang apa dan berapa selisihnya?','teks',{j:'FAR_STOK=Ada selisih'});
T('FAR_KOSONG','Barang kosong atau hampir habis','teks',{w:0,f:'isi',p:'P2'});
T('FAR_ED','Barang mendekati kedaluwarsa (3 bulan)','angka',{s:'item',a:'Turun'});
T('FAR_SALAH','Kesalahan atau nyaris salah penyerahan','angka',{s:'kejadian',f:'>0',p:'P0',a:'Turun'});
T('FAR_DATANG','Barang datang sudah diinput?','pilihan',{o:['Sudah','Belum','Tidak ada barang datang'],f:'=Belum',p:'P2'});
});
D('Kasir',()=>{
T('KSR_OMZET','Omzet yang diproses di shift saya','rupiah',{k:'Sesuai NeoSoft. Hanya shift sendiri supaya tidak dobel.'});
T('KSR_TRX','Jumlah transaksi','angka',{s:'transaksi'});
T('KSR_PASIEN_BARU','Pasien baru','angka',{s:'pasien'});
T('KSR_KAS','Kas fisik dibanding sistem','pilihan',{o:['Pas','Kurang','Lebih'],f:'!=Pas',p:'P1'});
T('KSR_SELISIH','Besar selisih kas','rupiah',{j:'KSR_KAS!=Pas',a:'Turun'});
T('KSR_SELISIH_DET','Penyebab selisih dan siapa yang sudah tahu','teks',{j:'KSR_KAS!=Pas'});
T('KSR_VOID','Void atau koreksi transaksi','angka',{s:'transaksi',a:'Turun'});
T('KSR_DISKON','Diskon di luar promo resmi','angka',{s:'transaksi',f:'>0',p:'P2',a:'Turun'});
T('KSR_CEKLIST','Ceklis kasir','ceklist',{o:['Uang modal dihitung','Reservasi diisi','Voucher diinput','Paket pasien diisi','Absen dokter diisi','Laporan kas harian dibuat','Setoran sesuai jadwal'],f:'kurang',p:'P2'});
});
D('Customer Service',()=>{
T('CS_CHAT','Chat baru masuk','angka',{s:'chat'});
T('CS_BOOKING','Booking berhasil dibuat','angka',{s:'booking'});
T('CS_RESPON','Rata-rata waktu balas pertama','angka',{s:'menit',r:'Rata-rata',a:'Turun',f:'>10',p:'P2',k:'Pedoman CS: 5 sampai 10 menit.'});
T('CS_BELUM','Chat yang belum terjawab saat pulang','angka',{s:'chat',f:'>0',p:'P2',a:'Turun'});
T('CS_H1','Konfirmasi booking besok (H-1)','pilihan',{o:['Selesai semua','Sebagian','Belum'],f:'!=Selesai semua',p:'P2'});
T('CS_NOSHOW','Pasien booking yang tidak datang','angka',{s:'pasien',a:'Turun'});
T('CS_FU','Pasien di-follow up','angka',{s:'pasien'});
T('CS_AFTER','Instruksi pasca treatment terkirim','angka',{s:'pasien'});
T('CS_REVIEW','Ulasan yang masuk','angka',{s:'ulasan'});
T('CS_KOMPLAIN','Komplain diterima','angka',{s:'komplain',f:'>0',p:'P1',a:'Turun'});
T('CS_KOMPLAIN_DET','Pokok komplain dan diteruskan ke siapa','teks',{j:'CS_KOMPLAIN>0',k:'Tanpa nama dan nomor pasien.'});
T('CS_ALASAN','Alasan terbanyak calon pasien batal','pilihan',{o:['Tidak ada yang batal','Harga','Jadwal tidak cocok','Lokasi','Masih pikir-pikir','Tidak dibalas pasien','Lainnya']});
});
D('Front Office & Konsultan',()=>{
T('FO_DAFTAR','Pasien didaftarkan','angka',{s:'pasien'});
T('FO_TUNGGU','Waktu tunggu registrasi terlama','angka',{s:'menit',r:'Rata-rata',a:'Turun'});
T('FO_KONSUL','Pasien dikonsultasikan','angka',{s:'pasien'});
T('FO_CLOSING','Konsultasi yang lanjut treatment','angka',{s:'pasien'});
T('FO_MEDIS','Pertanyaan medis diteruskan ke dokter?','pilihan',{o:['Ya, semua','Ada yang saya jawab sendiri','Tidak ada'],f:'=Ada yang saya jawab sendiri',p:'P1'});
T('FO_DATA','Data registrasi lengkap?',YT,{f:'=Tidak',p:'P2'});
T('FO_FU','Follow up 3 hari setelah treatment','angka',{s:'pasien'});
T('FO_KOMPLAIN','Komplain diterima di front desk','angka',{s:'komplain',f:'>0',p:'P1',a:'Turun'});
T('FO_KOMPLAIN_DET','Pokok komplain dan penanganannya','teks',{j:'FO_KOMPLAIN>0',k:'Tanpa nama pasien.'});
});
D('Desain Grafis',()=>{
T('DSG_SELESAI','Desain selesai','angka',{s:'desain'});
T('DSG_ANTRE','Brief yang masih antre','angka',{s:'brief',r:'Rata-rata',a:'Turun'});
T('DSG_TELAT','Desain lewat tenggat','angka',{s:'desain',f:'>0',p:'P2',a:'Turun'});
T('DSG_REVISI','Revisi dikerjakan','angka',{s:'revisi',a:'Turun'});
T('DSG_CEK','Harga, tanggal, dan klaim medis dicek sebelum dikirim?',YT,{f:'=Tidak',p:'P1'});
T('DSG_ARSIP','File sumber diarsipkan?',YT);
T('DSG_HASIL','Desain apa saja hari ini?','teks',{w:0});
});
D('Media Sosial',()=>{
T('SMS_TAYANG','Konten tayang','angka',{s:'konten'});
T('SMS_RENCANA','Konten yang direncanakan tayang','angka',{s:'konten'});
T('SMS_SETUJU','Semua konten disetujui sebelum tayang?','pilihan',{o:['Ya','Ada yang belum','Tidak ada konten'],f:'=Ada yang belum',p:'P1',k:'Konten medis wajib disetujui dokter.'});
T('SMS_IZIN','Konten pasien punya izin tertulis?','pilihan',{o:['Ya','Belum ada izin','Tidak ada konten pasien'],f:'=Belum ada izin',p:'P0'});
T('SMS_DM','DM dan komentar dibalas','angka',{s:'pesan'});
T('SMS_LEADS','Calon pasien diteruskan ke CS','angka',{s:'orang'});
T('SMS_JANGKAU','Jangkauan akun hari ini','angka',{s:'akun',w:0});
T('SMS_KELUHAN','Keluhan publik di komentar atau DM','angka',{s:'keluhan',f:'>0',p:'P1',a:'Turun'});
T('SMS_STOK','Stok konten siap tayang','angka',{s:'konten',r:'Rata-rata'});
T('SMS_LINK','Tautan atau judul konten hari ini','teks',{w:0});
});
D('Security',()=>{
T('SEC_CEKLIST','Ceklis jaga','ceklist',{o:['Buka dan tutup gedung','Patroli area','Pintu dan jendela terkunci','Listrik dan AC dicek','Area parkir aman'],f:'kurang',p:'P2'});
T('SEC_APAR','Kondisi APAR','pilihan',{o:['Baik','Perlu isi ulang','Tidak dicek'],f:'=Perlu isi ulang',p:'P1'});
T('SEC_KEHILANGAN','Kehilangan, keributan, atau tamu mencurigakan?',YT,{f:'=Ya',p:'P0'});
T('SEC_KEJADIAN_DET','Kronologi singkat','teks',{j:'SEC_KEHILANGAN=Ya'});
T('SEC_FASILITAS','Kerusakan fasilitas yang ditemukan','teks',{w:0,f:'isi',p:'P2'});
});
D('Kebersihan',()=>{
T('KBR_CEKLIST','Area yang sudah dibersihkan','ceklist',{o:['Ruang tunggu','Ruang treatment','Toilet','Ruang dokter','Pantry','Tangga dan teras','Kaca'],f:'kurang',p:'P2'});
T('KBR_TOILET','Berapa kali toilet dicek','angka',{s:'kali'});
T('KBR_LIMBAH','Sampah medis dipisah dan disimpan benar?',YT,{f:'=Tidak',p:'P1'});
T('KBR_JARUM','Tertusuk jarum atau terkena cairan berbahaya?',YT,{f:'=Ya',p:'P0',k:'Bila ya, segera lapor dokter hari ini juga.'});
T('KBR_BAHAN','Bahan kebersihan yang hampir habis','teks',{w:0,f:'isi',p:'P3'});
});
D('Barista',()=>{
T('BAR_SAJI','Minuman disajikan','angka',{s:'gelas'});
T('BAR_CEKLIST','Ceklis pantry','ceklist',{o:['Mesin dan alat bersih','Meja pantry bersih','Bahan dicek kedaluwarsa','Kulkas rapi','Stok dicatat'],f:'kurang',p:'P2'});
T('BAR_BAHAN','Bahan yang hampir habis','teks',{w:0,f:'isi',p:'P3'});
T('BAR_KELUHAN','Masukan pasien soal hospitality','teks',{w:0});
});
const BANK=Object.values(B).flat(), DIVISI=Object.keys(B);

/* Additive V3 bank; keep the 132 legacy questions and legacy division. */
function v3Bank_(){
  var all=[], n=0;
  function add(div,id,label,tipe,w,opsi){all.push({ID:id,Divisi:div,Urutan:1000+(++n)*10,Pertanyaan:label,Tipe:tipe,Pilihan:(opsi||[]).join(' | '),Satuan:tipe==='angka'?(id.indexOf('BOOKING')>=0||id==='V3_CS_CG'||id==='V3_CS_GP'?'booking':/_GOOGLE$/.test(id)?'ulasan':'pasien'):'',Rekap:['angka','rupiah','selisih'].indexOf(tipe)>=0?'Jumlah':'',Wajib:w===false?'Tidak':'Ya',Target:'',Arah:'',TindakLanjut:'',Prioritas:'P3',TampilJika:'',Keterangan:tipe==='entri'?'Gunakan kode urut P-001; jangan masukkan nama, nomor RM, kontak, diagnosis, foto atau detail klinis.':'',Aktif:'Ya'});}
  add('Dokter','V3_DOK_ENTRI','Entri pasien dokter','entri');
  add('Terapis','V3_TRP_ENTRI','Entri pasien terapis','entri');
  add('Perawat','V3_PRW_ENTRI','Entri pasien suster','entri');
  add('Customer Service','V3_CS_REPORT','Laporan harian CS','teks');
  add('Customer Service','V3_CS_CG','Booking Cimanggis','angka');
  add('Customer Service','V3_CS_GP','Booking Gunung Putri','angka');
  add('Customer Service','V3_CS_ENTRI','Entri follow up pasien','entri');
  add('Customer Service','V3_CS_KESIMPULAN','Kesimpulan','teks');
  add('Customer Service','V3_CS_OTHER','Catatan lainnya','teks',false);
  [['Koordinator','V3_KOR'],['Leader','V3_LEAD'],['Koordinator & Kepala Tim','V3_LEGACY_KOR']].forEach(function(x){
    [['REVENUE','Revenue','rupiah'],['BUDGET','Budget','rupiah'],['SELISIH','Selisih revenue - budget','selisih'],['TOTAL','Total pasien','angka'],['BARU','Pasien baru','angka'],['CANCEL','Pasien cancel','angka'],['GOOGLE','Google Review (jumlah)','angka'],['REPORT','Report','teks'],['OPERASIONAL','Laporan operasional','teks'],['PLANNING','Planning','teks'],['STATUS','Status','pilihan',true,['Selesai','Dalam proses','Perlu tindak lanjut']],['STAFF_FU','Staff to be followed up','teks',false],['MASUKAN','Masukan untuk tim','teks',false],['OTHER','Catatan lainnya','teks',false]].forEach(function(y){add(x[0],x[1]+'_'+y[0],y[1],y[2],y[3],y[4]);});
  });
  return all;
}
// Manual only: run after verified backup, comparison with deployed code, and approval.
function pasangV3_(){
  var lock=LockService.getScriptLock();lock.waitLock(25000);
  try {
    var existing=DB.baca('PERTANYAAN'), added=0;
    var fresh=v3Bank_();
    var setting=DB.baca('SETELAN').filter(function(r){return r.Kunci==='Divisi';})[0];
    if(!setting) gagal_('SETELAN Divisi belum tersedia; hentikan migrasi.');
    fresh.forEach(function(q){var old=existing.filter(function(r){return r.ID===q.ID;})[0];if(old&&(old.Divisi!==q.Divisi||old.Tipe!==q.Tipe))gagal_('Konflik ID V3: '+q.ID);});
    fresh.forEach(function(q){if(!existing.some(function(r){return r.ID===q.ID;})){DB.tambah('PERTANYAAN',q);added++;}});
    var d=pecah(setting.Nilai);
    ['Koordinator','Leader'].forEach(function(x){if(d.indexOf(x)<0)d.push(x);});
    if(d.join(' | ')!==setting.Nilai) DB.ubah('SETELAN',setting._r,{Nilai:d.join(' | ')});
    SpreadsheetApp.flush();Logger.log('V3: '+added+' pertanyaan tambahan. Akun dan laporan tidak diubah.');
  }finally{lock.releaseLock();}
}




/* V4: additive report forms; no staff or existing questions are rewritten. */
function v4Bank_(){
  var groups=[["Manager Klinik","MGR",[["REV_CG","Total revenue Cimanggis (CG)","rupiah",true,"","Isi total harian cabang; laporan gabungan cukup sekali per hari."],["REV_GP","Total revenue Gunung Putri (GP)","rupiah",true,"","Isi total harian cabang; laporan gabungan cukup sekali per hari."],["PLANNING","Planning besok","teks"],["TODO","Things to do today","teks"],["SUGGEST","Saran / Suggest","teks",false],["OTHER","Catatan lainnya","teks",false]]],["Kasir","KSR",[["CASH","Cash","rupiah"],["TRANSFER","Transfer","rupiah"],["MANDIRI","Mandiri debit","rupiah"],["BCA","BCA debit","rupiah"],["BRI","BRI debit","rupiah"],["QRIS","QRIS","rupiah"],["CC","Credit card (CC)","rupiah"],["VOID_RP","Nominal void (Rp)","rupiah",true,"","Jumlah transaksi void tetap dicatat di pertanyaan lama."],["DP","DP (uang muka)","rupiah",true,"","Catat DP terpisah; jangan hitung dua kali dalam revenue."],["KOMENTAR","Komentar pasien","teks",false],["SUGGEST","Saran pasien","teks",false],["LAMA","Pasien lama","angka",true,"pasien"],["TOTAL","Jumlah pasien","angka",true,"pasien"]]],["Konsultan","KNS",[["TOTAL","Jumlah pasien","angka",true,"pasien"],["BARU","Pasien baru","angka",true,"pasien"],["LAMA","Pasien lama","angka",true,"pasien"],["KONTROL","Pasien kontrol","angka",true,"pasien","Pasien kontrol dapat termasuk pasien lama; tidak dijumlahkan otomatis."],["COMPLAINT","Complaint (jumlah)","angka",true,"kasus"],["ENTRI","Entri pasien konsultan","entri"]]],["Front Office & Konsultan","FO",[["TOTAL","Jumlah pasien","angka",true,"pasien"],["BARU","Pasien baru","angka",true,"pasien"],["LAMA","Pasien lama","angka",true,"pasien"],["KONTROL","Pasien kontrol","angka",true,"pasien","Pasien kontrol dapat termasuk pasien lama; tidak dijumlahkan otomatis."],["COMPLAINT","Complaint (jumlah)","angka",true,"kasus"],["ENTRI","Entri pasien konsultan","entri"]]],["Kebersihan","KBR",[["PEKERJAAN","List pekerjaan","teks"],["MASUKAN","Masukan","teks",false],["RUSAK","Area / barang rusak","teks",false,"","Jika ada kerusakan berbahaya, laporkan segera kepada atasan."],["TODO","Things to do","teks"],["OTHER","Catatan lainnya","teks",false]]],["Barista","BAR",[["KOPI","Jumlah kopi terjual","angka",true,"gelas"],["TODO","Things to do","teks"],["PLANNING","Planning besok","teks"]]]], out=[], n=0;
  groups.forEach(function(g){g[2].forEach(function(f){
    var tipe=f[2], hint=f[5]||'';
    if(tipe==='entri')hint='Kode P-001 hanya nomor urut. Jangan tulis identitas, kontak, diagnosis, nomor RM atau detail medis.';
    if(tipe==='teks' && !hint)hint='Catatan operasional umum; jangan masukkan identitas atau detail medis pasien.';
    out.push({ID:'V4_'+g[1]+'_'+f[0],Divisi:g[0],Urutan:2000+(++n)*10,Pertanyaan:f[1],Tipe:tipe,Pilihan:'',Satuan:f[4]||'',Rekap:['angka','rupiah'].indexOf(tipe)>=0?'Jumlah':'',Wajib:f[3]===false?'Tidak':'Ya',Target:'',Arah:'',TindakLanjut:'',Prioritas:'P3',TampilJika:'',Keterangan:hint,Aktif:'Ya'});
  });});
  return out;
}
function pasangV4_(){
  var lock=LockService.getScriptLock();lock.waitLock(25000);
  try{
    var existing=DB.baca('PERTANYAAN'), fresh=v4Bank_(), added=0;
    var setting=DB.baca('SETELAN').filter(function(r){return r.Kunci==='Divisi';})[0];
    if(!setting)gagal_('SETELAN Divisi belum tersedia; hentikan migrasi.');
    fresh.forEach(function(q){var old=existing.filter(function(r){return r.ID===q.ID;});if(old.length>1 || old.some(function(r){return r.Divisi!==q.Divisi||r.Tipe!==q.Tipe;}))gagal_('Konflik ID V4: '+q.ID);});
    fresh.forEach(function(q){if(!existing.some(function(r){return r.ID===q.ID;})){DB.tambah('PERTANYAAN',q);added++;}});
    var d=pecah(setting.Nilai);
    ['Manager Klinik','Kasir','Konsultan','Front Office & Konsultan','Kebersihan','Barista'].forEach(function(x){if(d.indexOf(x)<0)d.push(x);});
    if(d.join(' | ')!==setting.Nilai)DB.ubah('SETELAN',setting._r,{Nilai:d.join(' | ')});
    SpreadsheetApp.flush();Logger.log('V4: '+added+' pertanyaan tambahan. Akun dan laporan tidak diubah.');
  }finally{lock.releaseLock();}
}

/* ===== TAMPILAN (jangan diubah di sini) ===== */


/* V4.4: configuration history; append-only, never restore report rows or staff records. */
function customGuard_(u) {
  if (!u || u.Akses !== 'Direktur') gagal_('Customization Center khusus Admin/Direktur.', 'FORBIDDEN');
}
function customSnapshot_(q) {
  if (!q) return null;
  var o = {}; KOLOM.PERTANYAAN.forEach(function(k){o[k]=String(q[k]==null?'':q[k]);}); return o;
}
function customSame_(a,b){return JSON.stringify(customSnapshot_(a))===JSON.stringify(customSnapshot_(b));}
function customFind_(id){return DB.baca('PERTANYAAN').filter(function(q){return q.ID===id;})[0];}
function customJournal_(u,before,after,kind){
  var event={id:Utilities.getUuid(),kind:kind,before:customSnapshot_(before),after:customSnapshot_(after)};
  catat_(u.Nama,'V44_FORM_CHANGE',JSON.stringify(event)); return event.id;
}
function customEvents_(id){
  return DB.baca('LOG').filter(function(r){return r.Aksi==='V44_FORM_CHANGE';}).map(function(r){
    try{var e=JSON.parse(r.Rincian);if(e&&e.after&&e.after.ID===id&&typeof e.id==='string')return {id:e.id,kind:e.kind,before:e.before,after:e.after,waktu:r.Waktu,oleh:r.Oleh};}catch(err){} return null;
  }).filter(Boolean).reverse();
}
function customLastManager_(old,next){
  if(old&&old.Divisi==='Manager Klinik'&&/^V4_MGR_/.test(old.ID)&&old.Aktif==='Ya'&&next.Aktif==='Tidak'&&
    !DB.baca('PERTANYAAN').some(function(q){return q.ID!==old.ID&&q.Divisi==='Manager Klinik'&&/^V4_MGR_/.test(q.ID)&&q.Aktif==='Ya';}))
    gagal_('Sisakan minimal satu kolom aktif untuk formulir Manager Klinik.');
}
var customLegacySave_=AKSI.simpanTanya;
AKSI.simpanTanya=function(u,d){
  customGuard_(u);
  var q=d.q||{},old=q.ID?customFind_(q.ID):null;
  if(q.ID&&!old)gagal_('Pertanyaan tidak ditemukan.');
  if(Object.prototype.hasOwnProperty.call(d,'expected')&&!customSame_(old,d.expected))gagal_('Konfigurasi sudah berubah. Muat ulang dahulu.','CONFLICT');
  if(old&&(q.Tipe!=null&&q.Tipe!==old.Tipe||q.Divisi!=null&&q.Divisi!==old.Divisi||q.Pilihan!=null&&pecah(q.Pilihan).join(' | ')!==pecah(old.Pilihan).join(' | ')))gagal_('Untuk mengubah tipe, divisi, atau pilihan, buat kolom baru dan nonaktifkan yang lama agar jawaban historis tidak tercampur.');
  customLastManager_(old,q);
  var result=customLegacySave_(u,d),after=customFind_(result.id);
  if(!after)gagal_('Konfigurasi tidak dapat diverifikasi.');
  customJournal_(u,old,after,old?'edit':'create');
  return result;
};
AKSI.customHistory=function(u,d){
  customGuard_(u); var q=customFind_(d.id); if(!q)gagal_('Pertanyaan tidak ditemukan.');
  var events=customEvents_(q.ID).slice(0,20); return {events:events,canRollback:!!events.length&&customSame_(q,events[0].after)};
};
AKSI.customRollback=function(u,d){
  customGuard_(u); var q=customFind_(d.id); if(!q)gagal_('Pertanyaan tidak ditemukan.');
  var ev=customEvents_(q.ID)[0];
  if(!ev||ev.id!==d.event||!customSame_(q,ev.after))gagal_('Riwayat tidak lagi cocok. Muat ulang dahulu.','CONFLICT');
  var next=ev.before||Object.assign({},customSnapshot_(q),{Aktif:'Tidak'});
  customLastManager_(q,next);
  DB.ubah('PERTANYAAN',q._r,customSnapshot_(next));
  customJournal_(u,q,customFind_(q.ID),'rollback'); return {};
};
var customLegacyOrder_=AKSI.urutTanya;
AKSI.urutTanya=function(u,d){
  customGuard_(u);var ids=d.ids,all=DB.baca('PERTANYAAN');
  if(!Array.isArray(ids)||!ids.length||ids.length>1000||new Set(ids).size!==ids.length)gagal_('Urutan tidak sah.');
  var first=all.filter(function(q){return q.ID===ids[0];})[0];if(!first)gagal_('Pertanyaan tidak ditemukan.');
  var group=all.filter(function(q){return q.Divisi===first.Divisi;});
  if(group.length!==ids.length||ids.some(function(id){return !group.some(function(q){return q.ID===id;});}))gagal_('Urutan harus mencakup satu divisi lengkap.');
  var result=customLegacyOrder_(u,d);
  catat_(u.Nama,'V44_FORM_ORDER',JSON.stringify({divisi:first.Divisi,sebelum:group.map(function(q){return {id:q.ID,urutan:q.Urutan};}),sesudah:ids}));
  return result;
};

// V4.4 phase 2: a single append-only settings revision; no report/account writes.
function layoutDefault_(){return {dashboard:null,exportFields:null,prompt:'lengkap'};}
function layoutEvents_(){
  return DB.baca('LOG').filter(function(r){return r.Aksi==='V44_LAYOUT';}).map(function(r){
    try{var e=JSON.parse(r.Rincian);if(e&&typeof e.id==='string'&&e.before&&e.after)return {id:e.id,before:e.before,after:e.after,waktu:r.Waktu,oleh:r.Oleh};}catch(err){}return null;
  }).filter(Boolean).reverse();
}
function layoutFromEvent_(e){return e?{revision:e.id,config:e.after}:{revision:'initial',config:layoutDefault_()};}
function layoutParse_(r){try{var e=JSON.parse(r.Rincian);if(e&&typeof e.id==='string'&&e.before&&e.after)return e;}catch(err){}return null;}
function layoutCurrent_(){
  var s=DB._tab('LOG'),n=s.getLastRow()-1;
  if(n<1)return layoutFromEvent_(null);
  var col=DB._kepala.LOG.indexOf('Aksi')+1,actions=s.getRange(2,col,n,1).getValues();
  for(var i=actions.length-1;i>=0;i--){
    if(DB._isi(actions[i][0])!=='V44_LAYOUT')continue;
    var row=DB._baris('LOG',i+2,1,s)[0],e=row&&layoutParse_(row);
    if(e)return layoutFromEvent_(e);
  }
  return layoutFromEvent_(null);
}
// Dashboard presentation metadata only. No reports, profiles, sessions, or export fields.
// Mutations and exports always read authoritative LOG. The short TTL also bounds direct Sheet edits.
function dashboardLayoutCacheKey_(){return 'v45:dashboard-layout:'+idSheet_();}
function dashboardLayoutCacheRead_(cache,key){
  try {var raw=cache.get(key);if(!raw)return undefined;var v=JSON.parse(raw);
    if(v&&v.v===1&&(v.fields===null||(Array.isArray(v.fields)&&v.fields.length<=500&&v.fields.every(function(x){return typeof x==='string';}))))return v.fields;
  }catch(e){}return undefined;
}
function dashboardLayoutFields_(){
  var cache,key,lock,held=false,fields;
  try {cache=CacheService.getScriptCache();key=dashboardLayoutCacheKey_();fields=dashboardLayoutCacheRead_(cache,key);if(fields!==undefined)return fields;
    // Serialize cache population with layout writes. Never wait behind a mutation, or cache a racing read.
    lock=LockService.getScriptLock();held=lock.tryLock(1);
  }catch(e){cache=null;}
  if(!held)return layoutCurrent_().config.dashboard;
  try {fields=dashboardLayoutCacheRead_(cache,key);if(fields!==undefined)return fields;
    fields=layoutCurrent_().config.dashboard;
    try {var raw=JSON.stringify({v:1,fields:fields});if(raw.length<39000)cache.put(key,raw,15);}catch(e){}
    return fields;
  }finally{lock.releaseLock();}
}
function dashboardLayoutInvalidate_(){try{CacheService.getScriptCache().remove(dashboardLayoutCacheKey_());}catch(e){/* 15s maximum cache lifetime; LOG stays authoritative. */}}
function layoutChoices_(){
  return DB.baca('PERTANYAAN').filter(function(q){return q.Divisi!==SEMUA&&q.Aktif==='Ya'&&['angka','rupiah','skala','ceklist','yatidak'].indexOf(q.Tipe)>=0;})
    .map(function(q){return {id:q.ID,label:q.Pertanyaan,divisi:q.Divisi};});
}
function layoutExportChoices_(){var c=aiExportCatalog_();return Object.keys(c).map(function(id){return {id:id,label:c[id].Pertanyaan,divisi:c[id].Divisi};});}
function layoutValidate_(d){
  if(!d||typeof d!=='object'||Array.isArray(d)||Object.keys(d).sort().join(',')!=='dashboard,exportFields,prompt')gagal_('Konfigurasi tidak sah.','FILTER');
  function ids(a,choices){
    if(a===null)return null;
    if(!Array.isArray(a)||a.length>500||new Set(a).size!==a.length||a.some(function(id){return typeof id!=='string'||!choices.some(function(q){return q.id===id;});}))gagal_('Pilihan kolom tidak sah.','FILTER');
    return a.slice();
  }
  if(['lengkap','ringkas','kpi'].indexOf(d.prompt)<0)gagal_('Format instruksi tidak sah.','FILTER');
  return {dashboard:ids(d.dashboard,layoutChoices_()),exportFields:ids(d.exportFields,layoutExportChoices_()),prompt:d.prompt};
}
function layoutAppend_(u,current,next){
  var e={id:Utilities.getUuid(),before:current.config,after:next};
  var json=JSON.stringify(e);if(json.length>39000)gagal_('Konfigurasi terlalu panjang.');
  catat_(u.Nama,'V44_LAYOUT',json);dashboardLayoutInvalidate_();return {revision:e.id,config:next};
}
AKSI.customLayoutGet=function(u){
  customGuard_(u);var events=layoutEvents_(),c=layoutFromEvent_(events[0]);
  return {revision:c.revision,config:c.config,dashboard:layoutChoices_(),exportFields:layoutExportChoices_(),history:events.slice(0,20)};
};
AKSI.customLayoutSave=function(u,d){
  customGuard_(u);var c=layoutCurrent_();
  if(d.expected!==c.revision)gagal_('Konfigurasi sudah berubah. Muat ulang.','CONFLICT');
  return layoutAppend_(u,c,layoutValidate_(d.config));
};
AKSI.customLayoutRollback=function(u,d){
  customGuard_(u);var e=layoutEvents_()[0],c=layoutFromEvent_(e);
  if(!e||d.expected!==c.revision||d.event!==e.id)gagal_('Riwayat sudah berubah. Muat ulang.','CONFLICT');
  // Old dashboard IDs may since have been disabled. Preserve the snapshot; inactive IDs never render.
  return layoutAppend_(u,c,e.before);
};
var layoutDasbor_=AKSI.dasbor;
AKSI.dasbor=function(u,d,token,memo){var r=layoutDasbor_(u,d,token,memo);r.dashboardFields=dashboardLayoutFields_();return r;};

var HALAMAN = [
"<!DOCTYPE html>",
"<html lang=\"id\">",
"<head>",
"<meta charset=\"utf-8\">",
"<link rel=\"stylesheet\" href=\"https://fonts.googleapis.com/css2?family=Figtree:wght@400;600&family=Outfit:wght@600&display=swap\">",
"<style>",
":root{color-scheme:light;--b:#A5641D;--bt:#7E4A12;--e:#B88743;--u:#4B2A8C;--ink:#231a12;--r2:#6a5c4e;--g:#e6dccf;--bg:#fff;--k:#faf5ee;--ok:#1f7a45;--okb:#e5f3ea;--wr:#8a5a00;--wrb:#fdf0d0;--ba:#b3261e;--bab:#fce8e6}",
"*{box-sizing:border-box;min-width:0}",
"body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 Figtree,system-ui,sans-serif;overflow-x:clip}",
"h1,h2,h3{font-family:Outfit,Figtree,sans-serif;line-height:1.12;margin:0;font-weight:600}",
"h1{font-size:clamp(28px,4.4vw,42px);text-wrap:balance}h2{font-size:23px}h3{font-size:18px}",
"p{margin:0}button,input,select,textarea{font:inherit;color:inherit}",
"button{cursor:pointer;min-height:44px;border:1px solid var(--g);background:#fff;border-radius:10px;padding:8px 14px}",
"button:hover{border-color:var(--e)}button:disabled{opacity:.5;cursor:default}",
":focus-visible{outline:3px solid var(--u);outline-offset:2px}",
".p{background:var(--b);border-color:var(--b);color:#fff;font-weight:600}.p:hover{background:var(--bt)}",
".t{border:0;background:none;color:var(--bt);text-decoration:underline;text-underline-offset:3px;padding:8px}",
"input,select,textarea{width:100%;min-height:44px;border:1px solid #cdbfae;border-radius:10px;padding:9px 12px;background:#fff}",
"textarea{min-height:76px;resize:vertical;display:block}",
"label.f{display:block;font-size:14px;color:var(--r2)}label.f>*{margin-top:4px;font-size:16px;color:var(--ink)}",
".w{max-width:1240px;margin:0 auto;padding:0 16px}",
"header{border-bottom:1px solid var(--g)}header .w{display:flex;align-items:center;gap:14px;min-height:68px}",
"header img{height:38px;width:auto;margin-right:auto}header span{font-size:14px;color:var(--r2);text-align:right}",
".demo{background:var(--u);color:#fff;font-size:14px;padding:8px 0}.demo .w{display:flex;gap:8px 14px;align-items:center;flex-wrap:wrap}.demo select{width:auto;min-height:44px;color:var(--ink)}",
"nav{background:var(--b)}nav .w{display:flex;gap:2px;overflow-x:auto;scrollbar-width:none}",
"nav button{flex:none;border:0;border-radius:0;background:none;color:#fff;min-height:50px;border-bottom:4px solid transparent;padding:8px 13px}nav button[aria-current]{border-color:#fff;font-weight:600;background:var(--bt)}",
".sar{background:var(--k);border-bottom:1px solid var(--g);padding:12px 0}.sar .w{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px}",
"main{padding:26px 0 90px}main>.w{display:grid;gap:34px;grid-template-columns:minmax(0,1fr)}",
".sub{color:var(--r2);font-size:15px;margin-top:6px;max-width:70ch}",
".dua{display:grid;grid-template-columns:minmax(0,1.6fr) minmax(0,1fr);gap:34px 44px;align-items:start}",
".ang{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));border-block:1px solid var(--g)}.ang>div{padding:16px 18px;border-left:1px solid var(--g)}.ang>div:first-child{border:0;padding-left:0}",
".ang b{display:block;font:600 clamp(24px,3vw,36px)/1.1 Outfit,sans-serif}.ang span{font-size:14px;color:var(--r2)}",
".bar{display:grid;grid-template-columns:minmax(0,9.5rem) minmax(0,1fr) auto;gap:4px 12px;align-items:center;padding:7px 0;font-size:15px}",
".bar i{display:block;height:14px;background:#efe6da;border-radius:0 4px 4px 0;position:relative}.bar i u{display:block;height:100%;background:var(--b);border-radius:0 4px 4px 0;min-width:2px}",
".kol{display:flex;align-items:flex-end;gap:3px;height:150px;border-bottom:1px solid var(--g)}.kol>div{flex:1;height:100%;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;font-size:13px;color:var(--r2)}",
".kol u{display:block;width:100%;max-width:34px;background:var(--e);border-radius:4px 4px 0 0;min-height:2px}.kol .kini u{background:var(--b)}",
".sb{display:flex;gap:3px;font-size:13px;color:var(--r2)}.sb span{flex:1;text-align:center;white-space:nowrap;overflow:hidden}",
".li{border-top:1px solid var(--g);padding:14px 0;display:grid;gap:6px}.li:last-child{border-bottom:1px solid var(--g)}",
".br{display:flex;flex-wrap:wrap;gap:8px;align-items:center}.br.a{justify-content:space-between}",
".c{display:inline-block;font-size:13px;font-weight:600;border-radius:6px;padding:2px 8px;background:var(--k);color:var(--bt);white-space:nowrap}",
".c.P0,.c.Baru,.c.x{background:var(--bab);color:var(--ba)}.c.P1,.c.w,.c.Diproses{background:var(--wrb);color:var(--wr)}.c.o,.c.Dicek,.c.Selesai{background:var(--okb);color:var(--ok)}",
".c.lap{background:var(--k);color:var(--bt)}.k{font-size:14px;color:var(--r2)}",
".scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:15px}th{text-align:left;font-weight:600;color:var(--r2);font-size:14px}td,th{padding:9px 10px 9px 0;border-bottom:1px solid var(--g);vertical-align:top}td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}",
".pt td,.pt th{padding:4px;text-align:center;font-size:13px}.pt th:first-child,.pt td:first-child{text-align:left;white-space:nowrap;padding-right:10px}",
".kt{display:inline-grid;place-items:center;width:26px;height:26px;border-radius:5px;background:#f3ede4;font-weight:600}.kt.s{background:var(--b);color:#fff}.kt.l{background:var(--e);color:#231a12}.kt.b{background:var(--bab);color:var(--ba)}",
".chip{display:flex;flex-wrap:wrap;gap:8px}.chip button[aria-pressed=true]{background:var(--b);border-color:var(--b);color:#fff;font-weight:600}",
".chip button[aria-pressed=true]::before{content:\"✓ \"}",
".form{max-width:680px;margin:0 auto;width:100%}",
".tn{padding:18px 0;border-top:1px solid var(--g);display:grid;gap:9px}.tn>b{font-weight:600}.tn.salah{background:var(--bab);margin-inline:-12px;padding-inline:12px;border-radius:10px}",
".bag{margin-top:30px;background:var(--b);color:#fff;padding:11px 16px;border-radius:12px;font:600 18px Outfit,sans-serif}",
".st{display:flex;gap:8px;align-items:center}.st button{width:50px;font-size:22px;padding:0;flex:none}.st input{width:110px;text-align:center;font-size:20px;font-weight:600}",
".kaki{position:sticky;bottom:0;background:#fff;border-top:1px solid var(--g);padding:12px 0;margin-top:20px;display:flex;gap:14px;align-items:center;z-index:2}.kaki .p{margin-left:auto;min-width:150px}",
".kaki progress{width:100%;height:8px;accent-color:var(--b)}.kaki>div{flex:1}",
".kotak{background:var(--k);border-radius:12px;padding:16px;display:grid;gap:10px}",
".msk{max-width:400px;margin:7vh auto;display:grid;gap:18px;padding:0 16px}.msk img{width:260px;max-width:80%}",
"dialog{border:0;border-radius:16px;width:min(720px,calc(100vw - 24px));max-height:88vh;padding:22px;overflow:auto;color:var(--ink);background:#fff}dialog::backdrop{background:#231a12aa}",
".g2{display:grid;grid-template-columns:1fr 1fr;gap:12px}.g2 .l{grid-column:1/-1}",
"#info{position:fixed;left:50%;bottom:88px;transform:translateX(-50%);background:var(--ink);color:#fff;border-radius:10px;padding:11px 18px;z-index:99;max-width:92vw;width:max-content}#info:empty{display:none}",
".tq{display:grid;grid-template-columns:auto minmax(0,1fr) auto;gap:12px;align-items:center;border-top:1px solid var(--g);padding:10px 0}.tq.off{opacity:.55}.tq .ur{display:grid}.tq .ur button{min-height:32px;width:44px;padding:0;border:0}",
"@media(max-width:860px){.dua{grid-template-columns:minmax(0,1fr)}.sar .w,.ang{grid-template-columns:repeat(2,minmax(0,1fr))}.ang>div:nth-child(odd){border-left:0;padding-left:0}.ang>div:nth-child(n+3){border-top:1px solid var(--g)}}",
"@media(max-width:560px){header span b{display:block}header img{height:30px}.tq{grid-template-columns:auto minmax(0,1fr)}.tq>.br{grid-column:2}.g2{grid-template-columns:minmax(0,1fr)}.bar{grid-template-columns:minmax(0,7rem) minmax(0,1fr) auto}.kol span.h{display:none}.sb span:nth-child(even){visibility:hidden}}",
"",
"/* DRAF v2: ruang kerja laporan yang mudah dipindai. */",
":root{--bg:#f9f7f3;--g:#e7dfd4;--b:#946022;--bt:#78470f}",
"header{background:#fff}nav{background:#fff;border-bottom:1px solid var(--g)}nav button{color:var(--r2);border-bottom-width:3px}nav button[aria-current]{background:#faf5ee;color:var(--bt);border-color:var(--b)}",
".sar{background:#f2ede5}main>.w{gap:24px}main section,.ang,.filterlap,.tlstats{background:#fff;border:1px solid var(--g);border-radius:14px;padding:16px}",
".ang{padding:0;overflow:hidden}.ang>div:first-child,.ang>div:nth-child(odd){padding-left:18px}",
".filterlap{display:grid;grid-template-columns:minmax(0,2fr) minmax(0,1fr) auto auto;gap:10px;align-items:end}",
".tlstats{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px}.tlstats button{text-align:left;background:var(--k);padding:14px}.tlstats b{display:block;font:600 28px Outfit,sans-serif;color:var(--bt)}",
".pinbaru{font:600 34px Outfit,sans-serif;letter-spacing:.14em;padding:16px 0}",
".form{background:white;padding:20px;border:1px solid var(--g);border-radius:14px}.kaki{bottom:0;padding-bottom:max(12px,env(safe-area-inset-bottom))}",
"@media(max-width:620px){.filterlap{grid-template-columns:1fr 1fr}.filterlap label:first-child{grid-column:1/-1}.filterlap button{width:100%}.tlstats{gap:6px;padding:8px}.tlstats button{padding:8px;font-size:13px}.tlstats b{font-size:25px}.form{padding:12px}}",
"/* V4.1 Mobile: satu aplikasi, navigasi khusus layar sentuh */",
".nav-mobile{display:none}",
"@media(max-width:767px){",
":root{--dock:calc(66px + env(safe-area-inset-bottom,0px))}",
"body{overflow-x:hidden;-webkit-text-size-adjust:100%}",
".w{padding-inline:12px}",
"header .w{min-height:64px;gap:8px}header img{height:auto;width:108px;max-height:32px;object-fit:contain;margin-right:auto}header span{max-width:45%;overflow-wrap:anywhere;text-align:right;font-size:12px;line-height:1.25}header span b{display:block}header button{flex:none;padding:8px 10px}",
".nav-desktop{display:none}.nav-mobile{display:flex;position:fixed;z-index:10;bottom:0;left:0;right:0;height:var(--dock);padding:5px 9px calc(5px + env(safe-area-inset-bottom,0px));align-items:stretch;background:#fff;border-top:1px solid var(--g);border-bottom:0;box-shadow:0 -4px 20px #231a120c;gap:4px}",
".nav-mobile button,.nav-mobile summary{flex:1;min-width:0;border:0;border-radius:10px;padding:6px 3px;min-height:50px;display:flex;flex-direction:column;justify-content:center;align-items:center;gap:3px;font-size:11px;font-weight:600;line-height:1.1;text-align:center;color:var(--r2);background:#fff;cursor:pointer;list-style:none}",
".nav-mobile summary::-webkit-details-marker{display:none}.nav-mobile button[aria-current],.nav-mobile details[open] summary,.nav-mobile summary[data-active]{background:var(--k);color:var(--bt);border:0}",
".nav-mobile .nav-ico{font-size:21px;line-height:1;display:block;pointer-events:none}",
".nav-mobile details{flex:1;min-width:0}.nav-mobile details summary{height:100%}",
".nav-mobile .nav-extra{position:absolute;bottom:calc(100% + 8px);left:10px;right:10px;max-height:55vh;overflow:auto;background:#fff;border:1px solid var(--g);border-radius:14px;padding:8px;box-shadow:0 10px 36px #231a1229;display:grid;grid-template-columns:1fr 1fr;gap:6px}",
".nav-mobile .nav-extra button{font-size:14px;min-height:52px;border:1px solid var(--g);padding:8px;flex-direction:row;gap:7px}",
"main{padding:16px 0 calc(var(--dock) + 25px)}main>.w{gap:16px}main section{padding:12px}.dua{gap:16px}h1{font-size:27px}h2{font-size:21px}h3{font-size:17px}.sub{font-size:14px}",
".msk{max-width:420px;margin:0 auto;padding:clamp(30px,9vh,80px) 24px 24px;gap:20px}.msk img{width:210px;max-width:85%}.msk .p{min-height:52px}",
".sar .w{gap:8px}.sar label,.filterlap label{font-size:12px}.sar input,.sar select,.filterlap input,.filterlap select{padding-inline:8px;min-width:0;width:100%;font-size:16px}",
".form{padding:14px 12px}.tn{padding:15px 0;scroll-margin-bottom:calc(var(--dock) + 70px)}.bag{font-size:17px;margin-top:22px;padding:10px 12px}.chip button{padding:8px 12px}.kaki{bottom:var(--dock);padding:10px 0;gap:8px;z-index:3}.kaki .p{min-width:0;font-size:14px;padding-inline:11px;min-height:48px}.kaki .k{font-size:12px}",
"#info{bottom:calc(var(--dock) + 70px)}dialog{padding:15px;max-height:82vh}.li,.tq{overflow-wrap:anywhere}.c{white-space:normal}.scroll{max-width:100%;overscroll-behavior-inline:contain;-webkit-overflow-scrolling:touch}",
".bar{grid-template-columns:minmax(0,6rem) minmax(0,1fr) auto;gap:6px;font-size:13px}.tlstats button{overflow-wrap:anywhere}.st{flex-wrap:wrap}.st input{max-width:calc(100% - 116px)}",
"}",
"</style>",
"</head>",
"<body>",
"<img id=\"logo\" hidden alt=\"\" src=\"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAggAAACKCAMAAAD4xUKrAAAWfmNhQlgAABZ+anVtYgAAAB5qdW1kYzJwYQARABCAAACqADibcQNjMnBhAAAAFlhqdW1iAAAAR2p1bWRjMm1hABEAEIAAAKoAOJtxA3VybjpjMnBhOjdjODU4ZTA3LWU3NTQtNDg5Ni1hMzQwLWVkODQ0ZWYwMDkzOAAAAAOTanVtYgAAAClqdW1kYzJhcwARABCAAACqADibcQNjMnBhLmFzc2VydGlvbnMAAAAAuGp1bWIAAABEanVtZGNib3IAEQAQgAAAqgA4m3ETYzJwYS5pbmdyZWRpZW50LnYzAAAAABhjMnNowg5AxurAp3mWdIgIWGhMQgAAAGxjYm9yo2lkYzpmb3JtYXRpaW1hZ2UvcG5namluc3RhbmNlSUR4LHhtcDppaWQ6MTVmYTczNDUtYWNjNC00MTdlLTk5NjItNTkzYzBmZDQ5NjNlbHJlbGF0aW9uc2hpcGhwYXJlbnRPZgAAAeJqdW1iAAAAQWp1bWRjYm9yABEAEIAAAKoAOJtxE2MycGEuYWN0aW9ucy52MgAAAAAYYzJzaMQY0HZtGInJs1/rooEi1rsAAAGZY2JvcqJnYWN0aW9uc4KiZmFjdGlvbmtjMnBhLm9wZW5lZGpwYXJhbWV0ZXJzoWtpbmdyZWRpZW50c4GiY3VybHgtc2VsZiNqdW1iZj1jMnBhLmFzc2VydGlvbnMvYzJwYS5pbmdyZWRpZW50LnYzZGhhc2hYINNT2jqfQBdR3vBx4lLe63snSDjZXDlW56FRRn7K44a2pGZhY3Rpb254HWNvbS5hbnRocm9waWMuY2xhdWRlLnByb3ZpZGVkanBhcmFtZXRlcnOheB9jb20uYW50aHJvcGljLm9yaWdpbi1jb25maWRlbmNlZ3Vua25vd25rZGVzY3JpcHRpb254ZkNsYXVkZSBwcm92aWRlZCB0aGlzIGZpbGUgYXQgdGhlIHJlcXVlc3Qgb2YgYSB1c2VyIGFuZCBtYXkgaGF2ZSBjcmVhdGVkIG9yIG1vZGlmaWVkIHRoZSBmaWxlIGNvbnRlbnRzLm1zb2Z0d2FyZUFnZW50oWRuYW1lZkNsYXVkZXJhbGxBY3Rpb25zSW5jbHVkZWT1AAAAyGp1bWIAAABAanVtZGNib3IAEQAQgAAAqgA4m3ETYzJwYS5oYXNoLmRhdGEAAAAAGGMyc2jeD/u9A9+susm2oXHfDi+VAAAAgGNib3KlY2FsZ2ZzaGEyNTZjcGFkTQAAAAAAAAAAAAAAAABkaGFzaFggQvsOJMW2sUnTG1rSJy8CSN3zct/R0BQf+IG+QSHovipkbmFtZW5qdW1iZiBtYW5pZmVzdGpleGNsdXNpb25zgaJlc3RhcnQYIWZsZW5ndGgZFooAAAI+anVtYgAAACdqdW1kYzJjbAARABCAAACqADibcQNjMnBhLmNsYWltLnYyAAAAAg9jYm9ypWNhbGdmc2hhMjU2aXNpZ25hdHVyZXhNc2VsZiNqdW1iZj0vYzJwYS91cm46YzJwYTo3Yzg1OGUwNy1lNzU0LTQ4OTYtYTM0MC1lZDg0NGVmMDA5MzgvYzJwYS5zaWduYXR1cmVqaW5zdGFuY2VJRHgseG1wOmlpZDo2NjkxMjlkZS1kOTZiLTRlN2MtOWM1NS03NGNjM2NiOTc0ZjRyY3JlYXRlZF9hc3NlcnRpb25zg6JjdXJseC1zZWxmI2p1bWJmPWMycGEuYXNzZXJ0aW9ucy9jMnBhLmluZ3JlZGllbnQudjNkaGFzaFgg01PaOp9AF1He8HHiUt7reydIONlcOVbnoVFGfsrjhraiY3VybHgqc2VsZiNqdW1iZj1jMnBhLmFzc2VydGlvbnMvYzJwYS5hY3Rpb25zLnYyZGhhc2hYIEOKvqf1IaoUPoTuJ9DwxRq9MX9Mll7dMvPZ24X93j4TomN1cmx4KXNlbGYjanVtYmY9YzJwYS5hc3NlcnRpb25zL2MycGEuaGFzaC5kYXRhZGhhc2hYIJLhOYb/5rO6tlkm+I2rGBaX8Oj941QSZbhnybohtF5ddGNsYWltX2dlbmVyYXRvcl9pbmZvo2RuYW1lb0FudGhyb3BpYyBGaWxlc2d2ZXJzaW9uZTEuMC4wa3NwZWNWZXJzaW9uZTIuNC4wAAAQOGp1bWIAAAAoanVtZGMyY3MAEQAQgAAAqgA4m3EDYzJwYS5zaWduYXR1cmUAAAAQCGNib3LShFkCEqIBJhghWQIKMIICBjCCAY2gAwIBAgIUQOWgCu7COdC+uIP6BkIFPWdVEwAwCgYIKoZIzj0EAwMwSTEXMBUGA1UEChMOQW50aHJvcGljLCBQQkMxLjAsBgNVBAMTJUFudGhyb3BpYyBDb250ZW50IENyZWRlbnRpYWxzIFJvb3QgQ0EwHhcNMjYwODA3MTg0MzU2WhcNMjgwODA2MTk0MzU2WjBEMRcwFQYDVQQKEw5BbnRocm9waWMsIFBCQzEpMCcGA1UEAxMgQW50aHJvcGljIENsYXVkZSBDb250ZW50IFNpZ25pbmcwWTATBgcqhkjOPQIBBggqhkjOPQMBBwNCAASYegpry1AYBRTVNL1CpTlbROnY3dey+UrsF9C3phYrATN3ZHf93Mo8RQN0KOUuOn19P4oWNFWe5n2/She9N7eTo1gwVjAOBgNVHQ8BAf8EBAMCB4AwFQYDVR0lBA4wDAYKKwYBBAGD6F4CATAMBgNVHRMBAf8EAjAAMB8GA1UdIwQYMBaAFM5R4gSBTmRbI/jjxM+aPpzB11zCMAoGCCqGSM49BAMDA2cAMGQCMDFzHRSeAXrSy1WOzkbhPZ6Km2wGTmZ/2gK18k8BQGXyqz88Rdrz6CTX9flAnYNVxgIwcF9c3fVhqmJKpi+UhasNUMko69cyX6STPfta3Q8EjyzDjzoyrol46FP6VFHhvUcJoWNwYWRZDZ4AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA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\">",
"<div id=\"app\"><p class=\"w\" style=\"padding-block:40px\">Memuat…</p></div>",
"<dialog id=\"dlg\"></dialog>",
"<div id=\"info\" role=\"status\" aria-live=\"polite\"></div>",
"<script>",
"/* ===== ATURAN BERSAMA: dipakai server dan halaman, jadi hasilnya selalu sama ===== */",
"function pecah(s) { return String(s == null ? '' : s).split('|').map(function (x) { return x.trim(); }).filter(String); }",
"function kosong(v) { return v == null || v === '' || (Array.isArray(v) && !v.length); }",
"// Nilai angka dari sebuah jawaban. Ceklis = persen butir yang dicentang.",
"function angkaDari(q, v) {",
"  if (kosong(v) && q.Tipe !== 'ceklist') return null;",
"  if (q.Tipe === 'ceklist') { var o = pecah(q.Pilihan); if (!o.length || v == null) return null; return Math.round(o.filter(function (x) { return v.indexOf(x) >= 0; }).length / o.length * 100); }",
"  if (q.Tipe === 'yatidak') return v === 'Ya' ? 100 : 0;",
"  if (q.Tipe === 'angka' || q.Tipe === 'rupiah' || q.Tipe === 'skala') { var n = Number(v); return isFinite(n) ? n : null; }",
"  return null;",
"}",
"// Aturan: =A,B  !=A  >5  <90  kurang (ceklis belum lengkap)  isi (ada isinya)",
"function cocok(aturan, q, v) {",
"  aturan = String(aturan || '').trim();",
"  if (!aturan) return false;",
"  if (aturan === 'kurang') { var p = angkaDari(q, v || []); return p != null && p < 100; }",
"  if (kosong(v)) return false;",
"  if (aturan === 'isi') return !/^[\\s\\-.]*(tidak ada|tdk ada|ga ada|gak ada|nggak ada|nihil|aman|no|kosong|tidak|sudah aman)?[\\s\\-.]*$/i.test(String(v));",
"  var m = aturan.match(/^(!=|>|<|=)(.*)$/); if (!m) return false;",
"  var d = m[2].split(',').map(function (x) { return x.trim(); });",
"  if (m[1] === '=') return d.indexOf(String(v)) >= 0;",
"  if (m[1] === '!=') return d.indexOf(String(v)) < 0;",
"  var n = angkaDari(q, v), b = Number(m[2]);",
"  return n != null && (m[1] === '>' ? n > b : n < b);",
"}",
"// TampilJika: ID=nilai, ID!=nilai, ID>angka. Induk yang tidak tampil membuat anaknya ikut tersembunyi.",
"function tampil(q, daftar, jawab, dalam) {",
"  var s = String(q.TampilJika || '').trim(); if (!s) return true;",
"  var m = s.match(/^([A-Za-z0-9_]+)\\s*(!=|=|>|<)(.*)$/); if (!m) return true;",
"  var induk = daftar.filter(function (x) { return x.ID === m[1]; })[0];",
"  if (!induk || (dalam || 0) > 5) return false;",
"  if (!tampil(induk, daftar, jawab, (dalam || 0) + 1)) return false;",
"  return cocok(m[2] + m[3], induk, jawab[induk.ID]);",
"}",
"function adaDataPribadi(s) {",
"  var t = String(s || '').replace(/(\\d)[ .\\-](?=\\d)/g, '$1');",
"  return /(?:\\+?62|0)8\\d{7,}/.test(t) || /\\d{16}/.test(t);",
"}",
"",
"/* V3: entri operasional pasien. Referensi P-001 hanya nomor urut laporan, bukan nomor rekam medis. */",
"var V3_FIELDS = {",
"  V3_DOK_ENTRI: [['kode','Kode entri'],['tindakan','Tindakan (custom)'],['tujuan','Tujuan tindakan (umum)'],['anamnesis','Anamnesis', 'status'],['skincare','Edukasi skincare','status'],['kesan','Kesan pasien','kesan'],['lifestyle','Edukasi lifestyle','status'],['followup','Follow up','followup'],['other','Catatan operasional']],",
"  V3_TRP_ENTRI: [['kode','Kode entri'],['tindakan','Treatment / tindakan'],['anamnesis','Anamnesis','status'],['skincare','Edukasi skincare','status'],['kesan','Kesan pasien','kesan'],['lifestyle','Edukasi lifestyle','status'],['followup','Follow up','followup'],['other','Catatan operasional']],",
"  V3_PRW_ENTRI: [['kode','Kode entri'],['tindakan','Tindakan'],['kesan','Kesan pasien','kesan'],['anamnesis','Anamnesis','status'],['tujuan','Tujuan treatment (umum)'],['other','Catatan operasional']],",
"  V3_CS_ENTRI: [['kode','Kode entri'],['hasil','Hasil komunikasi','hasil'],['followup','Follow up','followup'],['respon','Respons tidak dibuka','ya'],['baru','Pasien baru','ya'],['other','Catatan operasional']]",
"};",
"V3_FIELDS.V4_KNS_ENTRI = V3_FIELDS.V4_FO_ENTRI = [['kode','Kode entri pasien (pengganti nama)'],['tindakan','Tindakan (umum)'],['skin_goal','Skin goal (umum)'],['anamnesis','Anamnesis','status'],['complaint','Complaint','complaint'],['komentar','Komentar pasien (umum)'],['kesan','Kesan pasien','kesan'],['other','Masukan untuk dokter (operasional)']];",
"var V3_OPSI = {status:['Sudah dicatat','Belum dicatat','Tidak berlaku'], kesan:['Puas','Netral','Perlu tindak lanjut','Belum diketahui'], followup:['Sudah','Terjadwal','Perlu follow up','Tidak berlaku'], hasil:['Booking','Belum booking','Batal','Belum ada respons','Selesai'], ya:['Ya','Tidak'], complaint:['Tidak ada','Ada, diteruskan ke tim terkait','Ada, perlu tindak lanjut']};",
"function v3Valid(id, rows) {",
"  var f=V3_FIELDS[id]; if(!f || !Array.isArray(rows) || rows.length>30) return false;",
"  var seen=Object.create(null);",
"  return rows.every(function(r) {",
"    if(!r || typeof r!=='object' || Array.isArray(r) || Object.keys(r).some(function(k){return !f.some(function(x){return x[0]===k;});})) return false;",
"    if(typeof r.kode!=='string' || !/^P-[0-9]{3}$/.test(r.kode) || seen[r.kode]) return false; seen[r.kode]=true;",
"    return f.every(function(x){var v=r[x[0]]; if(x[0]==='kode')return true;",
"      if(v==null || v==='')return x[0]==='other';",
"      if(typeof v!=='string' || v.length>120 || adaDataPribadi(v) || /[\\w.+-]+@[\\w.-]+\\.[a-z]{2,}/i.test(v))return false;",
"      return !x[2] || V3_OPSI[x[2]].indexOf(v)>=0;",
"    });",
"  });",
"}",
"function v4ManagerOnly(daftar, divisi) {return divisi.length===1 && divisi[0]==='Manager Klinik' && daftar.some(function(q){return q.Divisi==='Manager Klinik' && /^V4_MGR_/.test(q.ID);});}",
"function v4FormQuestions(daftar,divisi){var custom=divisi.indexOf('Manager Klinik')>=0&&daftar.some(function(q){return q.Divisi==='Manager Klinik'&&/^V4_MGR_/.test(q.ID);});return daftar.filter(function(q){if(q.Divisi==='Semua Staf')return !v4ManagerOnly(daftar,divisi);if(divisi.indexOf(q.Divisi)<0)return false;return !(custom&&q.Divisi==='Manager Klinik'&&!/^V4_MGR_/.test(q.ID));});}",
"function v3Ringkas(j){return (Array.isArray(j.v)?j.v.length:Number(j.n)||0)+' entri';}",
"function v3Selisih(q,jawab){var p=q.ID.replace(/_SELISIH$/,'');var a=jawab[p+'_REVENUE'], b=jawab[p+'_BUDGET'];return kosong(a)||kosong(b)||!isFinite(Number(a))||!isFinite(Number(b))?null:Number(a)-Number(b);}",
"",
"/* ===== HALAMAN ===== */",
"var S = { token: '', p: null, tab: 'ringkas', hari: '', rentang: 14, cabang: '', divisi: '', d: null, f: null, isi: null, bank: 'Semua Staf', tlStatus: 'Terbuka', cari: '', lapStatus: '', tlBatas: 150 };",
"var $ = function (i) { return document.getElementById(i); };",
"var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>\"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); };",
"var simpanDemo = Object.create(null);",
"var simpan = { ambil: function (k) { if(window.DEMO) return simpanDemo[k] || null; try { return JSON.parse(localStorage.getItem('fbl:' + k)); } catch (e) { return null; } }, taruh: function (k, v) { if(window.DEMO) { if(v==null) delete simpanDemo[k]; else simpanDemo[k]=JSON.parse(JSON.stringify(v)); return; } try { v == null ? localStorage.removeItem('fbl:' + k) : localStorage.setItem('fbl:' + k, JSON.stringify(v)); } catch (e) {} } };",
"var angka = function (n) { return Number(n).toLocaleString('id-ID', { maximumFractionDigits: 1 }); };",
"var rp = function (n) { return 'Rp' + angka(Math.round(n)); };",
"var rpS = function (n) { return n >= 1e6 ? 'Rp' + angka(n / 1e6) + ' jt' : rp(n); };",
"var tglT = function (t, p) { return t ? new Date(t + 'T12:00:00Z').toLocaleDateString('id-ID', p === 1 ? { day: 'numeric', month: 'short', timeZone: 'UTC' } : { weekday: 'long', day: 'numeric', month: 'long', timeZone: 'UTC' }) : ''; };",
"var geser = function (t, n) { var d = new Date(t + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };",
"var bagi = function (s) { return String(s || '').split(',').map(function (x) { return x.trim(); }).filter(String); };",
"var infoT; function info(s) { $('info').textContent = s; clearTimeout(infoT); infoT = setTimeout(function () { $('info').textContent = ''; }, 4500); }",
"var sibuk = 0, perfEpoch=0, viewSeq=0, dashMeta=null, dashFlight=null, formFlight=null, loginBusy=false, lastShell=null;",
"var PERF_TTL=15000;",
"function invalidateReads(){perfEpoch++;dashMeta=null;dashFlight=null;formFlight=null;}",
"function panggil(aksi, data) {",
"  var token=S.token, read=['form','dasbor','aiExportOptions','aiExport','customHistory','customLayoutGet'].indexOf(aksi)>=0;",
"  if(!read)invalidateReads();",
"  sibuk++; document.body.setAttribute('aria-busy','true');",
"  return new Promise(function(ya,tidak){",
"    var done=false;",
"    function finish(){if(done)return false;done=true;sibuk=Math.max(0,sibuk-1);if(!sibuk)document.body.removeAttribute('aria-busy');if(!read&&token===S.token)invalidateReads();return true;}",
"    function fail(msg){if(!finish())return;if(token===S.token)info(msg);tidak({});}",
"    function terima(raw){",
"      var r;try{r=JSON.parse(raw);if(!r||typeof r.ok!=='boolean')throw Error('FORMAT');}catch(e){return fail('Respons server tidak valid. Coba lagi.');}",
"      if(!finish())return;",
"      if(token!==S.token)return tidak({kode:'STALE'});",
"      if(r.ok)return ya(r.data);",
"      if(r.kode==='LOGIN')keluarLokal();",
"      info(r.pesan);tidak(r);",
"    }",
"    if(window.DEMO)return setTimeout(function(){try{terima(jalankan(aksi,token,JSON.parse(JSON.stringify(data||{}))));}catch(e){fail('Respons server tidak valid. Coba lagi.');}},60);",
"",
"    google.script.run.withSuccessHandler(terima).withFailureHandler(function(){fail('Tidak tersambung. Periksa internet lalu coba lagi. Isian Anda tidak hilang.');}).api(aksi,token,data||{});",
"  });",
"}",
"var diam = function () {};",
"function salin(t) {",
"  var cad = function () { var a = document.createElement('textarea'); a.value = t; (document.querySelector('dialog[open]') || document.body).appendChild(a); a.select(); var ok = false; try { ok = document.execCommand('copy'); } catch (e) {} a.remove(); if (ok) info('Tersalin. Tinggal tempel di WhatsApp.'); else dialog('<h2>Salin teks ini</h2><textarea id=\"tsalin\" style=\"min-height:300px\">' + esc(t) + '</textarea>'); };",
"  try { navigator.clipboard.writeText(t).then(function () { info('Tersalin. Tinggal tempel di WhatsApp.'); }, cad); } catch (e) { cad(); }",
"}",
"function dialog(h) { var g = $('dlg'); g.innerHTML = h + '<div class=\"br\" style=\"margin-top:16px\"><button data-a=\"tutup\">Tutup</button></div>'; if (!g.open) g.showModal(); g.scrollTop = 0; }",
"function tutup() { if ($('dlg').open) $('dlg').close(); }",
"function pilih(id, o, v, x) { return '<select id=\"' + id + '\" ' + (x || '') + '>' + o.map(function (a) { var k = Array.isArray(a) ? a : [a, a]; return '<option value=\"' + esc(k[0]) + '\"' + (String(k[0]) === String(v) ? ' selected' : '') + '>' + esc(k[1]) + '</option>'; }).join('') + '</select>'; }",
"var cip = function (s, k) { return '<span class=\"c ' + (k == null ? s : k) + '\">' + esc(s) + '</span>'; };",
"var LOGO = $('logo').src;",
"",
"/* ---------- Masuk ---------- */",
"function halamanMasuk() {",
"  $('app').innerHTML = '<form class=\"msk\" id=\"fmasuk\"><img src=\"' + LOGO + '\" alt=\"Fabella Beauty Clinic\"><div><h1>Laporan harian</h1><p class=\"sub\">Masuk dengan nama panggilan dan PIN Anda.</p></div><label class=\"f\">Nama panggilan<input id=\"nama\" autocomplete=\"username\" autocapitalize=\"words\" value=\"' + esc(simpan.ambil('nama') || '') + '\" required></label><label class=\"f\">PIN 6 angka<input id=\"pin\" type=\"password\" inputmode=\"numeric\" maxlength=\"6\" autocomplete=\"current-password\" required></label><button class=\"p\">Masuk</button><p class=\"k\">Lupa PIN? Minta PIN baru ke Direktur.</p><p class=\"k\" style=\"text-align:center\">V4.1 Mobile</p></form>';",
"}",
"function masuk(nama, pin) {",
"  if(loginBusy)return;loginBusy=true;",
"  return panggil('masuk', { nama: nama, pin: pin }).then(function (r) { invalidateReads();viewSeq++;lastShell=null;S.rentang=14;S.token = r.token; S.p = r.profil; S.d = S.f = S.isi = null; S.hari = S.cabang = S.divisi = S.cari = S.lapStatus = ''; S.tlStatus = 'Terbuka'; S.batas = 40; S.tlBatas = 150; simpan.taruh('nama', window.DEMO ? null : r.profil.nama); S.tab = ['Staf','Leader'].indexOf(r.profil.akses)>=0 ? 'isi' : 'ringkas'; muat(); }).catch(diam).finally(function(){loginBusy=false;});",
"}",
"",
"/* ---------- Kerangka ---------- */",
"var pusatK = function () { return S.p.akses === 'Direktur' || S.p.akses === 'Manager'; };",
"function tabs() {",
"  var a = [];",
"  if (['Staf','Leader'].indexOf(S.p.akses)<0) a.push(['ringkas', 'Ringkasan'], ['laporan', 'Laporan'], ['divisi', 'Angka per divisi'], ['tindak', 'Tindak lanjut'], ['patuh', 'Kepatuhan']);",
"  if (S.p.akses === 'Direktur') a.push(['tanya', 'Customization Center']);",
"  if (S.p.akses === 'Direktur') a.push(['staf', 'Staf & PIN'], ['atur', 'Pengaturan']);",
"  if (S.p.divisi.length) a.push(['isi', 'Isi laporan'], ['saya', 'Riwayat saya']);",
"  return a;",
"}",
"function perfDashKey(hari,rentang){return JSON.stringify([hari||'',rentang]);}",
"function perfRoleSame(p){return p&&S.p&&['nama','akses','lingkup','homeBase'].every(function(k){return p[k]===S.p[k];})&&JSON.stringify(p.divisi)===JSON.stringify(S.p.divisi);}",
"function perfLoading(msg){",
"  lastShell=null;",
"  var main=document.querySelector('#app main .w');",
"  var safe='<p class=\"w\" style=\"padding-block:40px\" role=\"status\">'+esc(msg)+'</p>';",
"  if(main){main.innerHTML=safe;var filters=document.querySelector('#app .sar');if(filters)filters.remove();document.querySelectorAll('[data-tab]').forEach(function(b){if(b.dataset.tab===S.tab)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current');});}",
"  else $('app').innerHTML='<header><div class=\"w\"><img src=\"'+LOGO+'\" alt=\"Fabella Beauty Clinic\"><span>'+esc(S.p.nama)+'</span><button data-a=\"akun\">Akun</button></div></header><nav class=\"nav-desktop\"><div class=\"w\">'+tabs().map(function(t){return '<button data-tab=\"'+t[0]+'\">'+esc(t[1])+'</button>';}).join('')+'</div></nav>'+navMobile()+'<main><div class=\"w\">'+safe+'</div></main>';",
"}",
"function muat(mode) {",
"  if(!S.p)return;",
"  var seq=++viewSeq, token=S.token, epoch=perfEpoch, tab=S.tab;",
"",
"  function current(){return S.p&&S.token===token&&perfEpoch===epoch&&viewSeq===seq&&S.tab===tab;}",
"  function failed(){if(current())perfLoading('Gagal memuat. Pilih menu lagi atau muat ulang halaman.');}",
"  if(tab==='isi'||tab==='saya'){",
"    if(S.f)return lukis();",
"    perfLoading('Memuat formulir…');",
"    if(!formFlight||formFlight.epoch!==epoch||formFlight.token!==token){",
"      var f={epoch:epoch,token:token};f.promise=panggil('form',{}).finally(function(){if(formFlight===f)formFlight=null;});formFlight=f;",
"    }",
"    return formFlight.promise.then(function(f){if(!current())return;if(!perfRoleSame(f.profil)){keluarLokal();return info('Akses berubah. Silakan masuk lagi.');}S.f=f;S.isi=null;lukis();}).catch(failed);",
"  }",
"  var hari=S.hari||'',rentang=S.rentang,key=perfDashKey(hari,rentang);",
"  if(mode==='nav'&&S.d&&dashMeta&&dashMeta.token===token&&dashMeta.key===key&&Date.now()-dashMeta.at<PERF_TTL)return lukis();",
"  dashMeta=null;perfLoading('Memuat laporan…');",
"  if(!dashFlight||dashFlight.key!==key||dashFlight.epoch!==epoch||dashFlight.token!==token){",
"    var flight={key:key,epoch:epoch,token:token};",
"    flight.promise=panggil('dasbor',{sampai:hari||undefined,dari:hari?geser(hari,1-rentang):undefined}).finally(function(){if(dashFlight===flight)dashFlight=null;});",
"    dashFlight=flight;",
"  }",
"  return dashFlight.promise.then(function(d){",
"    if(!current())return;",
"    if(!perfRoleSame(d.profil)){keluarLokal();return info('Akses berubah. Silakan masuk lagi.');}",
"    S.d=d;S.hari=d.sampai;dashMeta={key:perfDashKey(S.hari,rentang),token:token,at:Date.now()};lukis();",
"  }).catch(failed);",
"}",
"function navMobile() {",
"  var all=tabs(), keys=['ringkas','laporan','isi','saya'], prim=keys.map(function(k){return all.filter(function(t){return t[0]===k;})[0];}).filter(Boolean);",
"  if(!prim.length)prim=all.slice(0,3);",
"  if(prim.length>3 && all.length>4)prim=prim.slice(0,3);",
"  var rest=all.filter(function(t){return !prim.some(function(p){return p[0]===t[0];});});",
"  var glyph={ringkas:'⌂',laporan:'▤',isi:'＋',saya:'◷',divisi:'▥',tindak:'✓',patuh:'◉',tanya:'?',staf:'♙',atur:'⚙'};",
"  var short={ringkas:'Beranda',laporan:'Laporan',isi:'Isi laporan',saya:'Riwayat'};",
"  function item(t, compact){return '<button type=\"button\" data-tab=\"'+t[0]+'\"'+(S.tab===t[0]?' aria-current=\"page\"':'')+' aria-label=\"'+esc(t[1])+'\"><span class=\"nav-ico\" aria-hidden=\"true\">'+(glyph[t[0]]||'·')+'</span><span>'+esc(compact?(short[t[0]]||t[1]):t[1])+'</span></button>';}",
"  return '<nav class=\"nav-mobile\" aria-label=\"Menu HP\">'+prim.map(function(t){return item(t,true);}).join('')+(rest.length?'<details><summary'+(rest.some(function(t){return t[0]===S.tab;})?' data-active=\"true\"':'')+'><span class=\"nav-ico\" aria-hidden=\"true\">☰</span>Menu</summary><div class=\"nav-extra\">'+rest.map(function(t){return item(t,false);}).join('')+'</div></details>':'')+'</nav>';",
"}",
"function lukis() {",
"  if (!S.p) return halamanMasuk();",
"  var isi = { ringkas: vRingkas, laporan: vLaporan, divisi: vDivisi, tindak: vTindak, patuh: vPatuh, tanya: vTanya, staf: vStaf, atur: vAtur, isi: vIsi, saya: vSaya }[S.tab]();",
"  var saring = ['ringkas', 'laporan', 'divisi', 'tindak', 'patuh'].indexOf(S.tab) >= 0;",
"  var shell = '<header><div class=\"w\"><img src=\"' + LOGO + '\" alt=\"Fabella Beauty Clinic\"><span><b>' + esc(S.p.nama) + '</b> ' + esc(S.p.jabatan || S.p.akses) + '</span><button data-a=\"akun\">Akun</button></div></header>' +",
"    '<nav class=\"nav-desktop\" aria-label=\"Menu\"><div class=\"w\">' + tabs().map(function (t) { return '<button data-tab=\"' + t[0] + '\"' + (S.tab === t[0] ? ' aria-current=\"page\"' : '') + '>' + t[1] + '</button>'; }).join('') + '</div></nav>' + navMobile() +",
"    (saring ? '<div class=\"sar\"><div class=\"w\"><label class=\"f\">Tanggal<input type=\"date\" id=\"shari\" max=\"' + S.d.kini.tgl + '\" value=\"' + S.hari + '\"></label><label class=\"f\">Rentang' + pilih('srentang', [[1, '1 hari'], [7, '7 hari'], [14, '14 hari'], [30, '30 hari'], [60, '60 hari'], [90, '90 hari']], S.rentang) + '</label><label class=\"f\">Cabang' + pilih('scabang', [['', 'Semua cabang']].concat(pecah(S.d.setelan.Cabang)), S.cabang) + '</label><label class=\"f\">Divisi' + pilih('sdivisi', [['', 'Semua divisi']].concat(pecah(S.d.setelan.Divisi)), S.divisi) + '</label></div></div>' : '') +",
"    '';",
"  var main=document.querySelector('#app main .w');",
"  if(main&&lastShell===shell)main.innerHTML=isi;",
"  else {$('app').innerHTML=shell+'<main><div class=\"w\">'+isi+'</div></main>';lastShell=shell;}",
"  var n = document.querySelector('.nav-desktop [aria-current]'); if (n) n.parentNode.scrollLeft = n.offsetLeft - 60;",
"}",
"",
"/* ---------- Hitungan ---------- */",
"function lap(f) { return S.d.laporan.filter(function (r) { return (!S.cabang || r.Cabang === S.cabang) && (!S.divisi || bagi(r.Divisi).indexOf(S.divisi) >= 0) && (!f || f(r)); }); }",
"function tls(f) { return S.d.tl.filter(function (t) { return (!S.cabang || t.Cabang === S.cabang) && (!S.divisi || t.Divisi === S.divisi) && (!f || f(t)); }).sort(function (a, b) { return a.Prioritas.localeCompare(b.Prioritas) || b.Tanggal.localeCompare(a.Tanggal); }); }",
"function stafWajib() { perfIndex();return S.d.staf.filter(function (s) { return s.Aktif === 'Ya' && s.WajibHarian !== 'Tidak' && s.Akses !== 'Direktur' && (!S.divisi || bagi(s.Divisi).indexOf(S.divisi) >= 0) && (!S.cabang || !s.HomeBase || s.HomeBase === 'Rolling' || s.HomeBase === S.cabang || perfBranch.has(JSON.stringify([s.Nama,S.cabang]))); }); }",
"var perfIndexData=null,perfReports=new Map(),perfAttendance=new Map(),perfBranch=new Set(),perfAnswers=new WeakMap();",
"function perfIndex(){",
"  if(perfIndexData===S.d)return;",
"  perfIndexData=S.d;perfReports=new Map();perfAttendance=new Map();perfBranch=new Set();perfAnswers=new WeakMap();",
"  if(!S.d)return;",
"  S.d.laporan.forEach(function(r){var k=JSON.stringify([r.Nama,r.Tanggal]),a=perfReports.get(k)||[];a.push(r);perfReports.set(k,a);perfBranch.add(JSON.stringify([r.Nama,r.Cabang]));});",
"  S.d.hadir.forEach(function(r){var k=JSON.stringify([r.Nama,r.Tanggal]);if(!perfAttendance.has(k))perfAttendance.set(k,r);});",
"}",
"var HR = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];",
"function hadirnya(s, t) {",
"  perfIndex();var h=perfAttendance.get(JSON.stringify([s.Nama,t])); if (h) return h.Status;",
"  return bagi(s.HariLibur).indexOf(HR[new Date(t + 'T12:00:00Z').getUTCDay()]) >= 0 ? 'Libur' : 'Masuk';",
"}",
"// Status staf pada satu tanggal: sudah / belum / libur / lain (melapor di cabang lain)",
"function statusStaf(s, t) {",
"  perfIndex();var r=perfReports.get(JSON.stringify([s.Nama,t]))||[];",
"  if (r.length) return S.cabang && !r.some(function (x) { return x.Cabang === S.cabang; }) ? 'lain' : (r.every(function (x) { return x.Susulan === 'Ya'; }) ? 'susulan' : 'sudah');",
"  return hadirnya(s, t) === 'Masuk' ? 'belum' : 'libur';",
"}",
"function tingkat(t) { var a = stafWajib().map(function (s) { return statusStaf(s, t); }), y = a.filter(function (x) { return x === 'sudah' || x === 'susulan'; }).length, n = a.filter(function (x) { return x === 'belum'; }).length; return { sudah: y, wajib: y + n, belum: n, persen: y + n ? y / (y + n) * 100 : null }; }",
"function hariHari() { var a = []; for (var t = S.d.dari; t <= S.d.sampai; t = geser(t, 1)) a.push(t); return a; }",
"function nilaiQ(id, daftar) { perfIndex();var a=[];daftar.forEach(function(r){var m=perfAnswers.get(r);if(!m){m=new Map();r.jawab.forEach(function(j){if((j.jenis==='entri'&&j.n!=null)||(j.v!==''&&j.v!=null)){var l=m.get(j.i)||[];l.push({r:r,v:j.v,n:j.n});m.set(j.i,l);}});perfAnswers.set(r,m);}var hit=m.get(id)||[];hit.forEach(function(x){a.push(x);});});return a;}",
"function rekap(q, a) {",
"  var n = a.filter(function (x) { return x.n != null; }).map(function (x) { return x.n; }); if (!n.length) return null;",
"  var t = n.reduce(function (x, y) { return x + y; }, 0);",
"  return (['angka','rupiah','entri','selisih'].indexOf(q.Tipe)>=0) && q.Rekap !== 'Rata-rata' ? t : t / n.length;",
"}",
"function tulis(q, v) { return v == null ? '–' : ['rupiah','selisih'].indexOf(q.Tipe)>=0 ? rp(v) : (q.Tipe === 'ceklist' || q.Tipe === 'yatidak') ? angka(Math.round(v)) + '%' : angka(v) + (q.Satuan ? ' ' + q.Satuan : ''); }",
"var omzet = function (daftar) { return rekap({ Tipe: 'rupiah' }, nilaiQ('KSR_OMZET', daftar)); };",
"function adaRahasia(f) { return S.d.laporan.filter(function (r) { return r.PesanRahasia && S.p.akses === 'Direktur' && (!f || f(r)); }); }",
"",
"/* ---------- Ringkasan ---------- */",
"function vRingkas() {",
"  var h = S.hari, t = tingkat(h), kini = lap(function (r) { return r.Tanggal === h; }), buka = tls(function (x) { return x.Status !== 'Selesai'; }), genting = buka.filter(function (x) { return x.Prioritas === 'P0' || x.Prioritas === 'P1'; });",
"  var bl = stafWajib().filter(function (s) { return statusStaf(s, h) === 'belum'; }), oz = omzet(kini), kl = kini.filter(function (r) { return r.Status === 'Baru'; }).length, rh = adaRahasia(function (r) { return r.Tanggal === h; });",
"  var judul = !t.wajib ? 'Belum ada staf yang wajib lapor' : t.belum ? t.sudah + ' dari ' + t.wajib + ' staf sudah lapor' : 'Semua ' + t.wajib + ' staf sudah lapor';",
"  if (genting.length) judul += ', ' + genting.length + ' hal mendesak menunggu';",
"  var cb = pecah(S.d.setelan.Cabang).filter(function (c) { return !S.cabang || c === S.cabang; });",
"  return '<div class=\"br a\"><div><h1>' + judul + '</h1><p class=\"sub\">' + tglT(h) + '. Angka berasal dari laporan staf sendiri, jadi omzet tetap perlu dicocokkan dengan NeoSoft.</p></div><div class=\"br\"><button data-a=\"muat\">Perbarui</button><button class=\"p\" data-a=\"rangkum\">Salin rangkuman</button></div></div>' +",
"    '<div class=\"ang\"><div><b>' + (t.persen == null ? '–' : Math.round(t.persen) + '%') + '</b><span>tingkat lapor</span></div><div><b>' + (oz == null ? '–' : rpS(oz)) + '</b><span>omzet dilaporkan kasir</span></div><div><b>' + buka.length + '</b><span>tindak lanjut terbuka</span></div><div><b>' + kl + '</b><span>laporan belum dicek</span></div></div>' +",
"    (rh.length ? '<div class=\"kotak\"><h3>Pesan khusus Direktur</h3>' + rh.map(function (r) { return '<p><b>' + esc(r.Nama) + '</b>: ' + esc(r.PesanRahasia) + '</p>'; }).join('') + '<p class=\"k\">Hanya terlihat di akun Direktur dan di Google Sheet.</p></div>' : '') +",
"    '<div class=\"dua\"><section><h2>Perlu keputusan atau tindakan</h2><div style=\"margin-top:12px\">' + (genting.slice(0, 8).map(kartuTl).join('') || '<p class=\"sub\">Tidak ada hal mendesak yang terbuka.</p>') + '</div>' + (buka.length > Math.min(genting.length, 8) ? '<button class=\"t\" data-tab=\"tindak\">Lihat semua ' + buka.length + ' tindak lanjut</button>' : '') + '</section>' +",
"    '<section><div class=\"br a\"><h2>Belum lapor (' + bl.length + ')</h2>' + (bl.length ? '<button data-a=\"ingatkan\">Salin pengingat</button>' : '') + '</div><div style=\"margin-top:12px\">' + (bl.map(function (s) { return '<div class=\"li\"><div class=\"br a\"><div><b>' + esc(s.Nama) + '</b><div class=\"k\">' + esc(s.Jabatan) + '</div></div>' + (S.p.akses === 'Koordinator' ? '' : pilih('', [['Masuk', 'Belum lapor'], 'Libur', 'Cuti', 'Sakit', 'Izin'], 'Masuk', 'data-hadir=\"' + esc(s.Nama) + '\" aria-label=\"Status ' + esc(s.Nama) + '\" style=\"width:auto\"')) + '</div></div>'; }).join('') || '<p class=\"sub\">Tidak ada.</p>') + '</div></section></div>' +",
"    '<div class=\"dua\"><section><h2>Omzet dilaporkan dibanding budget harian</h2><div style=\"margin-top:10px\">' + cb.map(function (c) { var o = omzet(kini.filter(function (r) { return r.Cabang === c; })) || 0, b = Number(S.d.setelan['Budget ' + c]) || 0; return '<div class=\"bar\" title=\"' + esc(c) + ': ' + rp(o) + '\"><span>' + esc(c) + '</span><i><u style=\"width:' + (b ? Math.min(100, o / b * 100) : 0) + '%\"></u></i><span><b>' + rpS(o) + '</b>' + (b ? ' dari ' + rpS(b) + ' (' + Math.round(o / b * 100) + '%)' : ', budget belum diisi') + '</span></div>'; }).join('') + '</div></section>' +",
"    '<section><h2>Tingkat lapor harian</h2>' + kolom(hariHari().slice(-14).map(function (x) { return { x: x, v: tingkat(x).persen }; })) + '</section></div>' +",
"    '<section><h2>Angka utama per divisi</h2><p class=\"sub\">Hari ini dibanding rata-rata hari lain yang ada laporannya dalam rentang.</p><div class=\"scroll\" style=\"margin-top:10px\"><table><thead><tr><th>Divisi</th><th>Ukuran</th><th class=\"n\">Hari ini</th><th class=\"n\">Rata-rata</th></tr></thead><tbody>' + utama(kini) + '</tbody></table></div></section>';",
"}",
"function kolom(a) {",
"  return '<div class=\"kol\" style=\"margin-top:14px\" role=\"img\" aria-label=\"Tingkat lapor per hari\">' + a.map(function (d, i) { return '<div class=\"' + (d.x === S.hari ? 'kini' : '') + '\" title=\"' + tglT(d.x) + ': ' + (d.v == null ? 'tidak ada data' : Math.round(d.v) + '%') + '\"><span' + (i === a.length - 1 ? '' : ' class=\"h\"') + '>' + (d.v == null ? '' : Math.round(d.v)) + '</span>' + (d.v == null ? '' : '<u style=\"height:' + d.v * .82 + '%\"></u>') + '</div>'; }).join('') + '</div><div class=\"sb\">' + a.map(function (d) { return '<span>' + Number(d.x.slice(8)) + '</span>'; }).join('') + '</div>';",
"}",
"function utama(kini) {",
"  var tgl = {}, h = ''; lap(function (r) { return r.Tanggal !== S.hari; }).forEach(function (r) { (tgl[r.Tanggal] = tgl[r.Tanggal] || []).push(r); });",
"  pecah(S.d.setelan.Divisi).filter(function (d) { return !S.divisi || d === S.divisi; }).forEach(function (dv) {",
"    var q = S.d.pertanyaan.filter(function (x) { return x.Divisi === dv && x.Aktif === 'Ya' && (x.Tipe === 'angka' || x.Tipe === 'rupiah' || (x.Tipe === 'ceklist' && x.TindakLanjut)) && !x.TampilJika; }).slice(0, 3), ada = 0;",
"    if(Array.isArray(S.d.dashboardFields))q=S.d.dashboardFields.map(function(id){return S.d.pertanyaan.find(function(x){return x.ID===id&&x.Divisi===dv&&x.Aktif==='Ya'&&['angka','rupiah','skala','ceklist','yatidak'].indexOf(x.Tipe)>=0;});}).filter(Boolean);",
"    q.forEach(function (x) {",
"      var v = rekap(x, nilaiQ(x.ID, kini)), l = Object.keys(tgl).map(function (k) { return rekap(x, nilaiQ(x.ID, tgl[k])); }).filter(function (z) { return z != null; }); if (v == null && !l.length) return;",
"      h += '<tr><td>' + (ada++ ? '' : '<b>' + esc(dv) + '</b>') + '</td><td>' + esc(x.Pertanyaan) + '</td><td class=\"n\"><b>' + tulis(x, v) + '</b></td><td class=\"n\">' + (l.length ? tulis(x, l.reduce(function (a, b) { return a + b; }, 0) / l.length) : '–') + '</td></tr>';",
"    });",
"  });",
"  return h || '<tr><td colspan=\"4\">Belum ada laporan pada rentang ini.</td></tr>';",
"}",
"function kartuTl(t) {",
"  var lewat = t.Deadline && t.Status !== 'Selesai' && t.Deadline < S.d.kini.tgl;",
"  return '<div class=\"li\"><div class=\"br\">' + cip(t.Prioritas) + cip(t.Status) + (lewat ? cip('Lewat deadline', 'x') : '') + '<span class=\"k\">' + esc(t.Divisi) + ', ' + esc(t.Cabang) + ', ' + tglT(t.Tanggal, 1) + '</span></div><div class=\"br a\" style=\"flex-wrap:nowrap;align-items:start\"><div><b>' + esc(t.Masalah) + '</b><div>' + esc(t.Uraian) + '</div><div class=\"k\">Pelapor: ' + esc(t.Nama) + (t.PIC ? '. PIC: ' + esc(t.PIC) : '. PIC belum ditunjuk') + (t.Deadline ? '. Deadline ' + tglT(t.Deadline, 1) : '') + '</div>' + (t.Catatan ? '<div class=\"k\">Catatan: ' + esc(t.Catatan) + '</div>' : '') + '</div><button data-tl=\"' + esc(t.ID) + '\">Tangani</button></div></div>';",
"}",
"function teksRangkuman() {",
"  var h = S.hari, t = tingkat(h), kini = lap(function (r) { return r.Tanggal === h; }), o = ['*Rangkuman laporan harian Fabella*', tglT(h) + (S.cabang ? ', ' + S.cabang : ''), '', 'Lapor: ' + t.sudah + ' dari ' + t.wajib + ' staf'];",
"  pecah(S.d.setelan.Cabang).forEach(function (c) { if (S.cabang && c !== S.cabang) return; var v = omzet(kini.filter(function (r) { return r.Cabang === c; })), b = Number(S.d.setelan['Budget ' + c]) || 0; o.push('Omzet ' + c + ': ' + (v == null ? 'belum dilaporkan' : rp(v) + (b ? ' (' + Math.round(v / b * 100) + '% budget)' : ''))); });",
"  var b = tls(function (x) { return x.Status !== 'Selesai' && (x.Prioritas === 'P0' || x.Prioritas === 'P1'); }); o.push('', '*Mendesak (' + b.length + ')*'); b.forEach(function (x) { o.push('- [' + x.Prioritas + '] ' + x.Cabang + ', ' + x.Divisi + ': ' + x.Masalah + ' ' + x.Uraian + (x.PIC ? ' (PIC ' + x.PIC + ')' : '')); });",
"  var bl = stafWajib().filter(function (s) { return statusStaf(s, h) === 'belum'; }); if (bl.length) o.push('', 'Belum lapor: ' + bl.map(function (s) { return s.Nama; }).join(', '));",
"  return o.join('\\n');",
"}",
"",
"/* ---------- Laporan ---------- */",
"function laporanSaring() {",
"  var kata = S.cari.trim().toLowerCase();",
"  return lap(function(r) { return (!S.lapStatus || r.Status === S.lapStatus) && (!kata || [r.Nama,r.Divisi,r.Cabang,r.Shift].join(' ').toLowerCase().indexOf(kata)>=0); });",
"}",
"function vLaporan() {",
"  var a = laporanSaring().sort(function (x, y) { return y.Tanggal.localeCompare(x.Tanggal) || y.Jam.localeCompare(x.Jam); }), n = S.batas || 40;",
"  return '<div class=\"br a\"><div><h1>' + a.length + ' laporan masuk</h1><p class=\"sub\">' + tglT(S.d.dari, 1) + ' sampai ' + tglT(S.d.sampai, 1) + '. Buka laporan untuk memeriksa atau meminta klarifikasi.</p></div><div class=\"br\"><button data-a=\"csv\">Salin ke Excel</button><button class=\"p\" data-a=\"unduhcsv\">Unduh CSV</button></div></div><form id=\"fcari\" class=\"filterlap\"><label class=\"f\">Cari nama, divisi, cabang atau shift<input id=\"lapcari\" type=\"search\" value=\"' + esc(S.cari) + '\" placeholder=\"Cari laporan\"></label><label class=\"f\">Status pemeriksaan' + pilih('lapstatus', [['','Semua status'],'Baru','Dicek','Perlu klarifikasi'], S.lapStatus) + '</label><button class=\"p\">Cari</button><button type=\"button\" data-a=\"resetcari\">Reset</button></form><section>' + (a.slice(0, n).map(function (r) {",
"    return '<div class=\"li\"><div class=\"br a\" style=\"flex-wrap:nowrap\"><div><div class=\"br\"><b>' + esc(r.Nama) + '</b>' + cip(r.Status === 'Baru' ? 'Belum dicek' : r.Status, r.Status === 'Baru' ? 'lap' : r.Status === 'Dicek' ? 'o' : 'w') + (r.Tanda ? cip(r.Tanda + ' perlu perhatian', 'x') : '') + (r.Susulan === 'Ya' ? cip('Susulan', 'w') : '') + '</div><div class=\"k\">' + tglT(r.Tanggal, 1) + ' ' + esc(r.Jam) + ', ' + esc(r.Divisi) + ', ' + esc(r.Cabang) + ', ' + esc(r.Shift) + '</div></div><button data-lap=\"' + esc(r.ID) + '\">Buka</button></div></div>';",
"  }).join('') || '<p class=\"sub\">Belum ada laporan pada rentang dan saringan ini.</p>') + '</section>' + (a.length > n ? '<button data-a=\"lagi\">Tampilkan lagi</button>' : '');",
"}",
"var bacaNilai = function (j, q) { if(j.jenis==='entri'){if(!Array.isArray(j.v))return esc(v3Ringkas(j))+' (rincian terbatas pada pelapor)';return j.v.map(function(r){return '<div class=\"kotak\" style=\"margin-bottom:8px\">'+V3_FIELDS[j.i].map(function(f){return '<div><b>'+esc(f[1])+':</b> '+esc(r[f[0]]||'—')+'</div>';}).join('')+'</div>';}).join('')||'Tidak ada pasien';} if(j.jenis==='selisih')return rp(j.v); if (Array.isArray(j.v)) { var o = q ? pecah(q.Pilihan) : [], k = o.filter(function (x) { return j.v.indexOf(x) < 0; }); return (j.v.map(function (x) { return '✓ ' + esc(x); }).join('<br>') || 'Tidak ada yang dicentang') + (k.length && q && q.TindakLanjut ? '<br><span class=\"k\">Belum: ' + esc(k.join(', ')) + '</span>' : ''); } return q && q.Tipe === 'rupiah' ? rp(j.v) : esc(typeof j.v === 'number' ? angka(j.v) : j.v) + (q && q.Satuan ? ' ' + esc(q.Satuan) : ''); };",
"function isiLaporan(r, bank) {",
"  var g = {}, u = []; r.jawab.forEach(function (j) { if (!g[j.d]) { g[j.d] = []; u.push(j.d); } g[j.d].push(j); });",
"  return u.map(function (d) { return '<h3 style=\"margin-top:20px\">' + esc(d) + '</h3><table><tbody>' + g[d].map(function (j) { var q = bank.filter(function (x) { return x.ID === j.i; })[0]; return '<tr><td style=\"width:55%\">' + esc(j.q) + '</td><td><b>' + bacaNilai(j, q) + '</b> ' + (j.t ? cip('Perlu perhatian', 'x') : '') + '</td></tr>'; }).join('') + '</tbody></table>'; }).join('') + (r.PesanRahasia ? '<div class=\"kotak\" style=\"margin-top:16px\"><b>Pesan khusus Direktur</b><p>' + esc(r.PesanRahasia) + '</p></div>' : '');",
"}",
"function bukaLaporan(id) {",
"  var r = S.d.laporan.filter(function (x) { return x.ID === id; })[0], bisa = S.p.akses !== 'Koordinator' && (r.Nama !== S.p.nama || S.p.akses === 'Direktur');",
"  dialog('<h2>' + esc(r.Nama) + ', ' + tglT(r.Tanggal) + '</h2><p class=\"k\">' + esc(r.Divisi) + '. ' + esc(r.Cabang) + ', ' + esc(r.Shift) + '. Dikirim ' + esc(r.Jam) + (r.Revisi ? ', diubah ' + r.Revisi + ' kali' : '') + (r.DicekOleh ? '. Dicek oleh ' + esc(r.DicekOleh) : '') + '</p>' + isiLaporan(r, S.d.pertanyaan) +",
"    (bisa ? '<div class=\"kotak\" style=\"margin-top:18px\"><label class=\"f\">Catatan untuk staf (terlihat oleh staf)<textarea id=\"ccat\">' + esc(r.CatatanAtasan) + '</textarea></label><div class=\"br\"><button class=\"p\" data-cek=\"Dicek\" data-id=\"' + esc(id) + '\">Tandai sudah dicek</button><button data-cek=\"Perlu klarifikasi\" data-id=\"' + esc(id) + '\">Minta klarifikasi</button></div></div>' : ''));",
"}",
"function csv(unduh) {",
"  var o = [['Tanggal', 'Jam', 'Nama', 'Cabang', 'Shift', 'Divisi', 'Status', 'Pertanyaan', 'Jawaban', 'Angka', 'Perlu perhatian']];",
"  laporanSaring().forEach(function (r) { r.jawab.forEach(function (j) { o.push([r.Tanggal, r.Jam, r.Nama, r.Cabang, r.Shift, j.d, r.Status, j.q, j.jenis==='entri'?v3Ringkas(j):Array.isArray(j.v) ? j.v.join(', ') : j.v, j.n == null ? '' : j.n, j.t ? 'Ya' : '']); }); });",
"  return o.map(function (b) { return b.map(function (x) { x = String(x).replace(/[\\t\\r\\n]+/g, ' '); if (/^\\s*[=+\\-@]/.test(x)) x = \"'\" + x; return unduh ? '\"' + x.replace(/\"/g,'\"\"') + '\"' : x; }).join(unduh ? ',' : '\\t'); }).join(unduh ? '\\r\\n' : '\\n');",
"}",
"",
"function unduhCsv() {",
"  var url=URL.createObjectURL(new Blob(['\\ufeff',csv(true)],{type:'text/csv;charset=utf-8;'}));",
"  var a=document.createElement('a'); a.href=url; a.download='fabella-laporan-'+S.d.dari+'-'+S.d.sampai+'.csv'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(function(){URL.revokeObjectURL(url);},2000);",
"}",
"/* ---------- Angka per divisi ---------- */",
"function vDivisi() {",
"  var dv = S.divisi || S.lihat || (pecah(S.d.setelan.Divisi).filter(function (d) { return S.d.laporan.some(function (r) { return bagi(r.Divisi).indexOf(d) >= 0; }); })[0]) || pecah(S.d.setelan.Divisi)[0];",
"  var semua = S.d.laporan.filter(function (r) { return !S.cabang || r.Cabang === S.cabang; }), daftar = dv === 'Semua Staf' ? semua : semua.filter(function (r) { return bagi(r.Divisi).indexOf(dv) >= 0; }), q = S.d.pertanyaan.filter(function (x) { return x.Divisi === dv && (x.Aktif === 'Ya' || nilaiQ(x.ID, daftar).length); }), hari = hariHari();",
"  var num = q.filter(function (x) { return ['angka', 'rupiah', 'yatidak', 'skala','selisih','entri'].indexOf(x.Tipe) >= 0 || (x.Tipe === 'ceklist' && x.TindakLanjut); }), pil = q.filter(function (x) { return x.Tipe === 'pilihan' || (x.Tipe === 'ceklist' && !x.TindakLanjut); }), tk = q.filter(function (x) { return x.Tipe === 'teks'; });",
"  var opsi = ['Semua Staf'].concat(pecah(S.d.setelan.Divisi));",
"  return '<div><h1>' + esc(dv) + '</h1><p class=\"sub\">' + daftar.length + ' laporan, ' + tglT(S.d.dari, 1) + ' sampai ' + tglT(S.d.sampai, 1) + '.</p>' + (S.divisi ? '' : '<div class=\"chip\" style=\"margin-top:14px\">' + opsi.map(function (d) { return '<button data-lihat=\"' + esc(d) + '\" aria-pressed=\"' + (d === dv) + '\">' + esc(d) + '</button>'; }).join('') + '</div>') + '</div>' +",
"    '<section><h2>Angka</h2><div class=\"scroll\" style=\"margin-top:10px\"><table><thead><tr><th>Ukuran</th><th class=\"n\">Total atau rata-rata</th><th class=\"n\">Per laporan</th><th class=\"n\">Target</th><th>Per hari</th></tr></thead><tbody>' + (num.map(function (x) {",
"      var a = nilaiQ(x.ID, daftar), v = rekap(x, a), rt = a.length ? a.reduce(function (s, z) { return s + (z.n || 0); }, 0) / a.length : null, per = hari.slice(-14).map(function (h) { return { h: h, v: rekap(x, a.filter(function (z) { return z.r.Tanggal === h; })) }; }), mx = Math.max.apply(null, per.map(function (z) { return Math.abs(z.v || 0); })) || 1, tg = x.Target === '' ? null : Number(x.Target), ok = tg != null && rt != null ? (x.Arah === 'Turun' ? rt <= tg : rt >= tg) : null;",
"      return '<tr><td>' + esc(x.Pertanyaan) + (x.Aktif === 'Ya' ? '' : ' ' + cip('Nonaktif', '')) + '</td><td class=\"n\"><b>' + tulis(x, v) + '</b></td><td class=\"n\">' + tulis(x, rt) + '</td><td class=\"n\">' + (tg == null ? '<span class=\"k\">belum diisi</span>' : tulis(x, tg) + '<br>' + (ok == null ? '' : cip(ok ? 'Tercapai' : 'Belum', ok ? 'o' : 'w'))) + '</td><td><div style=\"display:flex;align-items:flex-end;gap:2px;height:34px;width:150px\">' + per.map(function (z) { return '<span title=\"' + tglT(z.h, 1) + ': ' + tulis(x, z.v) + '\" style=\"flex:1;border-radius:2px 2px 0 0;background:' + (z.v == null ? '#efe6da' : 'var(--b)') + ';height:' + (z.v == null ? 2 : Math.max(2, Math.abs(z.v) / mx * 34)) + 'px\"></span>'; }).join('') + '</div></td></tr>';",
"    }).join('') || '<tr><td colspan=\"5\">Belum ada pertanyaan angka.</td></tr>') + '</tbody></table></div><p class=\"k\" style=\"margin-top:8px\">Target dibandingkan dengan rata-rata per laporan. Tetapkan target setelah ada data dasar 1 sampai 2 bulan.</p></section>' +",
"    (pil.length ? '<section><h2>Pilihan jawaban</h2><div class=\"dua\" style=\"grid-template-columns:repeat(auto-fit,minmax(min(100%,340px),1fr));margin-top:12px\">' + pil.map(function (x) { var a = nilaiQ(x.ID, daftar), h = {}; a.forEach(function (z) { [].concat(z.v).forEach(function (o) { h[o] = (h[o] || 0) + 1; }); }); return '<div><b>' + esc(x.Pertanyaan) + '</b>' + (Object.keys(h).sort(function (m, n) { return h[n] - h[m]; }).map(function (k) { return '<div class=\"bar\" title=\"' + esc(k) + ': ' + h[k] + '\"><span>' + esc(k) + '</span><i><u style=\"width:' + h[k] / a.length * 100 + '%\"></u></i><span>' + h[k] + ' (' + Math.round(h[k] / a.length * 100) + '%)</span></div>'; }).join('') || '<p class=\"k\">Belum ada jawaban.</p>') + '</div>'; }).join('') + '</div></section>' : '') +",
"    (tk.length ? '<section><h2>Catatan tertulis terbaru</h2>' + tk.map(function (x) { var a = nilaiQ(x.ID, daftar).sort(function (m, n) { return n.r.Tanggal.localeCompare(m.r.Tanggal); }).slice(0, 5); return a.length ? '<div class=\"li\"><b>' + esc(x.Pertanyaan) + '</b>' + a.map(function (z) { return '<div><span class=\"k\">' + tglT(z.r.Tanggal, 1) + ', ' + esc(z.r.Nama) + ':</span> ' + esc(z.v) + '</div>'; }).join('') + '</div>' : ''; }).join('') + '</section>' : '');",
"}",
"",
"/* ---------- Tindak lanjut ---------- */",
"function tlLewat(t) { return t.Status !== 'Selesai' && !!t.Deadline && t.Deadline < S.d.kini.tgl; }",
"function vTindak() {",
"  var semua = tls(), terbuka = semua.filter(function(t){return t.Status !== 'Selesai';}), lewat = terbuka.filter(tlLewat), belumPIC = terbuka.filter(function(t){return !t.PIC;});",
"  var a = semua.filter(function (t) { return S.tlStatus === 'Semua' || (S.tlStatus === 'Terbuka' ? t.Status !== 'Selesai' : S.tlStatus === 'Lewat deadline' ? tlLewat(t) : S.tlStatus === 'Tanpa PIC' ? t.Status !== 'Selesai' && !t.PIC : t.Status === S.tlStatus); }).sort(function(a,b){return Number(tlLewat(b))-Number(tlLewat(a)) || a.Prioritas.localeCompare(b.Prioritas) || (a.Deadline||'9999').localeCompare(b.Deadline||'9999') || b.Tanggal.localeCompare(a.Tanggal);}), h = Object.create(null);",
"  tls().forEach(function (t) { h[t.Masalah] = (h[t.Masalah] || 0) + 1; }); var ul = Object.keys(h).filter(function (k) { return h[k] > 1; }).sort(function (x, y) { return h[y] - h[x]; }).slice(0, 6), mx = h[ul[0]] || 1;",
"  return '<div><h1>' + a.length + ' tindak lanjut ' + (S.tlStatus === 'Semua' ? '' : S.tlStatus.toLowerCase()) + '</h1><p class=\"sub\">Muncul otomatis dari jawaban yang memenuhi aturan di menu Pertanyaan. P0 kritis, P1 penting hari ini, P2 minggu ini, P3 pengembangan.</p><div class=\"chip\" style=\"margin-top:14px\">' + ['Terbuka', 'Lewat deadline', 'Tanpa PIC', 'Baru', 'Diproses', 'Selesai', 'Semua'].map(function (x) { return '<button data-tls=\"' + x + '\" aria-pressed=\"' + (x === S.tlStatus) + '\">' + x + '</button>'; }).join('') + '</div></div><div class=\"tlstats\"><button data-tls=\"Terbuka\"><b>' + terbuka.length + '</b>Terbuka</button><button data-tls=\"Lewat deadline\"><b>' + lewat.length + '</b>Lewat deadline</button><button data-tls=\"Tanpa PIC\"><b>' + belumPIC.length + '</b>Tanpa PIC</button></div><div class=\"dua\"><section>' + (a.slice(0, S.tlBatas).map(kartuTl).join('') || '<p class=\"sub\">Tidak ada.</p>') + (a.length > S.tlBatas ? '<button data-a=\"lagitl\">Tampilkan lagi</button>' : '') + '</section><section><h2>Yang paling sering berulang</h2><p class=\"sub\">Masalah berulang biasanya soal sistem, alat, atau SOP, bukan orangnya.</p><div style=\"margin-top:10px\">' + (ul.map(function (k) { return '<div class=\"bar\" title=\"' + h[k] + ' kali\"><span>' + esc(k) + '</span><i><u style=\"width:' + h[k] / mx * 100 + '%\"></u></i><b>' + h[k] + '</b></div>'; }).join('') || '<p class=\"k\">Belum ada yang berulang.</p>') + '</div></section></div>';",
"}",
"function bukaTl(id) {",
"  var t = S.d.tl.filter(function (x) { return x.ID === id; })[0];",
"  dialog('<h2>' + esc(t.Masalah) + '</h2><p class=\"k\">' + esc(t.Nama) + ', ' + esc(t.Divisi) + ', ' + esc(t.Cabang) + ', ' + tglT(t.Tanggal) + '</p><p style=\"margin:12px 0\">' + esc(t.Uraian) + '</p><div class=\"g2\"><label class=\"f\">Status' + pilih('tst', ['Baru', 'Diproses', 'Selesai'], t.Status) + '</label><label class=\"f\">Prioritas' + pilih('tpr', [['P0', 'P0 Kritis'], ['P1', 'P1 Penting'], ['P2', 'P2 Minggu ini'], ['P3', 'P3 Pengembangan']], t.Prioritas) + '</label><label class=\"f\">PIC<input id=\"tpic\" list=\"namastaf\" value=\"' + esc(t.PIC) + '\"></label><label class=\"f\">Deadline<input id=\"tdl\" type=\"date\" value=\"' + esc(t.Deadline) + '\"></label><label class=\"f l\">Tindakan atau hasil penyelesaian<textarea id=\"tcat\">' + esc(t.Catatan) + '</textarea></label></div><datalist id=\"namastaf\">' + S.d.staf.map(function (s) { return '<option value=\"' + esc(s.Nama) + '\">'; }).join('') + '</datalist><div class=\"br\" style=\"margin-top:14px\"><button class=\"p\" data-simpantl=\"' + esc(id) + '\">Simpan</button></div>');",
"}",
"",
"/* ---------- Kepatuhan ---------- */",
"function vPatuh() {",
"  var hari = hariHari().slice(-31), st = stafWajib(), hp = hari.map(tingkat), y = 0, n = 0; hp.forEach(function (x) { y += x.sudah; n += x.wajib; });",
"  return '<div><h1>' + (n ? Math.round(y / n * 100) + '% laporan masuk' : 'Belum ada data') + '</h1><p class=\"sub\">Dipakai untuk melihat kebiasaan melapor. Selama masa uji coba jangan dijadikan dasar sanksi. Klik kotak untuk menandai libur, cuti, sakit, atau izin.</p></div><section><div class=\"br k\" style=\"margin-bottom:10px\"><span class=\"kt s\">✓</span> Lapor <span class=\"kt l\">S</span> Susulan <span class=\"kt b\">!</span> Belum <span class=\"kt\">–</span> Libur, cuti, sakit, izin</div><div class=\"scroll\"><table class=\"pt\"><thead><tr><th>Staf</th>' + hari.map(function (h) { return '<th>' + Number(h.slice(8)) + '</th>'; }).join('') + '<th>Lapor</th></tr></thead><tbody>' + st.map(function (s) {",
"    var a = 0, b = 0; var k = hari.map(function (h) { var x = statusStaf(s, h), g = { sudah: ['s', '✓'], susulan: ['l', 'S'], belum: ['b', '!'], libur: ['', '–'], lain: ['', '•'] }[x]; if (x === 'sudah' || x === 'susulan') { a++; b++; } if (x === 'belum') b++; var kl = (x === 'belum' || x === 'libur') && S.p.akses !== 'Koordinator'; return '<td><' + (kl ? 'button data-ubahhadir=\"' + esc(s.Nama) + '|' + h + '\" style=\"min-height:0;border:0;padding:0\" ' : 'span ') + 'class=\"kt ' + g[0] + '\" title=\"' + esc(s.Nama) + ', ' + tglT(h, 1) + ': ' + (x === 'libur' ? hadirnya(s, h) : x) + '\">' + g[1] + '</' + (kl ? 'button' : 'span') + '></td>'; }).join('');",
"    return '<tr><td>' + esc(s.Nama) + '</td>' + k + '<td><b>' + (b ? Math.round(a / b * 100) + '%' : '–') + '</b></td></tr>';",
"  }).join('') + '</tbody></table></div></section>';",
"}",
"",
"/* ---------- Pertanyaan ---------- */",
"var JENIS = [['angka', 'Angka'], ['rupiah', 'Rupiah'], ['yatidak', 'Ya atau Tidak'], ['pilihan', 'Pilih satu'], ['ceklist', 'Ceklis (boleh banyak)'], ['skala', 'Skala 1 sampai 5'], ['teks', 'Tulisan'], ['entri','Entri pasien (sistem)'], ['selisih','Selisih otomatis (sistem)']];",
"var jenisT = function (t) { return (JENIS.filter(function (j) { return j[0] === t; })[0] || ['', t])[1]; };",
"/* V4.5: admin-only layout settings, no raw data in export choices. */",
"function layoutOpen(){",
"  if(!S.p||S.p.akses!=='Direktur')return;",
"  var token=S.token; return panggil('customLayoutGet',{}).then(function(r){if(!S.p||S.p.akses!=='Direktur'||S.token!==token||S.tab!=='tanya')return;S.layout=r;S.layoutDraft=null;layoutEdit();}).catch(diam);",
"}",
"function layoutEdit(draft){",
"  var r=S.layout,c=draft||r.config;",
"  function choices(key,list){",
"    var selected=c[key],all=selected===null;",
"    return '<label class=\"br\"><input style=\"width:auto\" type=\"checkbox\" id=\"lc_'+key+'\"'+(all?' checked':'')+'> '+(key==='dashboard'?'Gunakan KPI bawaan':'Sertakan semua metrik yang diperbolehkan')+'</label><div style=\"max-height:220px;overflow:auto;border:1px solid var(--g);padding:8px\">'+list.map(function(q){return '<label class=\"br\" style=\"align-items:center\"><input style=\"width:auto;min-height:26px\" type=\"checkbox\" data-lc=\"'+key+'\" value=\"'+esc(q.id)+'\"'+(selected&&selected.indexOf(q.id)>=0?' checked':'')+'> '+esc(q.divisi)+' · '+esc(q.label)+'</label>';}).join('')+'</div>';",
"  }",
"  dialog('<h2>Dashboard &amp; AI Export</h2><p class=\"sub\">Pilih KPI ringkasan dan metrik yang boleh dikirim ke Claude. Hilangkan centang bawaan untuk memilih sendiri.</p><h3 style=\"margin-top:16px\">KPI ringkasan</h3>'+choices('dashboard',r.dashboard)+'<h3 style=\"margin-top:16px\">Metrik ekspor AI</h3>'+choices('exportFields',r.exportFields)+'<p class=\"k\">Hanya katalog aman; field baru, identitas, dan teks bebas tidak dapat diekspor.</p><label class=\"f\">Instruksi Claude'+pilih('lc_prompt',[['lengkap','Analisis lengkap'],['ringkas','Executive summary'],['kpi','Fokus KPI']],c.prompt)+'</label><div class=\"br\" style=\"margin-top:14px\"><button data-a=\"layoutPreview\" class=\"p\">Preview pengaturan</button><button data-a=\"layoutHistory\">Riwayat &amp; rollback</button></div>');",
"}",
"function layoutRead(){",
"  function chosen(key){return $('lc_'+key).checked?null:Array.from(document.querySelectorAll('[data-lc=\"'+key+'\"]:checked')).map(function(e){return e.value;});}",
"  return {dashboard:chosen('dashboard'),exportFields:chosen('exportFields'),prompt:$('lc_prompt').value};",
"}",
"function layoutPreview(){",
"  var c=S.layoutDraft=layoutRead(),r=S.layout;",
"  function names(key){return c[key]===null?'Bawaan / semua yang diperbolehkan':c[key].map(function(id){var q=r[key].find(function(x){return x.id===id;});return q?esc(q.divisi+' · '+q.label):'';}).join('<br>')||'Tidak ada metrik';}",
"  dialog('<h2>Preview pengaturan</h2><h3>KPI ringkasan</h3><p>'+names('dashboard')+'</p><h3>Metrik AI</h3><p>'+names('exportFields')+'</p><p>Format: '+esc(c.prompt)+'</p><div class=\"br\"><button data-a=\"layoutBack\">Edit kembali</button><button class=\"p\" data-a=\"layoutApply\">Simpan perubahan</button></div>');",
"}",
"function layoutHistory(){",
"  var h=S.layout.history;",
"  dialog('<h2>Riwayat dashboard &amp; ekspor</h2>'+ (h.map(function(e,i){return '<div class=\"li\"><b>'+esc(e.waktu)+' · '+esc(e.oleh)+'</b><span class=\"k\">KPI: '+(e.after.dashboard===null?'bawaan':e.after.dashboard.length)+' · Ekspor: '+(e.after.exportFields===null?'semua aman':e.after.exportFields.length)+' · '+esc(e.after.prompt)+'</span>'+(i===0?'<button data-a=\"layoutRollback\">Pulihkan konfigurasi sebelumnya</button>':'')+'</div>';}).join('')||'<p>Belum ada perubahan.</p>')+'<button data-a=\"layoutBack\">Kembali</button>');",
"}",
"function layoutApply(rollback){",
"  if(!S.p||S.p.akses!=='Direktur')return;",
"  var r=S.layout;",
"  if(rollback&&!confirm('Pulihkan pengaturan sebelumnya tanpa mengubah laporan?'))return;",
"  return panggil(rollback?'customLayoutRollback':'customLayoutSave',rollback?{expected:r.revision,event:r.history[0].id}:{expected:r.revision,config:S.layoutDraft}).then(function(){tutup();info('Pengaturan tersimpan.');muat();}).catch(diam);",
"}",
"function layoutActions(a){",
"  switch(a){case 'layoutOpen':return layoutOpen();case 'layoutPreview':return layoutPreview();case 'layoutHistory':S.layoutDraft=layoutRead();return layoutHistory();case 'layoutBack':return layoutEdit(S.layoutDraft);case 'layoutApply':return layoutApply(false);case 'layoutRollback':return layoutApply(true);}",
"}",
"",
"function vTanya() {",
"  var a = S.d.pertanyaan.filter(function (q) { return q.Divisi === S.bank; }), opsi = ['Semua Staf'].concat(pecah(S.d.setelan.Divisi)), h = a.filter(function (q) { return q.Aktif === 'Ya'; }).length;",
"  return '<div class=\"br a\"><div><h1>Form Builder · ' + esc(S.bank === 'Semua Staf' ? 'untuk semua staf' : S.bank) + '</h1><p class=\"sub\">' + h + ' aktif. Atur kolom, KPI dan kondisi per divisi. Tinjau sebelum simpan; laporan lama tetap tersimpan.</p></div><div class=\"br\"><button data-a=\"layoutOpen\">Dashboard &amp; AI Export</button><button data-a=\"coba\">Lihat formulirnya</button><button class=\"p\" data-ubahq=\"\">Tambah kolom</button></div></div><div class=\"chip\">' + opsi.map(function (d) { return '<button data-bank=\"' + esc(d) + '\" aria-pressed=\"' + (d === S.bank) + '\">' + esc(d) + '</button>'; }).join('') + '</div><section>' + (a.map(function (q, i) {",
"    return '<div class=\"tq ' + (q.Aktif === 'Ya' ? '' : 'off') + '\"><div class=\"ur\"><button data-geser=\"' + i + '|-1\" aria-label=\"Naikkan\"' + (i ? '' : ' disabled') + '>▲</button><button data-geser=\"' + i + '|1\" aria-label=\"Turunkan\"' + (i < a.length - 1 ? '' : ' disabled') + '>▼</button></div><div><b>' + esc(q.Pertanyaan) + '</b><div class=\"k\">' + jenisT(q.Tipe) + (q.Satuan ? ' (' + esc(q.Satuan) + ')' : '') + (q.Wajib === 'Ya' ? ', wajib' : ', boleh kosong') + (q.Target !== '' ? ', target ' + esc(q.Target) : '') + (q.TampilJika ? ', pertanyaan lanjutan' : '') + (q.TindakLanjut ? ', tindak lanjut ' + esc(q.Prioritas) : '') + '</div></div><div class=\"br\"><button data-ubahq=\"' + esc(q.ID) + '\">Ubah</button><button data-customhist=\"' + esc(q.ID) + '\">Riwayat</button><button data-aktif=\"' + esc(q.ID) + '\">' + (q.Aktif === 'Ya' ? 'Matikan' : 'Aktifkan') + '</button></div></div>';",
"  }).join('') || '<p class=\"sub\">Belum ada pertanyaan. Tambahkan yang pertama.</p>') + '</section>';",
"}",
"function bukaTanya(id, draft) {",
"  var original = S.d.pertanyaan.filter(function (x) { return x.ID === id; })[0] || { ID: '', Divisi: S.bank, Pertanyaan: '', Tipe: 'angka', Pilihan: '', Satuan: '', Rekap: 'Jumlah', Wajib: 'Ya', Target: '', Arah: '', TindakLanjut: '', Prioritas: 'P2', TampilJika: '', Keterangan: '', Aktif: 'Ya' };",
"  var q = draft || original; S.q = q; S.qOriginal = id ? original : null; var tj = String(q.TampilJika).match(/^([A-Za-z0-9_]+)\\s*(!=|=|>|<)(.*)$/) || ['', '', '=', ''];",
"  dialog('<h2>' + (id ? 'Ubah pertanyaan' : 'Tambah pertanyaan') + '</h2><p class=\"k\" style=\"margin:6px 0 14px\">' + (id ? 'Kalau maknanya berubah, lebih baik matikan yang lama lalu tambah baru supaya grafiknya tidak tercampur.' : '') + '</p><div class=\"g2\"><label class=\"f l\">Pertanyaan<input id=\"qt\" value=\"' + esc(q.Pertanyaan) + '\"></label><label class=\"f\">Divisi' + pilih('qd', ['Semua Staf'].concat(pecah(S.d.setelan.Divisi)), q.Divisi) + '</label><label class=\"f\">Jenis jawaban' + pilih('qj', JENIS, q.Tipe) + '</label><label class=\"f l\" id=\"wpil\">Pilihan jawaban, satu per baris<textarea id=\"qp\">' + esc(pecah(q.Pilihan).join('\\n')) + '</textarea></label><label class=\"f wang\">Satuan<input id=\"qs\" value=\"' + esc(q.Satuan) + '\" placeholder=\"pasien, menit, konten\"></label><label class=\"f wang\">Cara merekap' + pilih('qr', [['Jumlah', 'Dijumlahkan'], ['Rata-rata', 'Dirata-rata']], q.Rekap || 'Jumlah') + '</label><label class=\"f wtar\">Target per laporan (boleh kosong)<input id=\"qg\" inputmode=\"decimal\" value=\"' + esc(q.Target) + '\"></label><label class=\"f wtar\">Yang lebih baik' + pilih('qa', [['', 'Makin tinggi'], ['Turun', 'Makin rendah']], q.Arah === 'Turun' ? 'Turun' : '') + '</label><label class=\"f\">Wajib diisi?' + pilih('qw', [['Ya', 'Wajib'], ['Tidak', 'Boleh kosong']], q.Wajib) + '</label><label class=\"f\">Petunjuk kecil di bawah pertanyaan<input id=\"qk\" value=\"' + esc(q.Keterangan) + '\"></label><label class=\"f\">Jadi tindak lanjut kalau jawabannya<input id=\"qf\" value=\"' + esc(q.TindakLanjut) + '\" placeholder=\"kosong = tidak pernah\"></label><label class=\"f\">Prioritas' + pilih('qpr', [['P0', 'P0 Kritis'], ['P1', 'P1 Penting'], ['P2', 'P2 Minggu ini'], ['P3', 'P3 Pengembangan']], q.Prioritas || 'P2') + '</label><p class=\"k l\">Contoh aturan: <b>=Tidak</b>, <b>!=Pas</b>, <b>&gt;0</b>, <b>&lt;5</b>, <b>kurang</b> (ceklis belum lengkap), <b>isi</b> (ada tulisannya).</p><label class=\"f l\">Hanya muncul kalau pertanyaan ini' + pilih('qi', [['', 'Selalu muncul']].concat(S.d.pertanyaan.filter(function (x) { return x.Divisi === q.Divisi && x.ID !== q.ID; }).map(function (x) { return [x.ID, x.Pertanyaan]; })), tj[1]) + '</label><label class=\"f\">dijawab' + pilih('qo', [['=', 'sama dengan'], ['!=', 'selain'], ['>', 'lebih dari'], ['<', 'kurang dari']], tj[2]) + '</label><label class=\"f\">nilai<input id=\"qn\" value=\"' + esc(tj[3]) + '\"></label></div><div class=\"br\" style=\"margin-top:16px\"><button class=\"p\" data-a=\"simpanq\">Preview perubahan</button></div>');",
"  aturJenis();",
"}",
"function customPreview(q){",
"  var sample=Object.assign({},q,{ID:q.ID||'V44_PREVIEW'});",
"  dialog('<h2>Preview perubahan</h2><p class=\"k\">'+esc(q.Divisi)+' · '+esc(jenisT(q.Tipe))+' · '+(q.Wajib==='Ya'?'Wajib':'Opsional')+'</p><div class=\"contoh\">'+badanForm([sample],{})+'</div><p class=\"k\">Perubahan berlaku setelah diterapkan. Kolom baru yang belum disetujui untuk ekspor AI tidak ikut diekspor.</p><div class=\"br\"><button data-a=\"customBack\">Kembali</button><button class=\"p\" data-a=\"customApply\">Terapkan perubahan</button></div>');",
"}",
"function customHistory(id){",
"  return panggil('customHistory',{id:id}).then(function(r){var a=r.events||[];dialog('<h2>Riwayat kolom</h2>'+ (a.map(function(e,i){return '<section><b>'+esc(e.waktu)+' · '+esc(e.oleh)+'</b><p class=\"k\">'+esc(e.kind)+' · '+esc(e.after.Pertanyaan)+' ('+esc(e.after.Aktif)+')</p>'+ (i===0&&r.canRollback?'<button data-customrollback=\"'+esc(id)+'\" data-event=\"'+esc(e.id)+'\">Pulihkan sebelum perubahan ini</button>':'')+'</section>';}).join('')||'<p>Belum ada riwayat V4.4.</p>')+'<p class=\"k\">Pemulihan hanya mengubah konfigurasi, bukan laporan.</p>');}).catch(diam);",
"}",
"function aturJenis() { var j = $('qj').value, ang = j === 'angka' || j === 'rupiah'; $('wpil').hidden = !(j === 'pilihan' || j === 'ceklist'); document.querySelectorAll('.wang').forEach(function (e) { e.hidden = !ang; }); document.querySelectorAll('.wtar').forEach(function (e) { e.hidden = j === 'pilihan' || j === 'teks'; }); }",
"",
"/* ---------- Staf & pengaturan ---------- */",
"function vStaf() {",
"  return '<div class=\"br a\"><div><h1>' + S.d.staf.filter(function (s) { return s.Aktif === 'Ya'; }).length + ' akun aktif</h1><p class=\"sub\">PIN baru ditampilkan sekali saat akun dibuat atau direset. Bagikan lewat chat pribadi, jangan di grup. Matikan akun di hari terakhir staf bekerja.</p></div><div class=\"br\">' + (S.d.link ? '<a href=\"' + esc(S.d.link) + '\" target=\"_blank\" rel=\"noopener\">Buka Google Sheet</a>' : '') + '<button class=\"p\" data-ubahs=\"\">Tambah staf</button></div></div><div class=\"scroll\"><table><thead><tr><th>Nama</th><th>Jabatan</th><th>Divisi formulir</th><th>Akses</th><th>Home base</th><th>PIN</th><th></th></tr></thead><tbody>' + S.d.staf.map(function (s) { return '<tr' + (s.Aktif === 'Ya' ? '' : ' style=\"opacity:.55\"') + '><td><b>' + esc(s.Nama) + '</b></td><td>' + esc(s.Jabatan) + (s.Aktif === 'Ya' ? '' : ' (nonaktif)') + '</td><td>' + esc(s.Divisi) + '</td><td>' + esc(s.Akses) + (s.Lingkup ? '<div class=\"k\">' + esc(s.Lingkup) + '</div>' : '') + '</td><td>' + esc(s.HomeBase || 'Rolling') + '</td><td><span class=\"k\">Reset via Ubah</span></td><td><button data-ubahs=\"' + esc(s.Nama) + '\">Ubah</button></td></tr>'; }).join('') + '</tbody></table></div>';",
"}",
"function bukaStaf(nama) {",
"  var s = S.d.staf.filter(function (x) { return x.Nama === nama; })[0] || { Nama: '', Jabatan: '', Divisi: '', Akses: 'Staf', Lingkup: '', HomeBase: 'Rolling', HariLibur: '', WajibHarian: 'Ya', Aktif: 'Ya', Catatan: '' }, c = pecah(S.d.setelan.Cabang), cen = function (n, o, v) { return '<div class=\"chip\" id=\"' + n + '\">' + o.map(function (x) { return '<button type=\"button\" data-cen value=\"' + esc(x) + '\" aria-pressed=\"' + (bagi(v).indexOf(x) >= 0) + '\">' + esc(x) + '</button>'; }).join('') + '</div>'; };",
"  S.s = nama;",
"  dialog('<h2>' + (nama ? esc(nama) : 'Tambah staf') + '</h2><div class=\"g2\" style=\"margin-top:14px\"><label class=\"f\">Nama panggilan<input id=\"snama\" value=\"' + esc(s.Nama) + '\"' + (nama ? ' disabled' : '') + '></label><label class=\"f\">Jabatan<input id=\"sjab\" value=\"' + esc(s.Jabatan) + '\"></label><div class=\"l\"><p class=\"k\">Divisi formulir (boleh lebih dari satu untuk staf rangkap)</p>' + cen('sdiv', pecah(S.d.setelan.Divisi), s.Divisi) + '</div><label class=\"f\">Hak akses' + pilih('sakses', [['Staf', 'Staf: isi laporan sendiri'], ['Koordinator', 'Koordinator: lihat divisinya'], ['Leader', 'Leader: isi laporan sendiri'], ['Supervisor', 'Supervisor: periksa cabangnya'], ['Manager', 'Manager: semua cabang'], ['Direktur', 'Direktur: semua']], s.Akses) + '</label><label class=\"f\">Cabang (Supervisor) atau divisi (Koordinator) yang dilihat<input id=\"sling\" value=\"' + esc(s.Lingkup) + '\"></label><label class=\"f\">Home base' + pilih('shome', ['Rolling'].concat(c), s.HomeBase || 'Rolling') + '</label><label class=\"f\">Wajib lapor setiap hari kerja?' + pilih('swajib', [['Ya', 'Ya'], ['Tidak', 'Tidak, hanya saat bertugas']], s.WajibHarian) + '</label><div class=\"l\"><p class=\"k\">Hari libur tetap</p>' + cen('slibur', HR, s.HariLibur) + '</div><label class=\"f\">Akun' + pilih('saktif', [['Ya', 'Aktif'], ['Tidak', 'Nonaktif']], s.Aktif) + '</label><label class=\"f\">Catatan<input id=\"scat\" value=\"' + esc(s.Catatan) + '\"></label></div><div class=\"br\" style=\"margin-top:16px\"><button class=\"p\" data-a=\"simpans\">Simpan</button>' + (nama ? '<button data-a=\"pinbaru\">Simpan dan buat PIN baru</button>' : '') + '</div>');",
"}",
"function vAtur() {",
"  var s = S.d.setelan, b = function (k) { return pecah(s[k]).join('\\n'); };",
"  return '<form id=\"fatur\" class=\"form\" style=\"display:grid;gap:18px\"><div><h1>Pengaturan</h1><p class=\"sub\">Menghapus divisi tidak menghapus pertanyaan dan laporan lamanya.</p></div><label class=\"f\">Cabang, satu per baris<textarea id=\"acab\">' + esc(b('Cabang')) + '</textarea></label>' + pecah(s.Cabang).map(function (c) { return '<label class=\"f\">Budget omzet harian ' + esc(c) + '<input class=\"bud\" data-k=\"Budget ' + esc(c) + '\" inputmode=\"numeric\" value=\"' + (s['Budget ' + c] ? angka(s['Budget ' + c]) : '') + '\"></label>'; }).join('') + '<label class=\"f\">Shift, satu per baris<textarea id=\"ashf\">' + esc(b('Shift')) + '</textarea></label><label class=\"f\">Divisi, satu per baris<textarea id=\"adiv\" style=\"min-height:380px\">' + esc(b('Divisi')) + '</textarea></label><button class=\"p\">Simpan pengaturan</button></form>';",
"}",
"",
"/* ---------- Formulir staf ---------- */",
"function mulaiIsi(tgl, id) {",
"  var f = S.f, r = id === 'baru' ? null : f.riwayat.filter(function (x) { return id ? x.ID === id : x.Tanggal === tgl; })[0], dr = simpan.ambil('draf:' + S.p.nama + ':' + tgl), j = {};",
"  if (r) r.jawab.forEach(function (x) { j[x.i] = x.v; });",
"  var hb = f.profil.homeBase;",
"  S.isi = r ? { id: r.ID, tanggal: tgl, cabang: r.Cabang, shift: r.Shift, divisi: bagi(r.Divisi), jawab: j, rahasia: r.PesanRahasia || '', kunci: r.Status === 'Dicek', lama: r } : { tanggal: tgl, cabang: f.cabang.indexOf(hb) >= 0 ? hb : '', shift: '', divisi: f.profil.divisi.slice(0, f.profil.divisi.length === 1 ? 1 : 0), jawab: {}, rahasia: '' };",
"  if (id !== 'baru' && dr && !S.isi.kunci && (!r || dr.id === r.ID)) {dr.jawab=Object.assign({},j,dr.jawab);S.isi = Object.assign(S.isi, dr);}",
"}",
"function tanyaIsi() { var f = S.f, i = S.isi, t = v4FormQuestions(f.pertanyaan,i.divisi); return { semua: t, tampak: t.filter(function (q) { return tampil(q, t, i.jawab); }) }; }",
"function v3Ent  (q, v) {",
"  var rows=Array.isArray(v)?v:[];",
"  return '<div class=\"tn\" id=\"t_'+q.ID+'\"><b>'+esc(q.Pertanyaan)+'</b><p class=\"k\">Kode P-001 adalah nomor urut laporan, bukan nama/nomor rekam medis. Catat detail klinis hanya di sistem rekam medis.</p>'+rows.map(function(r,i){",
"    return '<div class=\"kotak\" style=\"margin:12px 0\"><div class=\"br a\"><b>Entri '+(i+1)+'</b><button type=\"button\" data-v3del=\"'+q.ID+'\" data-row=\"'+i+'\">Hapus</button></div>'+V3_FIELDS[q.ID].map(function(f){var attrs='data-v3=\"'+q.ID+'\" data-row=\"'+i+'\" data-key=\"'+f[0]+'\"';var val=r[f[0]]||'';",
"      return '<label class=\"f\" style=\"margin-top:8px\">'+esc(f[1])+(f[0]==='other'?' (opsional)':'')+(f[2]?'<select '+attrs+'><option value=\"\">Pilih</option>'+V3_OPSI[f[2]].map(function(op){return '<option'+(op===val?' selected':'')+'>'+esc(op)+'</option>';}).join('')+'</select>':'<input '+attrs+' maxlength=\"'+(f[0]==='kode'?5:120)+'\" value=\"'+esc(val)+'\" '+(f[0]==='kode'?'placeholder=\"P-001\"':'')+'>')+'</label>';",
"    }).join('')+'</div>';",
"  }).join('')+'<div class=\"br\"><button type=\"button\" data-v3add=\"'+q.ID+'\" '+(rows.length>=30?'disabled':'')+'>+ Tambah pasien</button>'+(!rows.length?'<button type=\"button\" data-v3none=\"'+q.ID+'\">Tidak ada pasien</button>':'')+'</div><p class=\"k\">'+(Array.isArray(v)?rows.length+' entri':'Belum diisi')+'</p></div>';",
"}",
"function v3UpdateField(t){if(!S.isi||$('dlg').open)return;var a=S.isi.jawab[t.dataset.v3];if(!Array.isArray(a)||!a[Number(t.dataset.row)])return;a[Number(t.dataset.row)][t.dataset.key]=t.value;var n=terisi();$('nisi').textContent=n.ada+' dari '+n.dari+' terisi';$('pisi').value=n.ada;$('pisi').max=n.dari;}",
"function satuTanya(q, v) {",
"  if(q.Tipe==='entri')return v3Ent(q,v);",
"  if(q.Tipe==='selisih'){var s=v3Selisih(q,S.isi?S.isi.jawab:{});return '<div class=\"tn\" id=\"t_'+q.ID+'\"><b>'+esc(q.Pertanyaan)+'</b><p id=\"v3calc_'+q.ID+'\">'+(s===null?'Isi revenue dan budget':rp(s))+'</p></div>';}",
"  var h, id = 'j_' + q.ID;",
"  var tb = function (o) { return '<div class=\"chip\" role=\"group\" aria-label=\"' + esc(q.Pertanyaan) + '\">' + o.map(function (x) { return '<button type=\"button\" data-j=\"' + q.ID + '\" value=\"' + esc(x) + '\" aria-pressed=\"' + (Array.isArray(v) ? v.indexOf(x) >= 0 : String(v) === String(x)) + '\">' + esc(x) + '</button>'; }).join('') + '</div>'; };",
"  if (q.Tipe === 'yatidak') h = tb(['Ya', 'Tidak']); else if (q.Tipe === 'skala') h = tb([1, 2, 3, 4, 5]); else if (q.Tipe === 'pilihan') h = tb(pecah(q.Pilihan));",
"  else if (q.Tipe === 'ceklist') h = tb(pecah(q.Pilihan)) + (q.Wajib === 'Ya' || q.TindakLanjut === 'kurang' ? '<div><button type=\"button\" class=\"t\" data-nol=\"' + q.ID + '\">Tidak ada yang selesai</button></div>' : '');",
"  else if (q.Tipe === 'angka') h = '<div class=\"st\"><button type=\"button\" data-min=\"' + q.ID + '\" aria-label=\"Kurangi\">−</button><input id=\"' + id + '\" data-i=\"' + q.ID + '\" inputmode=\"decimal\" autocomplete=\"off\" aria-label=\"' + esc(q.Pertanyaan) + '\" value=\"' + (v == null ? '' : esc(String(v).replace('.', ','))) + '\"><button type=\"button\" data-plus=\"' + q.ID + '\" aria-label=\"Tambah\">+</button><span class=\"k\">' + esc(q.Satuan) + '</span></div>';",
"  else if (q.Tipe === 'rupiah') h = '<input id=\"' + id + '\" data-i=\"' + q.ID + '\" inputmode=\"numeric\" autocomplete=\"off\" placeholder=\"Rp\" aria-label=\"' + esc(q.Pertanyaan) + '\" value=\"' + (v == null || v === '' ? '' : rp(v)) + '\">';",
"  else h = '<textarea id=\"' + id + '\" data-i=\"' + q.ID + '\" maxlength=\"1000\" aria-label=\"' + esc(q.Pertanyaan) + '\">' + esc(v || '') + '</textarea>';",
"  return '<div class=\"tn\" id=\"t_' + q.ID + '\"><b>' + esc(q.Pertanyaan) + (q.Wajib === 'Tidak' ? ' <span class=\"k\">(boleh kosong)</span>' : '') + '</b>' + h + (q.Keterangan ? '<p class=\"k\">' + esc(q.Keterangan) + '</p>' : '') + '</div>';",
"}",
"function badanForm(t, j) {",
"  var g = {}, u = []; t.forEach(function (q) { if (!g[q.Divisi]) { g[q.Divisi] = []; u.push(q.Divisi); } g[q.Divisi].push(q); });",
"  u.sort(function (a, b) { return (a === 'Semua Staf') - (b === 'Semua Staf'); });",
"  return u.map(function (d) { return '<h2 class=\"bag\">' + esc(d === 'Semua Staf' ? 'Penutup hari ini' : d) + '</h2>' + g[d].map(function (q) { return satuTanya(q, j[q.ID]); }).join(''); }).join('');",
"}",
"function terisi(tampak) { var t = (tampak||tanyaIsi().tampak).filter(function (q) { return q.Wajib === 'Ya'; }), i = S.isi, n = t.filter(function (q) { var v = i.jawab[q.ID]; return q.Tipe==='entri'?v3Valid(q.ID,v):q.Tipe==='selisih'?v3Selisih(q,i.jawab)!==null:q.Tipe === 'ceklist' ? Array.isArray(v) : !kosong(v); }).length; return { ada: n, dari: t.length }; }",
"function vIsi() {",
"  var f = S.f; if (!S.isi) mulaiIsi(f.kini.tgl); var i = S.isi, hr = []; for (var k = 0; k <= f.mundur; k++) hr.push(geser(f.kini.tgl, -k));",
"  var chip = function (n, o, v, l) { return '<div class=\"tn\" id=\"t_' + n + '\"><b>' + l + '</b><div class=\"chip\" role=\"group\" aria-label=\"' + l + '\">' + o.map(function (x) { var y = Array.isArray(x) ? x : [x, x]; return '<button type=\"button\" data-kep=\"' + n + '\" value=\"' + esc(y[0]) + '\" aria-pressed=\"' + (Array.isArray(v) ? v.indexOf(y[0]) >= 0 : v === y[0]) + '\">' + esc(y[1]) + '</button>'; }).join('') + '</div></div>'; };",
"  var atas = '<div class=\"form\"><h1>Laporan ' + esc(S.p.nama) + '</h1><p class=\"sub\">' + (i.kunci ? 'Laporan ini sudah dicek atasan, jadi tidak bisa diubah.' : i.id ? 'Laporan sudah terkirim. Anda masih bisa memperbaikinya sebelum dicek atasan.' : 'Isi apa adanya sebelum pulang. Jangan tulis nama, nomor HP, atau foto pasien.') + '</p>' + (i.lama && i.lama.CatatanAtasan ? '<div class=\"kotak\" style=\"margin-top:14px\"><b>Catatan ' + esc(i.lama.DicekOleh || 'atasan') + '</b><p>' + esc(i.lama.CatatanAtasan) + '</p></div>' : '') + '<div style=\"margin-top:16px\">' + chip('tanggal', hr.map(function (h, n) { return [h, n ? tglT(h, 1) : 'Hari ini']; }), i.tanggal, 'Tanggal');",
"  if (i.kunci) return atas + '</div>' + isiLaporan(i.lama, f.pertanyaan) + '<button style=\"margin-top:20px\" data-a=\"cabanglain\">Tambah laporan cabang lain</button></div>';",
"  var t = tanyaIsi().tampak, n = terisi();",
"  return atas + chip('cabang', f.cabang, i.cabang, 'Cabang') + chip('shift', f.shift, i.shift, 'Shift') + (f.profil.divisi.length > 1 ? chip('divisi', f.profil.divisi, i.divisi, 'Tugas hari ini (boleh lebih dari satu)') : '') + '</div>' + (i.divisi.length ? badanForm(t, i.jawab) + (v4ManagerOnly(f.pertanyaan,i.divisi)?'':'<div class=\"tn\"><b>Pesan khusus untuk Direktur <span class=\"k\">(boleh kosong)</span></b><textarea id=\"rahasia\" maxlength=\"1000\">' + esc(i.rahasia) + '</textarea><p class=\"k\">Tidak terlihat oleh Supervisor dan Manager.</p></div>') : '<p class=\"sub\" style=\"margin-top:20px\">Pilih tugas hari ini untuk membuka pertanyaannya.</p>') + '<div class=\"kaki\"><div><span class=\"k\" id=\"nisi\">' + n.ada + ' dari ' + n.dari + ' terisi</span><progress id=\"pisi\" max=\"' + n.dari + '\" value=\"' + n.ada + '\"></progress></div><button class=\"p\" data-a=\"kirim\">' + (i.id ? 'Kirim perbaikan' : 'Kirim laporan') + '</button></div></div>';",
"}",
"function ubahJawab(id, v, gambar) {",
"  var sebelum = tanyaIsi().tampak.map(function (q) { return q.ID; }).join(); S.isi.jawab[id] = v; draf(); var after=tanyaIsi();after.tampak.filter(function(q){return q.Tipe==='selisih';}).forEach(function(q){var el=$('v3calc_'+q.ID), s=v3Selisih(q,S.isi.jawab);if(el)el.textContent=s===null?'Isi revenue dan budget':rp(s);});",
"  var sesudah = after.tampak.map(function (q) { return q.ID; }).join(), n = terisi(after.tampak);",
"  if (sebelum !== sesudah || gambar === 2) { var y = scrollY, a = document.activeElement && document.activeElement.id; lukis(); scrollTo(0, y); if (a && $(a)) { $(a).focus(); if ($(a).setSelectionRange) $(a).setSelectionRange(999, 999); } return; }",
"  if (gambar) { var w = document.createElement('div'); w.innerHTML = satuTanya(after.semua.filter(function (q) { return q.ID === id; })[0], v); $('t_' + id).replaceWith(w.firstChild); }",
"  $('t_' + id).classList.remove('salah'); $('nisi').textContent = n.ada + ' dari ' + n.dari + ' terisi'; $('pisi').value = n.ada; $('pisi').max = n.dari;",
"}",
"function draf() { var i = S.isi; simpan.taruh('draf:' + S.p.nama + ':' + i.tanggal, { id: i.id, cabang: i.cabang, shift: i.shift, divisi: i.divisi, jawab: Object.keys(i.jawab).reduce(function(o,k){if(!V3_FIELDS[k])o[k]=i.jawab[k];return o;},{}), rahasia: '' }); }",
"function kirim(tb) {",
"  var i = S.isi, salah = []; if (!i.cabang) salah.push('cabang'); if (!i.shift) salah.push('shift'); if (!i.divisi.length) salah.push('divisi');",
"  tanyaIsi().tampak.forEach(function (q) { var v = i.jawab[q.ID]; if(q.Tipe==='entri'){if(!v3Valid(q.ID,v))salah.push(q.ID);return;} if(q.Tipe==='selisih'){if(v3Selisih(q,i.jawab)===null)salah.push(q.ID);return;} if (/^V4_/.test(q.ID) && q.Tipe==='angka' && !kosong(v) && !Number.isSafeInteger(Number(v))) {salah.push(q.ID);return;} if ((q.Wajib === 'Ya' && (q.Tipe === 'ceklist' ? !Array.isArray(v) : kosong(v))) || (q.Tipe === 'teks' && adaDataPribadi(v)) || (['angka', 'rupiah'].indexOf(q.Tipe) >= 0 && !kosong(v) && !(Number(v) >= 0))) salah.push(q.ID); });",
"  document.querySelectorAll('.salah').forEach(function (e) { e.classList.remove('salah'); });",
"  if (salah.length) { salah.forEach(function (x) { if ($('t_' + x)) $('t_' + x).classList.add('salah'); }); var e = $('t_' + salah[0]); if (e) e.scrollIntoView({ block: 'center' }); return info(salah.length + ' bagian belum diisi atau masih memuat nomor HP.'); }",
"  tb.disabled = true; var kunciDraf = 'draf:' + S.p.nama + ':' + i.tanggal;",
"  panggil('kirim', { id: i.id, tanggal: i.tanggal, cabang: i.cabang, shift: i.shift, divisi: i.divisi, jawab: i.jawab, rahasia: i.rahasia }).then(function (r) {",
"    simpan.taruh(kunciDraf, null); S.d = S.f = null; info(r.revisi ? 'Perbaikan terkirim.' : 'Laporan terkirim. Terima kasih.'); S.tab = 'saya'; scrollTo(0, 0); muat();",
"  }).catch(function () { tb.disabled = false; });",
"}",
"function vSaya() {",
"  return '<div class=\"form\"><h1>Riwayat laporan saya</h1><p class=\"sub\">14 hari terakhir.</p><div style=\"margin-top:16px\">' + (S.f.riwayat.slice().sort(function (a, b) { return b.Tanggal.localeCompare(a.Tanggal); }).map(function (r) { var bisa = r.Status !== 'Dicek' && r.Tanggal >= geser(S.f.kini.tgl, -S.f.mundur); return '<div class=\"li\"><div class=\"br a\"><div><b>' + tglT(r.Tanggal) + '</b><div class=\"k\">' + esc(r.Divisi) + ', ' + esc(r.Cabang) + ', ' + esc(r.Shift) + '</div></div><div class=\"br\">' + cip(r.Status === 'Baru' ? 'Terkirim' : r.Status, r.Status === 'Perlu klarifikasi' ? 'w' : r.Status === 'Dicek' ? 'o' : 'lap') + '<button data-lihatsaya=\"' + esc(r.ID) + '\">' + (bisa ? 'Perbaiki' : 'Lihat') + '</button></div></div>' + (r.CatatanAtasan ? '<p>Catatan atasan: ' + esc(r.CatatanAtasan) + '</p>' : '') + '</div>'; }).join('') || '<p>Belum ada laporan.</p>') + '</div></div>';",
"}",
"",
"/* ---------- Kejadian ---------- */",
"document.addEventListener('submit', function (e) {",
"  e.preventDefault();",
"  if (e.target.id === 'fcari') { S.cari = $('lapcari').value; S.lapStatus = $('lapstatus').value; S.batas = 40; return lukis(); }",
"  if (e.target.id === 'fmasuk') masuk($('nama').value, $('pin').value);",
"  if (e.target.id === 'fatur') { var g = function (i) { return $(i).value.split('\\n').map(function (x) { return x.trim(); }).filter(String).join(' | '); }, o = { Cabang: g('acab'), Shift: g('ashf'), Divisi: g('adiv') }; document.querySelectorAll('.bud').forEach(function (b) { o[b.dataset.k] = b.value; }); panggil('simpanSetelan', { s: o }).then(function () { info('Pengaturan tersimpan.'); S.f = null; muat(); }).catch(diam); }",
"});",
"document.addEventListener('change', function (e) {",
"  var t = e.target, i = t.id; if(t.dataset.v3)return v3UpdateField(t);",
"  if (i === 'shari' && t.value) { S.hari = t.value; muat(); } if (i === 'srentang') { S.rentang = Number(t.value); muat(); }",
"  if (i === 'scabang') { S.cabang = t.value; lukis(); } if (i === 'sdivisi') { S.divisi = t.value; lukis(); } if (i === 'qj') aturJenis();",
"  if (i === 'demoakun') masuk(t.value, PIN_DEMO);",
"  if (t.dataset.hadir) panggil('hadir', { nama: t.dataset.hadir, tanggal: S.hari, status: t.value }).then(muat).catch(diam);",
"});",
"document.addEventListener('input', function (e) {",
"  var t = e.target, id = t.dataset.i; if(t.dataset.v3)return v3UpdateField(t);",
"  if (t.id === 'rahasia') { S.isi.rahasia = t.value; draf(); }",
"  if (!id || !S.isi || $('dlg').open) return;",
"  var q = tanyaIsi().semua.filter(function (x) { return x.ID === id; })[0], v = t.value;",
"  if (q.Tipe === 'rupiah') { v = v.replace(/\\D/g, ''); t.value = v ? rp(v) : ''; v = v === '' ? '' : Number(v); }",
"  if (q.Tipe === 'angka') { var c = v.replace(/[^\\d.,]/g, ''); if (c !== v) t.value = c; v = c === '' ? '' : c.replace(',', '.'); if (v !== '' && isFinite(Number(v)) && !/[.]$/.test(v)) v = Number(v); }",
"  ubahJawab(id, v);",
"});",
"document.addEventListener('click', function (e) {",
"  var b = e.target.closest('button'); if (!b) return; var d = b.dataset, i = S.isi, dlg = $('dlg').open, v, q, a;",
"  if (b.closest('.contoh')) return;",
"  if (d.tab) { S.tab = d.tab; S.batas = 0; tutup(); scrollTo(0, 0); return muat('nav'); }",
"  if (d.lap) return bukaLaporan(d.lap); if (d.tl) return bukaTl(d.tl);",
"  if (d.tls) { S.tlStatus = d.tls; S.tlBatas = 150; return lukis(); } if (d.lihat) { S.lihat = d.lihat; return lukis(); } if (d.bank) { S.bank = d.bank; return lukis(); }",
"  if (d.ubahq !== undefined) return bukaTanya(d.ubahq); if (d.ubahs !== undefined) return bukaStaf(d.ubahs);",
"  if (d.pin) { b.textContent = b.textContent === 'Lihat' ? d.pin : 'Lihat'; return; }",
"  if (d.cen !== undefined) return b.setAttribute('aria-pressed', b.getAttribute('aria-pressed') !== 'true');",
"  var beres = function (p) { return function () { tutup(); S.f = null; info(p); muat(); }; };",
"  if (d.cek) return panggil('cek', { id: d.id, status: d.cek, catatan: $('ccat').value }).then(beres('Tersimpan.')).catch(diam);",
"  if (d.simpantl) return panggil('tindak', { id: d.simpantl, status: $('tst').value, prioritas: $('tpr').value, pic: $('tpic').value, deadline: $('tdl').value, catatan: $('tcat').value }).then(beres('Tindak lanjut tersimpan.')).catch(diam);",
"  if (d.customhist) return customHistory(d.customhist);",
"  if (d.customrollback) { if (!confirm('Pulihkan konfigurasi sebelumnya? Laporan lama tidak akan dihapus.')) return; return panggil('customRollback',{id:d.customrollback,event:d.event}).then(beres('Konfigurasi dipulihkan.')).catch(diam); }",
"  if (d.aktif) { q = S.d.pertanyaan.filter(function (x) { return x.ID === d.aktif; })[0]; return panggil('simpanTanya', { expected:q, q: Object.assign({}, q, { Aktif: q.Aktif === 'Ya' ? 'Tidak' : 'Ya' }) }).then(beres('Tersimpan.')).catch(diam); }",
"  if (d.geser) { a = S.d.pertanyaan.filter(function (x) { return x.Divisi === S.bank; }).map(function (x) { return x.ID; }); v = d.geser.split('|').map(Number); a.splice(v[0] + v[1], 0, a.splice(v[0], 1)[0]); return panggil('urutTanya', { ids: a }).then(beres('Urutan diubah.')).catch(diam); }",
"  if (d.ubahhadir) { v = d.ubahhadir.split('|'); return dialog('<h2>' + esc(v[0]) + ', ' + tglT(v[1]) + '</h2><div class=\"chip\" style=\"margin-top:14px\">' + ['Masuk', 'Libur', 'Cuti', 'Sakit', 'Izin'].map(function (x) { return '<button data-sethadir=\"' + esc(d.ubahhadir) + '|' + x + '\">' + x + '</button>'; }).join('') + '</div>'); }",
"  if (d.sethadir) { v = d.sethadir.split('|'); return panggil('hadir', { nama: v[0], tanggal: v[1], status: v[2] }).then(beres('Tersimpan.')).catch(diam); }",
"  if (d.lihatsaya) { a = S.f.riwayat.filter(function (x) { return x.ID === d.lihatsaya; })[0]; if (a.Status !== 'Dicek' && a.Tanggal >= geser(S.f.kini.tgl, -S.f.mundur)) { mulaiIsi(a.Tanggal, a.ID); S.tab = 'isi'; scrollTo(0, 0); return lukis(); } return dialog('<h2>' + tglT(a.Tanggal) + '</h2>' + isiLaporan(a, S.f.pertanyaan)); }",
"  if (i && !dlg) {",
"    if(d.v3add||d.v3del||d.v3none){var key=d.v3add||d.v3del||d.v3none; if(!V3_FIELDS[key]||!tanyaIsi().tampak.some(function(q){return q.ID===key;}))return; var rows=Array.isArray(i.jawab[key])?i.jawab[key].slice():[];if(d.v3add&&rows.length<30){var n=1;while(rows.some(function(r){return r.kode==='P-'+String(n).padStart(3,'0');}))n++;rows.push({kode:'P-'+String(n).padStart(3,'0')});}if(d.v3del)rows.splice(Number(d.row),1);if(d.v3none)rows=[];i.jawab[key]=rows;var y=scrollY;lukis();return scrollTo(0,y);}",
"",
"    if (d.kep) { if (d.kep === 'tanggal') { mulaiIsi(b.value); } else { if (d.kep === 'cabang' && i.id && i.cabang !== b.value) return info('Buat laporan baru untuk cabang lain.'); if (d.kep === 'divisi') { a = i.divisi.indexOf(b.value); if (a < 0) i.divisi.push(b.value); else i.divisi.splice(a, 1); } else i[d.kep] = b.value; draf(); } var y = scrollY; lukis(); return scrollTo(0, y); }",
"    if (d.j) { q = tanyaIsi().semua.filter(function (x) { return x.ID === d.j; })[0]; if (q.Tipe === 'ceklist') { a = (i.jawab[d.j] || []).slice(); v = a.indexOf(b.value); if (v < 0) a.push(b.value); else a.splice(v, 1); return ubahJawab(d.j, a, 1); } return ubahJawab(d.j, q.Tipe === 'skala' ? Number(b.value) : b.value, 1); }",
"    if (d.nol) return ubahJawab(d.nol, [], 1);",
"    if (d.plus) return ubahJawab(d.plus, (Number(i.jawab[d.plus]) || 0) + 1, 1);",
"    if (d.min) return ubahJawab(d.min, Math.max(0, (Number(i.jawab[d.min]) || 0) - 1), 1);",
"  }",
"  if(d.a&&d.a.indexOf('layout')===0)return layoutActions(d.a);",
"  switch (d.a) {",
"    case 'tutup': return tutup(); case 'muat': return muat(); case 'lagi': S.batas = (S.batas || 40) + 40; return lukis();",
"    case 'lagitl': S.tlBatas += 150; return lukis();",
"    case 'resetcari': S.cari = S.lapStatus = ''; S.batas = 40; return lukis();",
"    case 'unduhcsv': return unduhCsv();",
"    case 'rangkum': return salin(teksRangkuman()); case 'csv': return salin(csv());",
"    case 'ingatkan': a = stafWajib().filter(function (s) { return statusStaf(s, S.hari) === 'belum'; }).map(function (s) { return s.Nama; }); return salin('Halo tim, laporan harian ' + tglT(S.hari) + ' yang belum masuk: ' + a.join(', ') + '. Mohon diisi sebelum pulang ya. Kalau sedang libur, kabari Supervisor. Terima kasih.');",
"    case 'kirim': return kirim(b); case 'cabanglain': mulaiIsi(i.tanggal, 'baru'); return lukis();",
"    case 'coba': a = S.bank === 'Semua Staf' ? S.d.pertanyaan.filter(function(x){return x.Divisi===S.bank&&x.Aktif==='Ya';}) : v4FormQuestions(S.d.pertanyaan.filter(function(x){return x.Aktif==='Ya';}),[S.bank]); return dialog('<h2>Contoh formulir</h2><p class=\"k\">Semua pertanyaan ditampilkan, termasuk pertanyaan lanjutan. Tidak bisa diisi di sini.</p><div class=\"contoh\">' + badanForm(a, {}) + '</div>');",
"    case 'simpanq': q = Object.assign({}, S.q, { Pertanyaan: $('qt').value, Divisi: $('qd').value, Tipe: $('qj').value, Pilihan: $('qp').value.split('\\n').join(' | '), Satuan: $('qs').value, Rekap: $('qr').value, Target: $('qg').value.replace(',', '.'), Arah: $('qa').value, Wajib: $('qw').value, Keterangan: $('qk').value, TindakLanjut: $('qf').value, Prioritas: $('qpr').value, TampilJika: $('qi').value ? $('qi').value + $('qo').value + $('qn').value.trim() : '' }); S.qDraft=q; return customPreview(q);",
"    case 'customBack': return bukaTanya(S.qDraft.ID,S.qDraft);",
"    case 'customApply': q=S.qDraft; S.bank=q.Divisi; return panggil('simpanTanya',{q:q,expected:S.qOriginal}).then(beres('Kolom tersimpan.')).catch(diam);",
"    case 'simpans': case 'pinbaru': v = function (n) { return [].map.call(document.querySelectorAll('#' + n + ' [aria-pressed=true]'), function (x) { return x.value; }).join(', '); }; return panggil('simpanStaf', { lama: S.s, resetPin: d.a === 'pinbaru', s: { Nama: $('snama').value, Jabatan: $('sjab').value, Divisi: v('sdiv'), Akses: $('sakses').value, Lingkup: $('sling').value, HomeBase: $('shome').value, HariLibur: v('slibur'), WajibHarian: $('swajib').value, Aktif: $('saktif').value, Catatan: $('scat').value } }).then(function (r) { if (!r.pin) return beres('Tersimpan.')(); S.f = null; S.d = null; if(S.s === S.p.nama) { dialog('<h2>PIN baru Anda</h2><p class=\"pinbaru\">' + esc(r.pin) + '</p><p>Catat sekarang. Masuk kembali dengan PIN baru.</p><button data-a=\"keluar\">Kembali ke login</button>'); } else { dialog('<h2>PIN baru staf</h2><p class=\"pinbaru\">' + esc(r.pin) + '</p><p>Catat sekarang dan bagikan secara pribadi. PIN tidak dapat dilihat lagi.</p>'); muat(); } }).catch(diam);",
"    case 'akun': return dialog('<h2>' + esc(S.p.nama) + '</h2><p class=\"k\">' + esc(S.p.jabatan) + '</p><h3 style=\"margin:18px 0 10px\">Ganti PIN</h3><div class=\"g2\"><label class=\"f\">PIN lama<input id=\"pl\" type=\"password\" inputmode=\"numeric\" maxlength=\"6\"></label><label class=\"f\">PIN baru, 6 angka<input id=\"pb\" type=\"password\" inputmode=\"numeric\" maxlength=\"6\"></label></div><div class=\"br\" style=\"margin-top:14px\"><button class=\"p\" data-a=\"gantipin\">Ganti PIN</button><button data-a=\"keluar\">Keluar</button></div>');",
"    case 'gantipin': return panggil('gantiPin', { lama: $('pl').value, baru: $('pb').value }).then(function () { keluarLokal(); info('PIN sudah diganti. Masuk dengan PIN baru.'); }).catch(diam);",
"    case 'keluar': return panggil('keluar', {}).then(keluarLokal).catch(function(r){if(r && r.kode === 'LOGIN') keluarLokal();});",
"  }",
"});",
"function keluarLokal(){ invalidateReads();viewSeq++;lastShell=null; tutup(); S.p=null; S.layout=S.layoutDraft=null; S.token=''; S.d=S.f=S.isi=null; perfIndex(); S.hari=''; return halamanMasuk(); }",
"if (window.DEMO) masuk('Direktur', PIN_DEMO); else halamanMasuk();",
"",
"</script>",
"</body>",
"</html>",
""
].join("\n");

// V4.3: read-only, fail-closed AI export. Never serialize report rows or staff records.
function aiExportAllowed_(u) { return !!u && ['Direktur','Admin'].indexOf(u.Akses)>=0; }
function aiExportCatalog_() {
  var qs=BANK.concat(v3Bank_(),v4Bank_()), map=Object.create(null);
  qs.forEach(function(q){ if(['angka','rupiah','selisih','skala','pilihan','yatidak','ceklist','entri'].indexOf(q.Tipe)>=0) map[q.ID]=q; });
  return map;
}
function aiExportOptions_() {
  var s=setelan_(), div=Array.from(new Set(DIVISI.concat(v3Bank_().map(function(q){return q.Divisi;}),v4Bank_().map(function(q){return q.Divisi;}))));
  return {cabang:['Cimanggis','Gunung Putri'].filter(function(x){return pecah(s.Cabang).indexOf(x)>=0;}),
    divisi:div.filter(function(x){return x!==SEMUA && pecah(s.Divisi).indexOf(x)>=0;}), hari:DB.kini().tgl};
}
function aiExportGuard_(u) {
  if(!aiExportAllowed_(u)) gagal_('Ekspor AI khusus Admin/Direktur.','FORBIDDEN');
  var props=PropertiesService.getScriptProperties();
  var stage=props.getProperty('FABELLA_AI_EXPORT_STAGING_SHEET_ID'), production=props.getProperty('FABELLA_AI_EXPORT_PRODUCTION_SHEET_ID');
  if(props.getProperty('FABELLA_AI_EXPORT_ENABLED')!=='true'||(stage&&production)||!(stage||production)||(stage||production)!==idSheet_()) gagal_('Ekspor AI belum diaktifkan untuk database ini.','DISABLED');
}
AKSI.aiExportOptions=function(u){aiExportGuard_(u);return aiExportOptions_();};
AKSI.aiExport=function(u,d){
  aiExportGuard_(u);
  var opts=aiExportOptions_(), dari=d.dari, sampai=d.sampai, c=d.cabang, dv=d.divisi;
  if(!tglSah_(dari)||!tglSah_(sampai)||dari>sampai||sampai>opts.hari||dari<hariLalu_(sampai,92) ||
     typeof c!=='string'||typeof dv!=='string'||(c&&opts.cabang.indexOf(c)<0)||(dv&&opts.divisi.indexOf(dv)<0))
    gagal_('Filter tidak sah. Pilih tanggal (maksimal 93 hari), cabang dan divisi yang tersedia.','FILTER');
  var catalog=aiExportCatalog_(), config=layoutCurrent_().config, groups=Object.create(null), rows=DB.bacaLaporan(dari,sampai), seen=Object.create(null), total=0, omitted=0;
  // Ignore duplicate IDs; if duplicate rows exist use the latest revision only.
  rows.forEach(function(r){if(!r.ID)return;var old=seen[r.ID];if(!old||Number(r.Revisi||0)>Number(old.Revisi||0))seen[r.ID]=r;});
  function group(date,branch,division) {
    var k=JSON.stringify([date,branch,division]);
    if(!groups[k])groups[k]={tanggal:date,cabang:branch,divisi:division,laporan_masuk:0,status:{Baru:0,Dicek:0,'Perlu klarifikasi':0,Lainnya:0},metrics:Object.create(null)};
    return groups[k];
  }
  function metric(g,q){
    if(!g.metrics[q.ID])g.metrics[q.ID]={id:q.ID,label:q.Pertanyaan,unit:q.Tipe==='rupiah'||q.Tipe==='selisih'?'IDR':q.Satuan||'jumlah',jenis:q.Tipe,n:0,sum:0,min:null,max:null,kategori:Object.create(null)};
    return g.metrics[q.ID];
  }
  Object.keys(seen).forEach(function(k){
    var r=seen[k];
    if(!tglSah_(r.Tanggal)||r.Tanggal<dari||r.Tanggal>sampai||opts.cabang.indexOf(r.Cabang)<0)return;
    var divs=daftarDivisi_(r.Divisi).filter(function(x){return opts.divisi.indexOf(x)>=0;});
    if(!divs.length||(dv&&divs.indexOf(dv)<0))return;
    var reportMatch=!c||c===r.Cabang;
    if(reportMatch){total++;divs.filter(function(x){return !dv||x===dv;}).forEach(function(x){
      var g=group(r.Tanggal,r.Cabang,x);g.laporan_masuk++;
      var st=['Baru','Dicek','Perlu klarifikasi'].indexOf(r.Status)>=0?r.Status:'Lainnya';g.status[st]++;
    });}
    var data;try{data=JSON.parse(r.Data||'[]');}catch(e){if(reportMatch)omitted++;return;}
    if(!Array.isArray(data)){if(reportMatch)omitted++;return;}
    var used=Object.create(null);
    data.forEach(function(j){
      if(!j||typeof j.i!=='string'||used[j.i])return;used[j.i]=true;
      var q=catalog[j.i];if(!q||j.d!==q.Divisi||j.q!==q.Pertanyaan){if(reportMatch)omitted++;return;}
      if(Array.isArray(config.exportFields)&&config.exportFields.indexOf(j.i)<0)return;
      if(q.Divisi!==SEMUA&&divs.indexOf(q.Divisi)<0)return;
      // Manager and branch-specific CS figures describe the destination branch, not submission branch.
      var branch=j.i==='V4_MGR_REV_CG'||j.i==='V3_CS_CG'?'Cimanggis':j.i==='V4_MGR_REV_GP'||j.i==='V3_CS_GP'?'Gunung Putri':r.Cabang;
      if(opts.cabang.indexOf(branch)<0||(c&&branch!==c))return;
      var targets=q.Divisi===SEMUA?divs:[q.Divisi];
      targets=targets.filter(function(x){return !dv||x===dv;});
      var v=j.v, categories=null, number=null;
      if(q.Tipe==='entri'){
        // Export only count, not even patient codes or individual categories.
        if(!Array.isArray(v)||v.length>30||v.some(function(x){return !x||typeof x!=='object'||Array.isArray(x);}))return;
        number=v.length;
      }else if(['angka','rupiah','selisih','skala'].indexOf(q.Tipe)>=0){
        if(typeof v!=='number'||!Number.isFinite(v)||Math.abs(v)>1e12||(v<0&&q.Tipe!=='selisih')||(q.Tipe==='skala'&&(!Number.isInteger(v)||v<1||v>5)))return;
        number=v;
      }else{
        var allowed=q.Tipe==='yatidak'?['Ya','Tidak']:pecah(q.Pilihan);
        if(q.Tipe==='ceklist'){if(!Array.isArray(v)||v.some(function(x){return typeof x!=='string'||allowed.indexOf(x)<0;}))return;categories=Array.from(new Set(v));}
        else{if(typeof v!=='string'||allowed.indexOf(v)<0)return;categories=[v];}
      }
      targets.forEach(function(x){
        var m=metric(group(r.Tanggal,branch,x),q);m.n++;
        if(number!==null){m.sum+=number;m.min=m.min===null?number:Math.min(m.min,number);m.max=m.max===null?number:Math.max(m.max,number);}
        else categories.forEach(function(v){m.kategori[v]=(m.kategori[v]||0)+1;});
      });
    });
  });
  var result=Object.keys(groups).sort().map(function(k){
    var g=groups[k];g.metrics=Object.keys(g.metrics).sort().map(function(id){
      var m=g.metrics[id], q=catalog[id], out={id:m.id,label:m.label,unit:m.unit,jumlah_jawaban:m.n};
      if(m.min===null){out.kategori=m.kategori;return out;}
      // Daily totals from Manager/Koor/Leader are not shift sums. Conflicts stay unknown.
      if(/^V4_MGR_REV_|^V3_(KOR|LEAD|LEGACY_KOR)_(REVENUE|BUDGET|SELISIH|TOTAL|BARU|CANCEL|GOOGLE)$/.test(id)){
        out.metode='total harian per sumber; tidak dijumlahkan';out.nilai=m.min===m.max?m.min:null;
        if(out.nilai===null){out.minimum=m.min;out.maksimum=m.max;out.konflik=true;}
      }else if(q.Rekap==='Rata-rata'||q.Tipe==='skala'){out.metode='rata-rata jawaban';out.nilai=m.sum/m.n;}
      else{out.metode='jumlah jawaban dalam sumber ini';out.nilai=m.sum;}
      return out;
    });return g;
  });
  return {versi:'4.4',format_prompt:['lengkap','ringkas','kpi'].indexOf(config.prompt)>=0?config.prompt:'lengkap',zona:ZONA,diekspor:DB.kini().tgl+' '+DB.kini().jam,filter:{dari:dari,sampai:sampai,cabang:c||'Semua cabang',divisi:dv||'Semua divisi'},
    jumlah_laporan_masuk:total,catatan:['Data agregat berdasarkan tanggal, cabang, divisi dan sumber pertanyaan. Laporan multi-divisi dapat muncul pada beberapa grup; total utama dihitung sekali.',
    'Revenue Manager/Kasir/Koor/Leader merupakan sumber pembanding, jangan dijumlahkan antar sumber. Booking dan pasien antar divisi juga dapat tumpang tindih.',
    'Angka kosong atau konflik bukan nol. Jumlah jawaban bukan jumlah pasien unik. Data bebas, identitas, detail medis, pesan privat, serta field tidak dikenal tidak diekspor.',
    'Filter cabang Manager/CS mengikuti tujuan metrik; jumlah laporan mengikuti cabang pengiriman. Tidak ada estimasi untuk laporan yang belum masuk.'],field_dilewati:omitted,grup:result};
};

// V4.2: authenticated server-to-server JSON bridge. The existing doGet/api remains unchanged.
var GATEWAY_ACTIONS_ = ['masuk','form','dasbor','kirim','keluar','simpanSetelan','hadir','cek','tindak','simpanTanya','urutTanya','simpanStaf','gantiPin','aiExportOptions','aiExport','customHistory','customRollback','customLayoutGet','customLayoutSave','customLayoutRollback'];
function gatewayOut_(value) { return ContentService.createTextOutput(typeof value === 'string' ? value : JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON); }
function gatewayFail_() { return gatewayOut_({ok:false,kode:'GATEWAY',pesan:'Gateway tidak tersedia.'}); }
function gatewayEqual_(a,b) { if (typeof a!=='string'||typeof b!=='string'||a.length!==b.length) return false; var d=0; for(var i=0;i<a.length;i++)d|=a.charCodeAt(i)^b.charCodeAt(i); return d===0; }
function doPost(e) {
  try {
    var secret=PropertiesService.getScriptProperties().getProperty('FABELLA_GATEWAY_KEY');
    if(!secret||!/^([a-f0-9]{64})$/.test(secret))return gatewayFail_();
    if(!e||!e.postData||typeof e.postData.contents!=='string'||e.postData.contents.length>530000)return gatewayFail_();
    var envelope=JSON.parse(e.postData.contents);
    if(!envelope||typeof envelope.payload!=='string'||typeof envelope.sig!=='string'||!(/^[a-f0-9]{64}$/).test(envelope.sig))return gatewayFail_();
    var expected=Utilities.computeHmacSha256Signature(envelope.payload,secret).map(function(n){return ('0'+(n&255).toString(16)).slice(-2);}).join('');
    if(!gatewayEqual_(expected,envelope.sig))return gatewayFail_();
    var p=JSON.parse(envelope.payload);
    if(!p||!Number.isSafeInteger(p.ts)||Math.abs(Date.now()-p.ts)>120000||typeof p.nonce!=='string'||!(/^[a-f0-9-]{36}$/).test(p.nonce))return gatewayFail_();
    if(p.aksi!=='health'&&GATEWAY_ACTIONS_.indexOf(p.aksi)<0)return gatewayFail_();
    if(typeof p.token!=='string'||p.token.length>100||!p.data||typeof p.data!=='object'||Array.isArray(p.data))return gatewayFail_();
    if(p.aksi!=='masuk'&&p.aksi!=='health'&&!p.token)return gatewayFail_();
    var lock=LockService.getScriptLock(); if(!lock.tryLock(5000))return gatewayFail_();
    try { var cache=CacheService.getScriptCache(), nonce='gw42:'+p.nonce; if(cache.get(nonce))return gatewayFail_(); cache.put(nonce,'1',300); } finally { lock.releaseLock(); }
    if(p.aksi==='health')return gatewayOut_({ok:true,data:{version:'4.5',bridge:true}});
    return gatewayOut_(api(p.aksi,p.token,p.data));
  } catch(err) { return gatewayFail_(); }
}
