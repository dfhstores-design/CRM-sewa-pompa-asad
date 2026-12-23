/**
 * CRM Pompa Asad — Backend GAS v2
 * Database: MASTER DATA ASAD V2 (clone; master asli dibekukan)
 * Deploy: Web app, Execute as Me, Access Anyone (auth aplikasi sendiri di bawah).
 */
var SS_ID = '1Gs9iuXmk1WEX7OXy2Jo2uiQEgw1AnzPWDj7kkdL9QSY';
var TZ = 'Asia/Jakarta';
var SESSION_IDLE_MS = 4 * 60 * 60 * 1000;
var HASIL_VALID = ['Prospek','Belum Dibalas','Ada Jadwal Cor','Nomor Mati','Salah Nomor','Berhenti Dihubungi'];
var STATUS_KELUAR_ANTREAN = ['Berhenti Dihubungi','Nomor Mati','Salah Nomor'];

function doGet() { return jsonOut_({ok:true, app:'CRM Pompa Asad API v2'}); }

function doPost(e) {
  var req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return jsonOut_({ok:false,error:'Body bukan JSON valid'}); }
  try {
    var action = String(req.action || '');
    var publik = ['awal','listUsers','login','setupAdmin','adminSetupStatus'];
    var user = null;
    if (publik.indexOf(action) < 0) user = auth_(req.token);
    var hasil = route_(action, req, user);
    var out = {ok:true, data:hasil};
    if (user) out.token = buatToken_(user); // idle 4 jam: token diperbarui tiap aktivitas
    return jsonOut_(out);
  } catch (err) {
    return jsonOut_({ok:false, error:String(err && err.message || err)});
  }
}
function jsonOut_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function route_(action, req, user) {
  switch (action) {
    case 'awal': return awal_();
    case 'listUsers': return listUsers_();
    case 'adminSetupStatus': return {perluSetup: !cariPengguna_('Admin').Password_Hash};
    case 'setupAdmin': return setupAdmin_(req);
    case 'login': return login_(req);
    case 'me': return profil_(user);
    case 'logout': logAktivitas_(user,'Keluar','','','',req.perangkat); return {};
    case 'gantiPasswordSendiri': return gantiPasswordSendiri_(req,user);
    case 'dashboard': return dashboard_(user);
    case 'paketCache': return paketCache_(user);
    case 'pelangganList': return pelangganList_(req,user);
    case 'pelangganDetail': return pelangganDetail_(req,user);
    case 'pelangganTambah': return pelangganTambah_(req,user);
    case 'pelangganEdit': return pelangganEdit_(req,user);
    case 'pelangganArsip': return pelangganArsip_(req,user);
    case 'pelangganAlihkan': return pelangganAlihkan_(req,user);
    case 'klikWA': return klikWA_(req,user);
    case 'catatHasil': return catatHasil_(req,user);
    case 'templateAmbil': return templateAmbil_(req,user);
    case 'templateList': return templateList_(user);
    case 'templateSimpan': return templateSimpan_(req,user);
    case 'jadwalList': return jadwalList_(req,user);
    case 'jadwalSimpan': return jadwalSimpan_(req,user);
    case 'laporan': return laporan_(req,user);
    case 'penggunaList': return penggunaList_(user);
    case 'penggunaSimpan': return penggunaSimpan_(req,user);
    case 'penggunaResetPassword': return penggunaResetPassword_(req,user);
    case 'logList': return logList_(req,user);
    case 'ekspor': return ekspor_(req,user);
    default: throw new Error('Aksi tidak dikenal: ' + action);
  }
}

/* ---------- util sheet ---------- */
function ss_() { return SpreadsheetApp.openById(SS_ID); }
function sheet_(nama) {
  var sh = ss_().getSheetByName(nama);
  if (!sh) throw new Error('Tab tidak ditemukan: ' + nama);
  return sh;
}
function bacaTab_(nama) {
  var values = sheet_(nama).getDataRange().getValues();
  var header = values[0].map(String);
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    if (values[i].join('') === '') continue;
    var o = {_row: i + 1};
    header.forEach(function(h, j) { o[h] = values[i][j]; });
    rows.push(o);
  }
  return {header: header, rows: rows};
}
function tulisSel_(nama, row, kolom, nilai) {
  var header = sheet_(nama).getRange(1,1,1,sheet_(nama).getLastColumn()).getValues()[0].map(String);
  var idx = header.indexOf(kolom);
  if (idx < 0) throw new Error('Kolom tidak ada: ' + nama + '.' + kolom);
  sheet_(nama).getRange(row, idx + 1).setValue(nilai);
}
function tambahBaris_(nama, obj) {
  var sh = sheet_(nama);
  var header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  sh.appendRow(header.map(function(h) { return obj[h] !== undefined ? obj[h] : ''; }));
}
function sekarang_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function tambahHari_(tglStr, hari) {
  var d = tglStr ? new Date(tglStr + 'T00:00:00+07:00') : new Date();
  d.setDate(d.getDate() + hari);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function bool_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function angka_(v) { var n = Number(String(v).replace(/[^0-9.\-]/g,'')); return isNaN(n) ? 0 : n; }
function kunci_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- auth ---------- */
function hex_(bytes) {
  return bytes.map(function(b) { var s = (b < 0 ? b + 256 : b).toString(16); return s.length === 1 ? '0' + s : s; }).join('');
}
function sha256_(s) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function hashPassword_(salt, password) {
  var h = salt + ':' + password;
  for (var i = 0; i < 1000; i++) h = sha256_(h);
  return h;
}
function validasiPassword_(p) {
  p = String(p || '');
  if (p.length < 6) throw new Error('Password minimal 6 karakter');
  if (/\s/.test(p)) throw new Error('Password tidak boleh mengandung spasi');
  if (!/[0-9]/.test(p) || !/[A-Z]/.test(p) || !/[a-z]/.test(p) || !/[^A-Za-z0-9]/.test(p))
    throw new Error('Password harus ada angka, huruf besar, huruf kecil, dan simbol');
}
function secret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('SESSION_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SESSION_SECRET', s); }
  return s;
}
function buatToken_(user) {
  var payload = Utilities.base64EncodeWebSafe(JSON.stringify({u:user.Username_Tampil, exp:Date.now() + SESSION_IDLE_MS}));
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, secret_()));
  return payload + '.' + sig;
}
function auth_(token) {
  if (!token) throw new Error('Sesi berakhir, silakan login lagi');
  var bagian = String(token).split('.');
  if (bagian.length !== 2) throw new Error('Sesi tidak valid, silakan login lagi');
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(bagian[0], secret_()));
  if (sig !== bagian[1]) throw new Error('Sesi tidak valid, silakan login lagi');
  var payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(bagian[0])).getDataAsString());
  if (Date.now() > payload.exp) throw new Error('Sesi berakhir karena tidak aktif 4 jam, silakan login lagi');
  var user = cariPengguna_(payload.u);
  if (!user || !bool_(user.Aktif)) throw new Error('Pengguna tidak aktif');
  return user;
}
function cariPengguna_(nama) {
  var rows = bacaTab_('PENGGUNA').rows;
  for (var i = 0; i < rows.length; i++)
    if (str_(rows[i].Username_Tampil).toLowerCase() === str_(nama).toLowerCase()) return rows[i];
  return null;
}
function profil_(user) {
  return {nama:user.Username_Tampil, peran:user.Peran, wajibGantiPassword:bool_(user.Wajib_Ganti_Password),
          targetHarian:angka_(user.Target_Harian)};
}
function listUsers_() {
  return bacaTab_('PENGGUNA').rows.filter(function(r){return bool_(r.Aktif);})
    .map(function(r){return {nama:r.Username_Tampil, peran:r.Peran};});
}
function awal_() {
  // satu panggilan untuk layar login: daftar pengguna + status setup Admin (tab dibaca sekali)
  var rows = bacaTab_('PENGGUNA').rows;
  var admin = null;
  rows.forEach(function(r){ if (str_(r.Username_Tampil) === 'Admin') admin = r; });
  return {
    users: rows.filter(function(r){return bool_(r.Aktif);})
      .map(function(r){return {nama:r.Username_Tampil, peran:r.Peran};}),
    perluSetup: !(admin && admin.Password_Hash)
  };
}
function bacaTemplate_() {
  // template jarang berubah: cache 10 menit, dibuang saat templateSimpan
  var cache = CacheService.getScriptCache();
  var tersimpan = cache.get('template_wa_v1');
  if (tersimpan) { try { return JSON.parse(tersimpan); } catch (e) {} }
  var rows = bacaTab_('TEMPLATE_WA').rows;
  try { cache.put('template_wa_v1', JSON.stringify(rows), 600); } catch (e) {}
  return rows;
}
function login_(req) {
  var user = cariPengguna_(req.nama);
  var gagal = !user || !bool_(user.Aktif) || !user.Password_Hash ||
    hashPassword_(str_(user.Password_Salt), String(req.password || '')) !== str_(user.Password_Hash);
  if (gagal) {
    logAktivitas_({Username_Tampil:str_(req.nama)||'(kosong)',Peran:'-'},'Login gagal','','','',req.perangkat);
    throw new Error('Nama pengguna atau password salah. Lupa password? Hubungi Admin atau Asad.');
  }
  tulisSel_('PENGGUNA', user._row, 'Tgl_Login_Terakhir', sekarang_());
  logAktivitas_(user,'Login','','','',req.perangkat);
  var out = {token:buatToken_(user), profil:profil_(user)};
  // sekalian bawa data Beranda supaya sesudah login tidak menunggu panggilan kedua
  if (!bool_(user.Wajib_Ganti_Password)) {
    try { out.dashboard = dashboard_(user); } catch (e) {}
  }
  return out;
}
function setupAdmin_(req) {
  return kunci_(function() {
    var admin = cariPengguna_('Admin');
    if (!admin) throw new Error('Pengguna Admin tidak ditemukan');
    if (admin.Password_Hash) throw new Error('Password Admin sudah dibuat. Lupa password? Hubungi Admin atau Asad.');
    if (!admin.Kode_Setup_Hash || sha256_(String(req.kode || '')) !== str_(admin.Kode_Setup_Hash))
      throw new Error('Kode setup salah');
    if (admin.Kode_Setup_Kedaluwarsa && new Date(admin.Kode_Setup_Kedaluwarsa) < new Date())
      throw new Error('Kode setup kedaluwarsa, minta kode baru');
    validasiPassword_(req.password);
    var salt = Utilities.getUuid();
    tulisSel_('PENGGUNA', admin._row, 'Password_Salt', salt);
    tulisSel_('PENGGUNA', admin._row, 'Password_Hash', hashPassword_(salt, String(req.password)));
    tulisSel_('PENGGUNA', admin._row, 'Kode_Setup_Hash', '');
    tulisSel_('PENGGUNA', admin._row, 'Kode_Setup_Kedaluwarsa', '');
    tulisSel_('PENGGUNA', admin._row, 'Wajib_Ganti_Password', 'FALSE');
    logAktivitas_(admin,'Setup password Admin','','','',req.perangkat);
    return {token:buatToken_(admin), profil:profil_(admin)};
  });
}
function gantiPasswordSendiri_(req, user) {
  if (hashPassword_(str_(user.Password_Salt), String(req.passwordLama || '')) !== str_(user.Password_Hash))
    throw new Error('Password lama salah');
  validasiPassword_(req.passwordBaru);
  var salt = Utilities.getUuid();
  tulisSel_('PENGGUNA', user._row, 'Password_Salt', salt);
  tulisSel_('PENGGUNA', user._row, 'Password_Hash', hashPassword_(salt, String(req.passwordBaru)));
  tulisSel_('PENGGUNA', user._row, 'Wajib_Ganti_Password', 'FALSE');
  logAktivitas_(user,'Ganti password sendiri','','','',req.perangkat);
  return {};
}
function wajibAdmin_(user) {
  if (user.Peran !== 'super_admin' && user.Peran !== 'admin') throw new Error('Hanya Admin/Asad yang bisa melakukan ini');
}
function logAktivitas_(user, aksi, objekId, objekNama, detail, perangkat) {
  try {
    tambahBaris_('LOG_AKTIVITAS', {Waktu:sekarang_(), Pengguna:user.Username_Tampil, Peran:user.Peran,
      Aksi:aksi, Objek_ID:objekId || '', Objek_Nama:objekNama || '',
      Detail_Sebelum:(detail && detail.sebelum) || '', Detail_Sesudah:(detail && detail.sesudah) || '',
      Perangkat:str_(perangkat).slice(0,120)});
  } catch (e) { /* log tidak boleh menggagalkan aksi utama */ }
}

/* ---------- pelanggan ---------- */
function pelangganPublik_(r) {
  return {id:r.ID_Pelanggan, nama:r.Nama_Kontak, perusahaan:r.Perusahaan_PT, peran:r.Peran,
    wa:String(r.No_WhatsApp), lokasi:r.Lokasi_Proyek, tahun:r.Tahun_Proyek, salesLama:r.Sales_Lama,
    periode:r.Periode_Data, pic:r.PIC_Saat_Ini, status:r.Status_FollowUp,
    tglTerakhir:fmtTgl_(r.Tgl_FollowUp_Terakhir), jadwalUlang:fmtTgl_(r.Jadwal_FollowUp_Ulang),
    catatan:r.Catatan_Respon, diarsipkan:bool_(r.Diarsipkan)};
}
function fmtTgl_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return str_(v).slice(0,10);
}
function bolehLihatPelanggan_(user, r) {
  if (user.Peran === 'pic') return str_(r.PIC_Saat_Ini) === user.Username_Tampil;
  return true;
}
function cariPelanggan_(id) {
  var rows = bacaTab_('DB_PELANGGAN').rows;
  for (var i = 0; i < rows.length; i++) if (str_(rows[i].ID_Pelanggan) === str_(id)) return rows[i];
  return null;
}
function skorPrioritas_(r) {
  var s = 0, hari = hariIni_();
  var ulang = fmtTgl_(r.Jadwal_FollowUp_Ulang);
  if (ulang && ulang <= hari) s += 1000;
  if (str_(r.Status_FollowUp).indexOf('Prospek') >= 0) s += 500;
  if (str_(r.Status_FollowUp) === 'Belum Follow-Up') s += 100;
  s += (angka_(r.Tahun_Proyek) - 2010) * 10;
  if (str_(r.Perusahaan_PT)) s += 20;
  return s;
}
function pelangganList_(req, user) {
  var rows = bacaTab_('DB_PELANGGAN').rows.filter(function(r){ return bolehLihatPelanggan_(user,r); });
  if (!req.termasukArsip) rows = rows.filter(function(r){ return !bool_(r.Diarsipkan); });
  if (req.antrean) rows = rows.filter(function(r){
    return STATUS_KELUAR_ANTREAN.indexOf(str_(r.Status_FollowUp)) < 0; });
  if (req.pic && user.Peran !== 'pic') rows = rows.filter(function(r){ return str_(r.PIC_Saat_Ini) === req.pic; });
  if (req.status) rows = rows.filter(function(r){ return str_(r.Status_FollowUp) === req.status; });
  if (req.tahun) rows = rows.filter(function(r){ return str_(r.Tahun_Proyek) === str_(req.tahun); });
  if (req.cari) {
    var q = str_(req.cari).toLowerCase();
    rows = rows.filter(function(r){
      return [r.Nama_Kontak,r.Perusahaan_PT,r.Lokasi_Proyek,r.No_WhatsApp,r.ID_Pelanggan]
        .join(' ').toLowerCase().indexOf(q) >= 0; });
  }
  rows.sort(function(a,b){ return skorPrioritas_(b) - skorPrioritas_(a); });
  var total = rows.length;
  var offset = Math.max(0, angka_(req.offset)), limit = Math.min(200, Math.max(1, angka_(req.limit) || 50));
  return {total:total, items:rows.slice(offset, offset + limit).map(pelangganPublik_)};
}
function pelangganDetail_(req, user) {
  var r = cariPelanggan_(req.id);
  if (!r || !bolehLihatPelanggan_(user,r)) throw new Error('Pelanggan tidak ditemukan');
  var riwayat = bacaTab_('LOG_FOLLOWUP').rows
    .filter(function(x){ return str_(x.ID_Pelanggan) === str_(req.id); })
    .map(function(x){ return {waktu:fmtWaktu_(x.Waktu), pic:x.PIC, hasil:x.Hasil, catatan:x.Catatan,
      jadwalUlang:fmtTgl_(x.Jadwal_FollowUp_Ulang), templateId:x.Template_ID}; })
    .reverse();
  return {pelanggan:pelangganPublik_(r), riwayat:riwayat};
}
function fmtWaktu_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  return str_(v).slice(0,16);
}
function normalWA_(wa) {
  var d = String(wa || '').replace(/[^0-9]/g,'');
  if (d.indexOf('0') === 0) d = '62' + d.slice(1);
  if (d.indexOf('62') !== 0) d = '62' + d;
  return d;
}
function pelangganTambah_(req, user) {
  var nama = str_(req.nama), wa = normalWA_(req.wa);
  if (!nama) throw new Error('Nama wajib diisi');
  if (wa.length < 10) throw new Error('Nomor WhatsApp tidak valid');
  return kunci_(function() {
    var rows = bacaTab_('DB_PELANGGAN').rows;
    for (var i = 0; i < rows.length; i++) {
      if (normalWA_(rows[i].No_WhatsApp) === wa && !bool_(rows[i].Diarsipkan))
        throw new Error('Nomor ini sudah ada: ' + rows[i].Nama_Kontak + ' (' + rows[i].ID_Pelanggan +
          '), PIC pemiliknya ' + rows[i].PIC_Saat_Ini);
    }
    var max = 0;
    rows.forEach(function(r){ var n = angka_(String(r.ID_Pelanggan).replace('CUST-','')); if (n > max) max = n; });
    var id = 'CUST-' + ('00000' + (max + 1)).slice(-5);
    var pic = user.Peran === 'pic' ? user.Username_Tampil : (str_(req.pic) || user.Username_Tampil);
    tambahBaris_('DB_PELANGGAN', {ID_Pelanggan:id, Nama_Kontak:nama, Perusahaan_PT:str_(req.perusahaan),
      Peran:str_(req.peran), No_WhatsApp:wa, Lokasi_Proyek:str_(req.lokasi), Tahun_Proyek:str_(req.tahun),
      PIC_Saat_Ini:pic, Status_FollowUp:'Belum Follow-Up', Catatan_Respon:str_(req.catatan),
      Updated_By:user.Username_Tampil, Diarsipkan:'FALSE', Tgl_Dibuat:hariIni_(), Sumber:'Input aplikasi'});
    logAktivitas_(user,'Tambah pelanggan',id,nama,{sesudah:'PIC ' + pic + ', WA ' + wa},req.perangkat);
    return {id:id, pic:pic};
  });
}
var KOLOM_EDIT = {nama:'Nama_Kontak', perusahaan:'Perusahaan_PT', peran:'Peran', wa:'No_WhatsApp',
  lokasi:'Lokasi_Proyek', tahun:'Tahun_Proyek', catatan:'Catatan_Respon'};
function pelangganEdit_(req, user) {
  var r = cariPelanggan_(req.id);
  if (!r || !bolehLihatPelanggan_(user,r)) throw new Error('Pelanggan tidak ditemukan');
  var sebelum = [], sesudah = [];
  Object.keys(KOLOM_EDIT).forEach(function(k) {
    if (req[k] === undefined) return;
    var kolom = KOLOM_EDIT[k];
    var nilai = k === 'wa' ? normalWA_(req[k]) : str_(req[k]);
    if (str_(r[kolom]) !== nilai) {
      sebelum.push(kolom + ': ' + str_(r[kolom]));
      sesudah.push(kolom + ': ' + nilai);
      tulisSel_('DB_PELANGGAN', r._row, kolom, nilai);
    }
  });
  if (sebelum.length) {
    tulisSel_('DB_PELANGGAN', r._row, 'Updated_By', user.Username_Tampil);
    logAktivitas_(user,'Edit pelanggan',r.ID_Pelanggan,r.Nama_Kontak,
      {sebelum:sebelum.join('; '), sesudah:sesudah.join('; ')},req.perangkat);
  }
  return {berubah:sebelum.length};
}
function pelangganArsip_(req, user) {
  wajibAdmin_(user);
  var r = cariPelanggan_(req.id);
  if (!r) throw new Error('Pelanggan tidak ditemukan');
  var arsip = req.arsip !== false;
  tulisSel_('DB_PELANGGAN', r._row, 'Diarsipkan', arsip ? 'TRUE' : 'FALSE');
  logAktivitas_(user, arsip ? 'Arsip pelanggan' : 'Pulihkan pelanggan', r.ID_Pelanggan, r.Nama_Kontak, null, req.perangkat);
  return {};
}
function pelangganAlihkan_(req, user) {
  wajibAdmin_(user);
  var kePic = str_(req.kePic);
  if (!cariPengguna_(kePic)) throw new Error('PIC tujuan tidak ditemukan');
  var ids = req.ids || [];
  if (!ids.length && req.filter) { // alihkan massal per filter (status/tahun/pic asal)
    var f = req.filter;
    ids = bacaTab_('DB_PELANGGAN').rows.filter(function(r){
      return !bool_(r.Diarsipkan) &&
        (!f.pic || str_(r.PIC_Saat_Ini) === f.pic) &&
        (!f.status || str_(r.Status_FollowUp) === f.status) &&
        (!f.tahun || str_(r.Tahun_Proyek) === str_(f.tahun));
    }).map(function(r){ return r.ID_Pelanggan; });
  }
  if (!ids.length) throw new Error('Tidak ada pelanggan yang dipilih');
  var rows = bacaTab_('DB_PELANGGAN').rows, pindah = 0;
  var idSet = {}; ids.forEach(function(id){ idSet[str_(id)] = true; });
  rows.forEach(function(r) {
    if (idSet[str_(r.ID_Pelanggan)] && str_(r.PIC_Saat_Ini) !== kePic) {
      tulisSel_('DB_PELANGGAN', r._row, 'PIC_Saat_Ini', kePic);
      tulisSel_('DB_PELANGGAN', r._row, 'Updated_By', user.Username_Tampil);
      pindah++;
    }
  });
  logAktivitas_(user,'Alihkan PIC','',pindah + ' pelanggan',{sesudah:'ke PIC ' + kePic},req.perangkat);
  return {dipindahkan:pindah};
}

/* ---------- WA + template ---------- */
function salamWaktu_() {
  var jam = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  if (jam < 11) return 'Selamat pagi';
  if (jam < 15) return 'Selamat siang';
  if (jam < 19) return 'Selamat sore';
  return 'Selamat malam';
}
function isiTemplate_(isi, pelanggan, picNama) {
  var nama = str_(pelanggan.Nama_Kontak);
  var sapaan = nama.indexOf('Bapak/Ibu') >= 0 ? 'Bapak/Ibu' : 'Pak/Bu ' + nama;
  var waktu = ((str_(pelanggan.Periode_Data) && str_(pelanggan.Periode_Data) !== '-')
      ? 'bulan ' + str_(pelanggan.Periode_Data) + ' ' : '') +
    ((str_(pelanggan.Tahun_Proyek) && str_(pelanggan.Tahun_Proyek) !== '-') ? str_(pelanggan.Tahun_Proyek) : '');
  waktu = waktu.trim();
  var proyek = (str_(pelanggan.Lokasi_Proyek) && str_(pelanggan.Lokasi_Proyek) !== 'Jabodetabek')
    ? 'di *' + str_(pelanggan.Lokasi_Proyek) + '*' + (waktu ? ' (' + waktu + ')' : '')
    : 'pada proyek Bapak/Ibu sebelumnya' + (waktu ? ' (' + waktu + ')' : '');
  return String(isi).split('{sapaan}').join(sapaan).split('{pic}').join(picNama)
    .split('{proyek}').join(proyek).split('{salam_waktu}').join(salamWaktu_());
}
function templateAmbil_(req, user) {
  var r = cariPelanggan_(req.id);
  if (!r || !bolehLihatPelanggan_(user,r)) throw new Error('Pelanggan tidak ditemukan');
  var aktif = bacaTemplate_().filter(function(t){ return bool_(t.Aktif); });
  if (!aktif.length) throw new Error('Belum ada template WA yang aktif. Admin/Asad perlu mengaktifkan template dulu.');
  var pernah = {};
  bacaTab_('LOG_FOLLOWUP').rows.forEach(function(x){
    if (str_(x.ID_Pelanggan) === str_(req.id) && x.Template_ID) pernah[str_(x.Template_ID)] = true;
  });
  var korporat = /kontraktor|pt/i.test(str_(r.Peran) + ' ' + str_(r.Perusahaan_PT));
  var pelangganBaru = !str_(r.Tahun_Proyek) || str_(r.Sumber) === 'Input aplikasi';
  var pool = aktif.filter(function(t){
    if (pelangganBaru) return ['Perkenalan Baru','Sapa Singkat','Cek Jadwal'].indexOf(str_(t.Segmen)) >= 0;
    if (str_(t.Segmen) === 'Perkenalan Baru') return false;
    return korporat ? ['Korporat / PT','Silaturahmi Rekanan Lama','Cek Jadwal','Prospek Hangat'].indexOf(str_(t.Segmen)) >= 0
                    : str_(t.Segmen) !== 'Korporat / PT';
  });
  if (!pool.length) pool = aktif;
  var belum = pool.filter(function(t){ return !pernah[str_(t.Template_ID)]; });
  var pilihDari = belum.length ? belum : pool;
  var t = pilihDari[Math.floor(Math.random() * pilihDari.length)];
  var pesan = isiTemplate_(t.Isi_Template, r, user.Peran === 'super_admin' ? 'Admin' : user.Username_Tampil);
  return {templateId:t.Template_ID, segmen:t.Segmen, pesan:pesan,
          waLink:'https://wa.me/' + normalWA_(r.No_WhatsApp) + '?text=' + encodeURIComponent(pesan)};
}
function klikWA_(req, user) {
  var r = cariPelanggan_(req.id);
  if (!r || !bolehLihatPelanggan_(user,r)) throw new Error('Pelanggan tidak ditemukan');
  return kunci_(function() {
    tambahBaris_('LOG_FOLLOWUP', {Waktu:sekarang_(), ID_Pelanggan:r.ID_Pelanggan, Nama_Kontak:r.Nama_Kontak,
      PIC:user.Username_Tampil, Hasil:'Sudah Dihubungi - menunggu hasil', Catatan:'',
      Jadwal_FollowUp_Ulang:'', Template_ID:str_(req.templateId)});
    tulisSel_('DB_PELANGGAN', r._row, 'Status_FollowUp', 'Sudah Dihubungi - menunggu hasil');
    tulisSel_('DB_PELANGGAN', r._row, 'Tgl_FollowUp_Terakhir', hariIni_());
    tulisSel_('DB_PELANGGAN', r._row, 'Updated_By', user.Username_Tampil);
    logAktivitas_(user,'Klik WA',r.ID_Pelanggan,r.Nama_Kontak,{sesudah:'Template ' + str_(req.templateId)},req.perangkat);
    return {};
  });
}
function catatHasil_(req, user) {
  var r = cariPelanggan_(req.id);
  if (!r || !bolehLihatPelanggan_(user,r)) throw new Error('Pelanggan tidak ditemukan');
  var hasil = str_(req.hasil);
  if (HASIL_VALID.indexOf(hasil) < 0) throw new Error('Hasil tidak valid');
  return kunci_(function() {
    var jadwalUlang = '';
    if (hasil === 'Belum Dibalas') jadwalUlang = tambahHari_(hariIni_(), [3,7,14,30].indexOf(angka_(req.hariUlang)) >= 0 ? angka_(req.hariUlang) : 3);
    else if (hasil === 'Prospek' && angka_(req.hariUlang) > 0) jadwalUlang = tambahHari_(hariIni_(), angka_(req.hariUlang));
    tambahBaris_('LOG_FOLLOWUP', {Waktu:sekarang_(), ID_Pelanggan:r.ID_Pelanggan, Nama_Kontak:r.Nama_Kontak,
      PIC:user.Username_Tampil, Hasil:hasil, Catatan:str_(req.catatan),
      Jadwal_FollowUp_Ulang:jadwalUlang, Template_ID:str_(req.templateId)});
    tulisSel_('DB_PELANGGAN', r._row, 'Status_FollowUp', hasil);
    tulisSel_('DB_PELANGGAN', r._row, 'Tgl_FollowUp_Terakhir', hariIni_());
    tulisSel_('DB_PELANGGAN', r._row, 'Jadwal_FollowUp_Ulang', jadwalUlang);
    if (str_(req.catatan)) tulisSel_('DB_PELANGGAN', r._row, 'Catatan_Respon', str_(req.catatan));
    tulisSel_('DB_PELANGGAN', r._row, 'Updated_By', user.Username_Tampil);
    logAktivitas_(user,'Catat hasil',r.ID_Pelanggan,r.Nama_Kontak,
      {sebelum:str_(r.Status_FollowUp), sesudah:hasil + (jadwalUlang ? ', follow-up ulang ' + jadwalUlang : '')},req.perangkat);
    var jadwal = null;
    if (hasil === 'Ada Jadwal Cor' && req.jadwal && req.jadwal.tanggal)
      jadwal = jadwalSimpan_({jadwal:Object.assign({}, req.jadwal, {idPelanggan:r.ID_Pelanggan}), perangkat:req.perangkat}, user);
    return {jadwalUlang:jadwalUlang, jadwal:jadwal};
  });
}
function templateList_(user) {
  var rows = bacaTemplate_();
  if (user.Peran === 'pic') rows = rows.filter(function(t){ return bool_(t.Aktif); });
  return rows.map(function(t){ return {id:t.Template_ID, segmen:t.Segmen, judul:t.Judul, isi:t.Isi_Template,
    aktif:bool_(t.Aktif), statusPersetujuan:t.Status_Persetujuan, catatanVerifikasi:t.Catatan_Verifikasi}; });
}
function templateSimpan_(req, user) {
  wajibAdmin_(user);
  var rows = bacaTab_('TEMPLATE_WA').rows, target = null;
  rows.forEach(function(t){ if (str_(t.Template_ID) === str_(req.id)) target = t; });
  if (!target) throw new Error('Template tidak ditemukan');
  var sebelum = [], sesudah = [];
  [['isi','Isi_Template'],['judul','Judul'],['segmen','Segmen']].forEach(function(p) {
    if (req[p[0]] !== undefined && str_(target[p[1]]) !== str_(req[p[0]])) {
      sebelum.push(p[1] + ': ' + str_(target[p[1]]).slice(0,200));
      sesudah.push(p[1] + ': ' + str_(req[p[0]]).slice(0,200));
      tulisSel_('TEMPLATE_WA', target._row, p[1], str_(req[p[0]]));
    }
  });
  if (req.aktif !== undefined) {
    tulisSel_('TEMPLATE_WA', target._row, 'Aktif', req.aktif ? 'TRUE' : 'FALSE');
    tulisSel_('TEMPLATE_WA', target._row, 'Status_Persetujuan',
      req.aktif ? 'Aktif - disetujui ' + user.Username_Tampil + ' ' + hariIni_() : 'Nonaktif oleh ' + user.Username_Tampil + ' ' + hariIni_());
    sesudah.push('Aktif: ' + (req.aktif ? 'TRUE' : 'FALSE'));
  }
  tulisSel_('TEMPLATE_WA', target._row, 'Dibuat_Oleh', user.Username_Tampil);
  tulisSel_('TEMPLATE_WA', target._row, 'Tgl_Diubah', hariIni_());
  try { CacheService.getScriptCache().remove('template_wa_v1'); } catch (e) {}
  logAktivitas_(user,'Edit template',target.Template_ID,target.Judul,
    {sebelum:sebelum.join('; '), sesudah:sesudah.join('; ')},req.perangkat);
  return {};
}

/* ---------- jadwal cor ---------- */
function jadwalPublik_(r, user) {
  var o = {id:r.ID_Sewa, tglInput:fmtTgl_(r.Tgl_Input), idPelanggan:r.ID_Pelanggan, nama:r.Nama_Kontak,
    wa:String(r.No_WhatsApp), lokasi:r.Lokasi_Pengecoran, tanggal:fmtTgl_(r.Tgl_Rencana_Cor),
    tipePompa:r.Tipe_Pompa, volume:r.Estimasi_Volume_M3, pic:r.PIC_Sales, catatan:r.Catatan_Order,
    statusJadwal:str_(r.Status_Jadwal) || 'Terjadwal', dibuatOleh:r.Dibuat_Oleh};
  if (user.Peran !== 'pic') { o.harga = angka_(r.Harga); o.dp = angka_(r.DP); o.statusBayar = str_(r.Status_Bayar) || 'Belum Bayar'; }
  return o;
}
function jadwalList_(req, user) {
  var rows = bacaTab_('JADWAL_SEWA').rows;
  if (user.Peran === 'pic') rows = rows.filter(function(r){ return str_(r.PIC_Sales) === user.Username_Tampil; });
  if (req.pic && user.Peran !== 'pic') rows = rows.filter(function(r){ return str_(r.PIC_Sales) === req.pic; });
  if (req.dari) rows = rows.filter(function(r){ return fmtTgl_(r.Tgl_Rencana_Cor) >= req.dari; });
  if (req.sampai) rows = rows.filter(function(r){ return fmtTgl_(r.Tgl_Rencana_Cor) <= req.sampai; });
  rows.sort(function(a,b){ return fmtTgl_(a.Tgl_Rencana_Cor) < fmtTgl_(b.Tgl_Rencana_Cor) ? -1 : 1; });
  var tipe = {};
  rows.forEach(function(r){ if (str_(r.Tipe_Pompa)) tipe[str_(r.Tipe_Pompa)] = true; });
  return {items:rows.map(function(r){ return jadwalPublik_(r,user); }), saranTipe:Object.keys(tipe).sort()};
}
function jadwalSimpan_(req, user) {
  var j = req.jadwal || {};
  if (!j.tanggal) throw new Error('Tanggal cor wajib diisi');
  return kunci_(function() {
    var pelanggan = j.idPelanggan ? cariPelanggan_(j.idPelanggan) : null;
    if (j.id) {
      var rows = bacaTab_('JADWAL_SEWA').rows, target = null;
      rows.forEach(function(r){ if (str_(r.ID_Sewa) === str_(j.id)) target = r; });
      if (!target) throw new Error('Jadwal tidak ditemukan');
      if (user.Peran === 'pic' && str_(target.PIC_Sales) !== user.Username_Tampil)
        throw new Error('Jadwal ini milik PIC lain');
      var peta = {tanggal:'Tgl_Rencana_Cor', lokasi:'Lokasi_Pengecoran', tipePompa:'Tipe_Pompa',
        volume:'Estimasi_Volume_M3', catatan:'Catatan_Order', statusJadwal:'Status_Jadwal'};
      if (user.Peran !== 'pic') { peta.harga = 'Harga'; peta.dp = 'DP'; peta.statusBayar = 'Status_Bayar'; }
      var sebelum = [], sesudah = [];
      Object.keys(peta).forEach(function(k) {
        if (j[k] === undefined) return;
        if (str_(target[peta[k]]) !== str_(j[k])) {
          sebelum.push(peta[k] + ': ' + str_(target[peta[k]]));
          sesudah.push(peta[k] + ': ' + str_(j[k]));
          tulisSel_('JADWAL_SEWA', target._row, peta[k], j[k]);
        }
      });
      tulisSel_('JADWAL_SEWA', target._row, 'Diubah_Oleh', user.Username_Tampil);
      tulisSel_('JADWAL_SEWA', target._row, 'Tgl_Diubah', sekarang_());
      logAktivitas_(user,'Ubah jadwal cor',target.ID_Sewa,target.Nama_Kontak,
        {sebelum:sebelum.join('; '), sesudah:sesudah.join('; ')},req.perangkat);
      return {id:target.ID_Sewa};
    }
    var semua = bacaTab_('JADWAL_SEWA').rows, max = 0;
    semua.forEach(function(r){ var n = angka_(String(r.ID_Sewa).replace('SEWA-','')); if (n > max) max = n; });
    var id = 'SEWA-' + ('00000' + (max + 1)).slice(-5);
    var pic = pelanggan ? str_(pelanggan.PIC_Saat_Ini) : (str_(j.pic) || user.Username_Tampil);
    tambahBaris_('JADWAL_SEWA', {ID_Sewa:id, Tgl_Input:hariIni_(),
      ID_Pelanggan:pelanggan ? pelanggan.ID_Pelanggan : '', Nama_Kontak:pelanggan ? pelanggan.Nama_Kontak : str_(j.nama),
      No_WhatsApp:pelanggan ? pelanggan.No_WhatsApp : normalWA_(j.wa), Lokasi_Pengecoran:str_(j.lokasi) || (pelanggan ? pelanggan.Lokasi_Proyek : ''),
      Tgl_Rencana_Cor:j.tanggal, Tipe_Pompa:str_(j.tipePompa), Estimasi_Volume_M3:j.volume || '',
      PIC_Sales:pic, Catatan_Order:str_(j.catatan),
      Harga:user.Peran === 'pic' ? '' : (j.harga || ''), DP:user.Peran === 'pic' ? '' : (j.dp || ''),
      Status_Bayar:user.Peran === 'pic' ? 'Belum Bayar' : (str_(j.statusBayar) || 'Belum Bayar'),
      Status_Jadwal:'Terjadwal', Dibuat_Oleh:user.Username_Tampil, Diubah_Oleh:'', Tgl_Diubah:''});
    logAktivitas_(user,'Tambah jadwal cor',id,pelanggan ? pelanggan.Nama_Kontak : str_(j.nama),
      {sesudah:'Tanggal ' + j.tanggal + ', PIC ' + pic},req.perangkat);
    return {id:id};
  });
}

/* ---------- dashboard + laporan ---------- */
function dashboard_(user) {
  var hari = hariIni_();
  var pelanggan = bacaTab_('DB_PELANGGAN').rows.filter(function(r){
    return bolehLihatPelanggan_(user,r) && !bool_(r.Diarsipkan); });
  var perStatus = {}, perPic = {};
  pelanggan.forEach(function(r) {
    perStatus[str_(r.Status_FollowUp)] = (perStatus[str_(r.Status_FollowUp)] || 0) + 1;
    perPic[str_(r.PIC_Saat_Ini)] = (perPic[str_(r.PIC_Saat_Ini)] || 0) + 1;
  });
  var jatuhTempo = pelanggan.filter(function(r){
    var u = fmtTgl_(r.Jadwal_FollowUp_Ulang);
    return u && u <= hari && STATUS_KELUAR_ANTREAN.indexOf(str_(r.Status_FollowUp)) < 0;
  }).sort(function(a,b){ return fmtTgl_(a.Jadwal_FollowUp_Ulang) < fmtTgl_(b.Jadwal_FollowUp_Ulang) ? -1 : 1; });
  var batasLengkap = tambahHari_(hari, -1);
  var perluDilengkapi = pelanggan.filter(function(r){
    return str_(r.Status_FollowUp) === 'Sudah Dihubungi - menunggu hasil' &&
      fmtTgl_(r.Tgl_FollowUp_Terakhir) && fmtTgl_(r.Tgl_FollowUp_Terakhir) <= batasLengkap;
  });
  var logHariIni = bacaTab_('LOG_FOLLOWUP').rows.filter(function(x){
    return fmtWaktu_(x.Waktu).slice(0,10) === hari; });
  var pengguna = bacaTab_('PENGGUNA').rows.filter(function(u){ return bool_(u.Aktif) && u.Peran !== 'super_admin'; });
  if (user.Peran === 'pic') pengguna = pengguna.filter(function(u){ return u.Username_Tampil === user.Username_Tampil; });
  var target = pengguna.map(function(u) {
    var capaian = logHariIni.filter(function(x){
      return str_(x.PIC) === u.Username_Tampil && str_(x.Hasil) === 'Sudah Dihubungi - menunggu hasil'; }).length;
    return {pic:u.Username_Tampil, peran:u.Peran, target:angka_(u.Target_Harian), capaianHariIni:capaian};
  });
  var semuaJadwalRows = bacaTab_('JADWAL_SEWA').rows;
  var jadwal = semuaJadwalRows.filter(function(r){
    var t = fmtTgl_(r.Tgl_Rencana_Cor);
    return t >= hari && t <= tambahHari_(hari, 7) && str_(r.Status_Jadwal) !== 'Batal' &&
      (user.Peran !== 'pic' || str_(r.PIC_Sales) === user.Username_Tampil);
  }).sort(function(a,b){ return fmtTgl_(a.Tgl_Rencana_Cor) < fmtTgl_(b.Tgl_Rencana_Cor) ? -1 : 1; });
  var out = {totalPelanggan:pelanggan.length, perStatus:perStatus, perPic:perPic,
    jatuhTempo:jatuhTempo.slice(0,50).map(pelangganPublik_), jumlahJatuhTempo:jatuhTempo.length,
    perluDilengkapi:perluDilengkapi.slice(0,50).map(pelangganPublik_), jumlahPerluDilengkapi:perluDilengkapi.length,
    target:target, jadwalTerdekat:jadwal.map(function(r){ return jadwalPublik_(r,user); })};
  if (user.Peran !== 'pic') {
    var semuaJadwal = semuaJadwalRows.filter(function(r){ return str_(r.Status_Jadwal) !== 'Batal'; });
    out.nilaiJadwal = semuaJadwal.reduce(function(s,r){ return s + angka_(r.Harga); }, 0);
    out.belumLunas = semuaJadwal.filter(function(r){ return str_(r.Status_Bayar) !== 'Lunas'; })
      .reduce(function(s,r){ return s + Math.max(0, angka_(r.Harga) - angka_(r.DP)); }, 0);
  }
  return out;
}
function paketCache_(user) {
  // diunduh frontend di belakang layar sesudah login, disimpan sebagai cache perangkat
  var out = {};
  function aman(kunci, fn) { try { out[kunci] = fn(); } catch (e) {} }
  if (user.Peran !== 'super_admin')
    aman('antrean', function(){ return pelangganList_({antrean:true, limit:50, offset:0}, user); });
  aman('pelanggan', function(){ return pelangganList_({limit:50, offset:0}, user); });
  aman('jadwal', function(){ return jadwalList_({}, user); });
  aman('template', function(){ return templateList_(user); });
  aman('laporanMinggu', function(){ return laporan_({rentang:'minggu'}, user); });
  return out;
}
function rentangLaporan_(req) {
  var hari = hariIni_();
  if (req.rentang === 'minggu') return {dari:tambahHari_(hari,-6), sampai:hari};
  if (req.rentang === 'bulan') return {dari:hari.slice(0,8) + '01', sampai:hari};
  if (req.rentang === 'custom') return {dari:req.dari || '2000-01-01', sampai:req.sampai || hari};
  return {dari:'2000-01-01', sampai:hari};
}
function laporan_(req, user) {
  var rg = rentangLaporan_(req);
  var pics = bacaTab_('PENGGUNA').rows.filter(function(u){ return bool_(u.Aktif) && u.Peran !== 'super_admin'; })
    .map(function(u){ return u.Username_Tampil; });
  if (user.Peran === 'pic') pics = [user.Username_Tampil];
  else if (req.pic) pics = [req.pic];
  var log = bacaTab_('LOG_FOLLOWUP').rows.filter(function(x){
    var t = fmtWaktu_(x.Waktu).slice(0,10); return t >= rg.dari && t <= rg.sampai; });
  var jadwal = bacaTab_('JADWAL_SEWA').rows.filter(function(r){
    var t = fmtTgl_(r.Tgl_Input); return t >= rg.dari && t <= rg.sampai && str_(r.Status_Jadwal) !== 'Batal'; });
  var hari = hariIni_();
  var pelanggan = bacaTab_('DB_PELANGGAN').rows;
  var perPic = pics.map(function(pic) {
    var lp = log.filter(function(x){ return str_(x.PIC) === pic; });
    function hitung(hasil) { return lp.filter(function(x){ return str_(x.Hasil) === hasil; }).length; }
    var jp = jadwal.filter(function(r){ return str_(r.PIC_Sales) === pic; });
    var u = cariPengguna_(pic);
    var o = {pic:pic, dihubungi:hitung('Sudah Dihubungi - menunggu hasil'),
      adaHasil:lp.filter(function(x){ return HASIL_VALID.indexOf(str_(x.Hasil)) >= 0; }).length,
      prospek:hitung('Prospek'), belumDibalas:hitung('Belum Dibalas'), adaJadwalCor:hitung('Ada Jadwal Cor'),
      nomorMati:hitung('Nomor Mati'), salahNomor:hitung('Salah Nomor'), berhenti:hitung('Berhenti Dihubungi'),
      followUpTerlewat:pelanggan.filter(function(r){
        var t = fmtTgl_(r.Jadwal_FollowUp_Ulang);
        return str_(r.PIC_Saat_Ini) === pic && t && t < hari &&
          STATUS_KELUAR_ANTREAN.indexOf(str_(r.Status_FollowUp)) < 0 && !bool_(r.Diarsipkan); }).length,
      targetHarian:u ? angka_(u.Target_Harian) : 0, jumlahJadwal:jp.length};
    if (user.Peran !== 'pic') {
      o.nilaiJadwal = jp.reduce(function(s,r){ return s + angka_(r.Harga); }, 0);
      o.belumLunas = jp.filter(function(r){ return str_(r.Status_Bayar) !== 'Lunas'; })
        .reduce(function(s,r){ return s + Math.max(0, angka_(r.Harga) - angka_(r.DP)); }, 0);
    }
    return o;
  });
  return {dari:rg.dari, sampai:rg.sampai, perPic:perPic};
}

/* ---------- pengguna + log + ekspor ---------- */
function penggunaList_(user) {
  wajibAdmin_(user);
  return bacaTab_('PENGGUNA').rows
    .filter(function(u){ return user.Peran === 'super_admin' || u.Peran !== 'super_admin'; })
    .map(function(u){ return {nama:u.Username_Tampil, peran:u.Peran, aktif:bool_(u.Aktif),
      targetHarian:angka_(u.Target_Harian), wajibGantiPassword:bool_(u.Wajib_Ganti_Password),
      sudahAdaPassword:!!u.Password_Hash, loginTerakhir:fmtWaktu_(u.Tgl_Login_Terakhir)}; });
}
function penggunaSimpan_(req, user) {
  wajibAdmin_(user);
  var nama = str_(req.nama);
  if (!nama) throw new Error('Nama pengguna wajib diisi');
  var target = cariPengguna_(nama);
  if (target && target.Peran === 'super_admin' && user.Peran !== 'super_admin')
    throw new Error('Asad tidak bisa mengubah akun Admin');
  if (!target) {
    var peran = str_(req.peran) || 'pic';
    if (peran === 'super_admin') throw new Error('Super admin tidak bisa dibuat dari aplikasi');
    if (['admin','pic'].indexOf(peran) < 0) throw new Error('Peran tidak valid');
    tambahBaris_('PENGGUNA', {Username_Tampil:nama, Peran:peran, Password_Hash:'', Password_Salt:'',
      Wajib_Ganti_Password:'TRUE', Aktif:'TRUE', Target_Harian:angka_(req.targetHarian) || '',
      Dibuat_Oleh:user.Username_Tampil, Tgl_Dibuat:hariIni_(), Tgl_Login_Terakhir:'',
      Kode_Setup_Hash:'', Kode_Setup_Kedaluwarsa:'', Catatan:''});
    logAktivitas_(user,'Tambah pengguna','',nama,{sesudah:'Peran ' + peran},req.perangkat);
    return {nama:nama, baru:true};
  }
  var sebelum = [], sesudah = [];
  if (req.targetHarian !== undefined && angka_(target.Target_Harian) !== angka_(req.targetHarian)) {
    sebelum.push('Target harian: ' + angka_(target.Target_Harian));
    sesudah.push('Target harian: ' + angka_(req.targetHarian));
    tulisSel_('PENGGUNA', target._row, 'Target_Harian', angka_(req.targetHarian));
  }
  if (req.aktif !== undefined && bool_(target.Aktif) !== !!req.aktif) {
    if (target.Username_Tampil === user.Username_Tampil) throw new Error('Tidak bisa menonaktifkan akun sendiri');
    sebelum.push('Aktif: ' + bool_(target.Aktif)); sesudah.push('Aktif: ' + !!req.aktif);
    tulisSel_('PENGGUNA', target._row, 'Aktif', req.aktif ? 'TRUE' : 'FALSE');
  }
  if (sebelum.length) logAktivitas_(user,'Ubah pengguna','',nama,
    {sebelum:sebelum.join('; '), sesudah:sesudah.join('; ')},req.perangkat);
  return {nama:nama, baru:false};
}
function passwordAcak_() {
  var huruf = 'abcdefghjkmnpqrstuvwxyz', besar = 'ABCDEFGHJKMNPQRSTUVWXYZ', angka = '23456789', simbol = '!@#$%*?';
  function ambil(s) { return s.charAt(Math.floor(Math.random() * s.length)); }
  var p = ambil(besar) + ambil(huruf) + ambil(huruf) + ambil(angka) + ambil(angka) + ambil(simbol) + ambil(huruf) + ambil(angka);
  return p;
}
function penggunaResetPassword_(req, user) {
  wajibAdmin_(user);
  var target = cariPengguna_(req.nama);
  if (!target) throw new Error('Pengguna tidak ditemukan');
  if (target.Peran === 'super_admin' && user.Peran !== 'super_admin')
    throw new Error('Asad tidak bisa reset password Admin');
  var password = req.buatAcak ? passwordAcak_() : String(req.password || '');
  validasiPassword_(password);
  var salt = Utilities.getUuid();
  tulisSel_('PENGGUNA', target._row, 'Password_Salt', salt);
  tulisSel_('PENGGUNA', target._row, 'Password_Hash', hashPassword_(salt, password));
  tulisSel_('PENGGUNA', target._row, 'Wajib_Ganti_Password', req.wajibGanti === false ? 'FALSE' : 'TRUE');
  logAktivitas_(user,'Reset password','',target.Username_Tampil,
    {sesudah:'Wajib ganti saat login: ' + (req.wajibGanti === false ? 'tidak' : 'ya')},req.perangkat);
  return req.buatAcak ? {passwordAcak:password} : {};
}
function logList_(req, user) {
  var rows = bacaTab_('LOG_AKTIVITAS').rows;
  if (user.Peran === 'admin') rows = rows.filter(function(r){ return r.Peran !== 'super_admin'; });
  if (user.Peran === 'pic') rows = rows.filter(function(r){ return str_(r.Pengguna) === user.Username_Tampil; });
  if (req.pengguna && user.Peran !== 'pic') rows = rows.filter(function(r){ return str_(r.Pengguna) === req.pengguna; });
  if (req.aksi) rows = rows.filter(function(r){ return str_(r.Aksi) === req.aksi; });
  if (req.dari) rows = rows.filter(function(r){ return fmtWaktu_(r.Waktu).slice(0,10) >= req.dari; });
  if (req.sampai) rows = rows.filter(function(r){ return fmtWaktu_(r.Waktu).slice(0,10) <= req.sampai; });
  if (req.cari) {
    var q = str_(req.cari).toLowerCase();
    rows = rows.filter(function(r){
      return [r.Pengguna,r.Aksi,r.Objek_ID,r.Objek_Nama,r.Detail_Sebelum,r.Detail_Sesudah]
        .join(' ').toLowerCase().indexOf(q) >= 0; });
  }
  rows.reverse();
  var total = rows.length;
  var offset = Math.max(0, angka_(req.offset)), limit = Math.min(200, Math.max(1, angka_(req.limit) || 50));
  return {total:total, items:rows.slice(offset, offset + limit).map(function(r){
    return {waktu:fmtWaktu_(r.Waktu), pengguna:r.Pengguna, peran:r.Peran, aksi:r.Aksi,
      objekId:r.Objek_ID, objekNama:r.Objek_Nama, sebelum:r.Detail_Sebelum,
      sesudah:r.Detail_Sesudah, perangkat:r.Perangkat}; })};
}
function csvSel_(v) {
  var s = String(v === null || v === undefined ? '' : v);
  return /[",\n]/.test(s) ? '"' + s.replace(/"/g,'""') + '"' : s;
}
function ekspor_(req, user) {
  wajibAdmin_(user);
  var baris = [], namaFile = '';
  if (req.jenis === 'laporan') {
    var lap = laporan_(req, user);
    namaFile = 'laporan-crm-pompa-asad-' + lap.dari + '-sd-' + lap.sampai + '.csv';
    baris.push(['PIC','Dihubungi','Ada Hasil','Prospek','Belum Dibalas','Ada Jadwal Cor','Nomor Mati',
      'Salah Nomor','Berhenti','Follow-up Terlewat','Target Harian','Jumlah Jadwal','Nilai Jadwal','Belum Lunas']);
    lap.perPic.forEach(function(p){ baris.push([p.pic,p.dihubungi,p.adaHasil,p.prospek,p.belumDibalas,
      p.adaJadwalCor,p.nomorMati,p.salahNomor,p.berhenti,p.followUpTerlewat,p.targetHarian,
      p.jumlahJadwal,p.nilaiJadwal||0,p.belumLunas||0]); });
  } else if (req.jenis === 'log') {
    var log = logList_(Object.assign({}, req, {limit:200, offset:0}), user);
    // ekspor log: ambil semua yang cocok filter, bukan hanya 200 pertama
    var semua = logList_(Object.assign({}, req, {limit:200, offset:0}), user);
    var items = semua.items, off = 200;
    while (off < semua.total) {
      items = items.concat(logList_(Object.assign({}, req, {limit:200, offset:off}), user).items);
      off += 200;
    }
    namaFile = 'log-aktivitas-crm-pompa-asad-' + hariIni_() + '.csv';
    baris.push(['Waktu','Pengguna','Peran','Aksi','Objek ID','Objek Nama','Sebelum','Sesudah','Perangkat']);
    items.forEach(function(r){ baris.push([r.waktu,r.pengguna,r.peran,r.aksi,r.objekId,r.objekNama,
      r.sebelum,r.sesudah,r.perangkat]); });
  } else throw new Error('Jenis ekspor hanya laporan atau log');
  logAktivitas_(user,'Ekspor','',namaFile,{sesudah:baris.length - 1 + ' baris'},req.perangkat);
  return {namaFile:namaFile, csv:'\uFEFF' + baris.map(function(r){ return r.map(csvSel_).join(','); }).join('\n')};
}
