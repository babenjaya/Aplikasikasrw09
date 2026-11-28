/* ==========================================================
 *  KAS RW 009 - PERUM PTSC
 *  code.gs  (backend Google Apps Script)
 * ========================================================== */

const CONFIG = {
  
  TIMEZONE: 'Asia/Jakarta',
  ID_PREFIX: 'PTSC',
  ID_DIGITS: 11,
  RW_LABEL: 'RW 009',
  RT_LIST: ['RT 001', 'RT 002', 'RT 003'],
  KATEGORI_MASUK: ['Iuran Kas Bulanan', 'Iuran Keamanan', 'Iuran Kebersihan', 'Dana Sosial', 'Lainnya'],
  KATEGORI_KELUAR: ['Operasional', 'Keamanan', 'Kebersihan', 'Sosial', 'Lainnya'],
  IURAN_DEFAULT: 50000,
  SESSION_SECONDS: 4 * 60 * 60,
  WA_API_URL: 'https://api.fonnte.com/send'
};

const SHEET = { KAS: 'Kas', WARGA: 'Warga', TAGIHAN: 'Tagihan', PENGATURAN: 'Pengaturan' };

const HEAD = {
  KAS: ['ID', 'Tanggal', 'Jenis', 'RT', 'Kategori', 'Keterangan', 'Jumlah', 'Dicatat Oleh', 'Waktu Input', 'Ref Tagihan'],
  WARGA: ['ID', 'Nama', 'Blok/No Rumah', 'RT', 'No HP', 'Status', 'Catatan'],
  TAGIHAN: ['ID', 'Periode', 'ID Warga', 'Nama', 'Blok/No Rumah', 'RT', 'Nominal', 'Status', 'Tgl Bayar', 'ID Kas'],
  PENGATURAN: ['Kunci', 'Nilai']
};

const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

/* ================= WEB APP ================= */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Kas RW 009 - PERUM PTSC')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ================= SETUP (jalankan manual dari editor) ================= */

 function setupAdmin() {
  // Isi password lewat Script Properties (lihat panduan), jangan tulis di sini
  Logger.log('Lewati. Password disimpan di Script Properties.');
}

function setupWaToken() {
  // Isi token lewat Script Properties (lihat panduan), jangan tulis di sini
  Logger.log('Lewati. Token disimpan di Script Properties.');
}

function setupWaToken() {
  PropertiesService.getScriptProperties().setProperty('WA_TOKEN', 'ISI_TOKEN_FONNTE');
  Logger.log('Token WA tersimpan.');
}

/* ================= HELPER SHEET ================= */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('SHEET_ID belum diatur di Script Properties.');
  return SpreadsheetApp.openById(id);
}

function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#0b2545').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
const kas_       = () => sheet_(SHEET.KAS, HEAD.KAS);
const warga_     = () => sheet_(SHEET.WARGA, HEAD.WARGA);
const tagihan_   = () => sheet_(SHEET.TAGIHAN, HEAD.TAGIHAN);
const pengaturan_ = () => sheet_(SHEET.PENGATURAN, HEAD.PENGATURAN);

function rows_(sh, cols) {
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, cols).getValues();
}
function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}
function maxNum_(sh) {
  let max = 0;
  rows_(sh, 1).forEach(r => {
    const n = parseInt(String(r[0]).replace(/\D/g, ''), 10);
    if (n > max) max = n;
  });
  return max;
}
function newId_(n) { return CONFIG.ID_PREFIX + String(n).padStart(CONFIG.ID_DIGITS, '0'); }

// Tulis nilai sebagai teks (agar nomor HP "08..." tidak kehilangan angka 0 di depan)
function writeText_(sh, row, values) {
  const rg = sh.getRange(row, 1, 1, values.length);
  rg.setNumberFormat('@');
  rg.setValues([values]);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ================= FORMAT ================= */
function now_() { return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss'); }
function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  return String(v || '').trim().slice(0, 10);
}
function fmtPeriode_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM');
  return String(v || '').trim().slice(0, 7);
}
function labelPeriode_(p) { const x = p.split('-'); return BULAN[+x[1] - 1] + ' ' + x[0]; }
function rupiah_(n) { return 'Rp ' + Math.round(Number(n) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
function maskHp_(hp) { const s = String(hp || ''); return s.length > 6 ? s.slice(0, 4) + '••••' + s.slice(-2) : ''; }
function normalizeWa_(hp) {
  let n = String(hp || '').replace(/\D/g, '');
  if (n.startsWith('0')) n = '62' + n.slice(1);
  return n;
}
function splitList_(s) { return String(s || '').split(/[,;\s]+/).filter(Boolean); }

/* ================= AUTH ================= */
function login(password) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real) throw new Error('Password admin belum diatur. Jalankan setupAdmin() di editor.');
  if (password !== real) { Utilities.sleep(800); throw new Error('Password salah.'); }
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, '1', CONFIG.SESSION_SECONDS);
  return token;
}
function logout(token) {
  if (token) CacheService.getScriptCache().remove('tok_' + token);
  return true;
}
function isAdmin_(token) {
  return !!token && !!CacheService.getScriptCache().get('tok_' + token);
}
function assertAdmin_(token) {
  if (!isAdmin_(token)) throw new Error('Sesi admin berakhir. Silakan login ulang.');
}

/* ================= VALIDASI ================= */
function allowedRT_() { return CONFIG.RT_LIST.concat([CONFIG.RW_LABEL]); }

function validateKas_(d) {
  const v = {
    tanggal: String(d.tanggal || '').trim(),
    jenis: String(d.jenis || '').trim(),
    rt: String(d.rt || '').trim(),
    kategori: String(d.kategori || '').trim(),
    keterangan: String(d.keterangan || '').trim().slice(0, 300),
    jumlah: Math.round(Number(d.jumlah))
  };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.tanggal)) throw new Error('Tanggal tidak valid.');
  if (!['Pemasukan', 'Pengeluaran'].includes(v.jenis)) throw new Error('Jenis tidak valid.');
  if (!allowedRT_().includes(v.rt)) throw new Error('RT tidak valid.');
  if (!v.kategori) throw new Error('Kategori wajib dipilih.');
  if (!(v.jumlah > 0)) throw new Error('Jumlah harus lebih dari 0.');
  return v;
}

function validateWarga_(d) {
  const v = {
    nama: String(d.nama || '').trim().slice(0, 100),
    blok: String(d.blok || '').trim().slice(0, 40),
    rt: String(d.rt || '').trim(),
    hp: String(d.hp || '').replace(/[^\d+]/g, ''),
    status: d.status === 'Pindah' ? 'Pindah' : 'Aktif',
    catatan: String(d.catatan || '').trim().slice(0, 200)
  };
  if (!v.nama) throw new Error('Nama warga wajib diisi.');
  if (!v.blok) throw new Error('Blok/No rumah wajib diisi.');
  if (!CONFIG.RT_LIST.includes(v.rt)) throw new Error('RT tidak valid.');
  return v;
}

/* ================= BACA DATA (publik, data HP disamarkan) ================= */
function getData(token) {
  const admin = isAdmin_(token);

  const kas = rows_(kas_(), HEAD.KAS.length).map(r => ({
    id: String(r[0]), tanggal: fmtDate_(r[1]), jenis: String(r[2]), rt: String(r[3]),
    kategori: String(r[4]), keterangan: String(r[5]), jumlah: Number(r[6]) || 0,
    pencatat: String(r[7] || ''), waktu: String(r[8] || ''), refTagihan: String(r[9] || '')
  })).filter(x => x.id).sort((a, b) => b.tanggal.localeCompare(a.tanggal) || b.id.localeCompare(a.id));

  const warga = rows_(warga_(), HEAD.WARGA.length).map(r => ({
    id: String(r[0]), nama: String(r[1]), blok: String(r[2]), rt: String(r[3]),
    hp: admin ? String(r[4]) : maskHp_(r[4]),
    status: String(r[5]),
    catatan: admin ? String(r[6] || '') : ''
  })).filter(x => x.id);

  const tagihan = rows_(tagihan_(), HEAD.TAGIHAN.length).map(r => ({
    id: String(r[0]), periode: fmtPeriode_(r[1]), idWarga: String(r[2]), nama: String(r[3]),
    blok: String(r[4]), rt: String(r[5]), nominal: Number(r[6]) || 0,
    status: String(r[7]), tglBayar: fmtDate_(r[8]), idKas: String(r[9] || '')
  })).filter(x => x.id);

  const s = getSettings_();
  return {
    rows: kas,
    warga: warga,
    tagihan: tagihan,
    rt: CONFIG.RT_LIST,
    rw: CONFIG.RW_LABEL,
    katMasuk: CONFIG.KATEGORI_MASUK,
    katKeluar: CONFIG.KATEGORI_KELUAR,
    iuranDefault: CONFIG.IURAN_DEFAULT,
    settings: { saldoTanggal: s.saldoTanggal, saldoNominal: s.saldoNominal }
  };
}

/* ================= KAS ================= */
function addTransaction(token, d) {
  assertAdmin_(token);
  const v = validateKas_(d);
  return withLock_(() => {
    const sh = kas_();
    const id = newId_(maxNum_(sh) + 1);
    sh.appendRow([id, v.tanggal, v.jenis, v.rt, v.kategori, v.keterangan, v.jumlah, 'Admin', now_(), '']);
    return id;
  });
}

function addBatch(token, d) {
  assertAdmin_(token);
  const items = (d.items || []).filter(x => Number(x.jumlah) > 0);
  if (!items.length) throw new Error('Belum ada nominal yang diisi.');
  return withLock_(() => {
    const sh = kas_();
    let n = maxNum_(sh);
    const waktu = now_();
    const data = items.map(it => {
      const v = validateKas_({
        tanggal: d.tanggal, jenis: 'Pemasukan', rt: it.rt,
        kategori: d.kategori, keterangan: d.keterangan, jumlah: it.jumlah
      });
      n++;
      return [newId_(n), v.tanggal, v.jenis, v.rt, v.kategori, v.keterangan, v.jumlah, 'Admin', waktu, ''];
    });
    sh.getRange(sh.getLastRow() + 1, 1, data.length, HEAD.KAS.length).setValues(data);
    return data.map(r => r[0]);
  });
}

function updateTransaction(token, id, d) {
  assertAdmin_(token);
  const v = validateKas_(d);
  return withLock_(() => {
    const sh = kas_();
    const row = findRow_(sh, id);
    if (row < 0) throw new Error('Transaksi tidak ditemukan.');
    if (String(sh.getRange(row, 10).getValue())) {
      throw new Error('Transaksi ini terkait tagihan. Batalkan lunas lewat menu Tagihan.');
    }
    sh.getRange(row, 1, 1, HEAD.KAS.length).setValues([[
      id, v.tanggal, v.jenis, v.rt, v.kategori, v.keterangan, v.jumlah, 'Admin', 'Diubah ' + now_(), ''
    ]]);
    return true;
  });
}

function deleteTransaction(token, id) {
  assertAdmin_(token);
  return withLock_(() => {
    const sh = kas_();
    const row = findRow_(sh, id);
    if (row < 0) throw new Error('Transaksi tidak ditemukan.');
    if (String(sh.getRange(row, 10).getValue())) {
      throw new Error('Transaksi ini terkait tagihan. Batalkan lunas lewat menu Tagihan.');
    }
    sh.deleteRow(row);
    return true;
  });
}

/* ================= WARGA ================= */
function addWarga(token, d) {
  assertAdmin_(token);
  const v = validateWarga_(d);
  return withLock_(() => {
    const sh = warga_();
    const id = newId_(maxNum_(sh) + 1);
    writeText_(sh, sh.getLastRow() + 1, [id, v.nama, v.blok, v.rt, v.hp, v.status, v.catatan]);
    return id;
  });
}

function updateWarga(token, id, d) {
  assertAdmin_(token);
  const v = validateWarga_(d);
  return withLock_(() => {
    const sh = warga_();
    const row = findRow_(sh, id);
    if (row < 0) throw new Error('Data warga tidak ditemukan.');
    writeText_(sh, row, [id, v.nama, v.blok, v.rt, v.hp, v.status, v.catatan]);

    // Sinkron nama, blok, dan RT ke tagihan yang belum lunas
    const t = tagihan_();
    rows_(t, HEAD.TAGIHAN.length).forEach((r, i) => {
      if (String(r[2]) === String(id) && String(r[7]) !== 'Lunas') {
        t.getRange(i + 2, 4, 1, 3).setValues([[v.nama, v.blok, v.rt]]);
      }
    });
    return true;
  });
}

function deleteWarga(token, id) {
  assertAdmin_(token);
  return withLock_(() => {
    const punyaTagihan = rows_(tagihan_(), HEAD.TAGIHAN.length).some(r => String(r[2]) === String(id));
    if (punyaTagihan) {
      throw new Error('Warga ini sudah punya riwayat tagihan. Ubah statusnya menjadi "Pindah" agar data tetap tersimpan.');
    }
    const sh = warga_();
    const row = findRow_(sh, id);
    if (row < 0) throw new Error('Data warga tidak ditemukan.');
    sh.deleteRow(row);
    return true;
  });
}

/* ================= TAGIHAN ================= */
function generateTagihan(token, periode, nominal) {
  assertAdmin_(token);
  if (!/^\d{4}-\d{2}$/.test(periode)) throw new Error('Periode tidak valid.');
  const nom = Math.round(Number(nominal));
  if (!(nom > 0)) throw new Error('Nominal iuran harus lebih dari 0.');
  return withLock_(() => {
    const aktif = rows_(warga_(), HEAD.WARGA.length).filter(r => String(r[5]) === 'Aktif');
    const t = tagihan_();
    const sudah = new Set(
      rows_(t, HEAD.TAGIHAN.length)
        .filter(r => fmtPeriode_(r[1]) === periode)
        .map(r => String(r[2]))
    );
    let n = maxNum_(t);
    const data = [];
    aktif.forEach(w => {
      const idW = String(w[0]);
      if (sudah.has(idW)) return;
      n++;
      data.push([newId_(n), periode, idW, String(w[1]), String(w[2]), String(w[3]), nom, 'Belum Bayar', '', '']);
    });
    if (data.length) t.getRange(t.getLastRow() + 1, 1, data.length, HEAD.TAGIHAN.length).setValues(data);
    return data.length;
  });
}

function setLunas(token, idTagihan, tgl) {
  assertAdmin_(token);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tgl))) throw new Error('Tanggal bayar tidak valid.');
  return withLock_(() => {
    const t = tagihan_();
    const row = findRow_(t, idTagihan);
    if (row < 0) throw new Error('Tagihan tidak ditemukan.');
    const r = t.getRange(row, 1, 1, HEAD.TAGIHAN.length).getValues()[0];
    if (String(r[7]) === 'Lunas') throw new Error('Tagihan sudah lunas.');

    const kas = kas_();
    const idKas = newId_(maxNum_(kas) + 1);
    const ket = 'Iuran ' + labelPeriode_(fmtPeriode_(r[1])) + ' - ' + r[3] + ' (' + r[4] + ')';
    kas.appendRow([idKas, tgl, 'Pemasukan', String(r[5]), 'Iuran Kas Bulanan', ket, Number(r[6]), 'Admin', now_(), idTagihan]);

    t.getRange(row, 8, 1, 3).setValues([['Lunas', tgl, idKas]]);
    return idKas;
  });
}

function setBelumBayar(token, idTagihan) {
  assertAdmin_(token);
  return withLock_(() => {
    const t = tagihan_();
    const row = findRow_(t, idTagihan);
    if (row < 0) throw new Error('Tagihan tidak ditemukan.');
    const idKas = String(t.getRange(row, 10).getValue());
    if (idKas) {
      const kas = kas_();
      const rk = findRow_(kas, idKas);
      if (rk > 0) kas.deleteRow(rk);
    }
    t.getRange(row, 8, 1, 3).setValues([['Belum Bayar', '', '']]);
    return true;
  });
}

function deleteTagihan(token, idTagihan) {
  assertAdmin_(token);
  return withLock_(() => {
    const t = tagihan_();
    const row = findRow_(t, idTagihan);
    if (row < 0) throw new Error('Tagihan tidak ditemukan.');
    if (String(t.getRange(row, 8).getValue()) === 'Lunas') {
      throw new Error('Batalkan lunas dulu sebelum menghapus tagihan.');
    }
    t.deleteRow(row);
    return true;
  });
}

/* ================= PENGATURAN ================= */
function getSettings_() {
  const s = { saldoTanggal: '', saldoNominal: 0, emailPengurus: '', waPengurus: '', hariPengingat: 10 };
  rows_(pengaturan_(), 2).forEach(r => {
    const k = String(r[0]), v = r[1];
    if (k === 'saldoTanggal') s.saldoTanggal = fmtDate_(v);
    if (k === 'saldoNominal') s.saldoNominal = Number(v) || 0;
    if (k === 'emailPengurus') s.emailPengurus = String(v || '');
    if (k === 'waPengurus') s.waPengurus = String(v || '');
    if (k === 'hariPengingat') s.hariPengingat = Number(v) || 10;
  });
  return s;
}

function getSettingsAdmin(token) {
  assertAdmin_(token);
  return getSettings_();
}

function saveSetting_(sh, key, val) {
  const last = sh.getLastRow();
  let row = -1;
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === key) { row = i + 2; break; }
    }
  }
  if (row < 0) row = last + 1;
  writeText_(sh, row, [key, val]);
}

function saveSettings(token, d) {
  assertAdmin_(token);
  const tgl = String(d.saldoTanggal || '').trim();
  if (tgl && !/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Tanggal saldo awal tidak valid.');

  const hari = Math.round(Number(d.hariPengingat));
  if (!(hari >= 1 && hari <= 28)) throw new Error('Tanggal pengingat harus antara 1 dan 28.');

  const emails = splitList_(d.emailPengurus);
  const emailSalah = emails.find(e => !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e));
  if (emailSalah) throw new Error('Format email tidak valid: ' + emailSalah);

  const wa = splitList_(d.waPengurus).map(normalizeWa_);
  const waSalah = wa.find(n => !/^62\d{8,13}$/.test(n));
  if (waSalah) throw new Error('Nomor WhatsApp tidak valid: ' + waSalah);

  return withLock_(() => {
    const sh = pengaturan_();
    saveSetting_(sh, 'saldoTanggal', tgl);
    saveSetting_(sh, 'saldoNominal', Math.round(Number(d.saldoNominal) || 0));
    saveSetting_(sh, 'emailPengurus', emails.join(','));
    saveSetting_(sh, 'waPengurus', wa.join(','));
    saveSetting_(sh, 'hariPengingat', hari);
    return true;
  });
}

/* ================= TUNGGAKAN & PENGINGAT ================= */
function hitungTunggakan_() {
  return rows_(tagihan_(), HEAD.TAGIHAN.length)
    .filter(r => String(r[7]) === 'Belum Bayar')
    .map(r => ({
      idWarga: String(r[2]), periode: fmtPeriode_(r[1]), nama: String(r[3]),
      blok: String(r[4]), rt: String(r[5]), nominal: Number(r[6]) || 0
    }))
    .sort((a, b) => a.rt.localeCompare(b.rt) || a.periode.localeCompare(b.periode) || a.nama.localeCompare(b.nama));
}

function kirimEmailTunggakan_(to) {
  const list = hitungTunggakan_();
  const total = list.reduce((a, t) => a + t.nominal, 0);
  const jmlWarga = new Set(list.map(t => t.idWarga)).size;
  const td = 'padding:7px 9px;border-bottom:1px solid #e5e9f2;font-size:13px';

  const baris = list.map(t => `
    <tr>
      <td style="${td}">${esc_(t.rt)}</td>
      <td style="${td}">${esc_(t.nama)}</td>
      <td style="${td}">${esc_(t.blok)}</td>
      <td style="${td}">${labelPeriode_(t.periode)}</td>
      <td style="${td};text-align:right">${rupiah_(t.nominal)}</td>
    </tr>`).join('') ||
    '<tr><td colspan="5" style="padding:14px;text-align:center">Tidak ada tunggakan</td></tr>';

  const html = `
  <div style="font-family:Arial,sans-serif;color:#1c2533;max-width:720px">
    <div style="background:#0b2545;color:#fff;padding:18px 22px;border-radius:12px 12px 0 0">
      <div style="font-size:18px;font-weight:bold">Pengingat Tunggakan Iuran Kas</div>
      <div style="font-size:12px;opacity:.85;margin-top:4px">RW 009 · Perumahan PTSC</div>
    </div>
    <div style="padding:18px 22px;border:1px solid #e5e9f2;border-top:0;border-radius:0 0 12px 12px">
      <p>Terdapat <b>${list.length}</b> tagihan belum dibayar dari <b>${jmlWarga}</b> warga,
      total <b style="color:#e02424">${rupiah_(total)}</b>.</p>
      <table style="width:100%;border-collapse:collapse">
        <thead><tr style="background:#f6f8fc">
          <th style="${td};text-align:left">RT</th><th style="${td};text-align:left">Nama</th>
          <th style="${td};text-align:left">Blok</th><th style="${td};text-align:left">Periode</th>
          <th style="${td};text-align:right">Nominal</th>
        </tr></thead>
        <tbody>${baris}</tbody>
      </table>
      <p style="font-size:11px;color:#6b7280;margin-top:16px">Dikirim otomatis oleh aplikasi Kas RW 009 pada ${now_()}.</p>
    </div>
  </div>`;

  MailApp.sendEmail({
    to: to,
    subject: '[Kas RW 009] Tunggakan ' + list.length + ' tagihan · ' + rupiah_(total),
    body: 'Tunggakan kas RW 009: ' + list.length + ' tagihan dari ' + jmlWarga + ' warga, total ' + rupiah_(total) + '.',
    htmlBody: html,
    name: 'Kas RW 009 PERUM PTSC'
  });
  return list.length;
}

function pesanTunggakanWa_() {
  const list = hitungTunggakan_();
  const total = list.reduce((a, t) => a + t.nominal, 0);
  const jmlWarga = new Set(list.map(t => t.idWarga)).size;

  let txt = '*PENGINGAT TUNGGAKAN KAS RW 009*\nPerumahan PTSC\n\n' +
    'Total: *' + list.length + ' tagihan* dari *' + jmlWarga + ' warga*\n' +
    'Nominal: *' + rupiah_(total) + '*\n';

  if (!list.length) return txt + '\nTidak ada tunggakan.';

  const perRt = {};
  list.forEach(t => { (perRt[t.rt] = perRt[t.rt] || []).push(t); });

  Object.keys(perRt).sort().forEach(rt => {
    const items = perRt[rt];
    const nom = items.reduce((a, t) => a + t.nominal, 0);
    txt += '\n*' + rt + '* - ' + items.length + ' tagihan, ' + rupiah_(nom) + '\n';
    txt += items.slice(0, 15).map(t => '- ' + t.nama + ' (' + t.blok + ') ' + labelPeriode_(t.periode)).join('\n');
    if (items.length > 15) txt += '\n... dan ' + (items.length - 15) + ' lainnya';
    txt += '\n';
  });

  txt += '\n_Dikirim otomatis ' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm') + ' WIB_';
  return txt.length > 3500 ? txt.slice(0, 3450) + '\n...(dipotong)' : txt;
}

function kirimWa_(nomor, pesan) {
  const token = PropertiesService.getScriptProperties().getProperty('WA_TOKEN');
  if (!token) throw new Error('Token WA belum diatur. Jalankan setupWaToken() di editor.');
  const res = UrlFetchApp.fetch(CONFIG.WA_API_URL, {
    method: 'post',
    headers: { Authorization: token },
    payload: { target: nomor, message: pesan, countryCode: '62' },
    muteHttpExceptions: true
  });
  const body = res.getContentText();
  let ok = res.getResponseCode() === 200;
  try { if (JSON.parse(body).status === false) ok = false; } catch (e) {}
  if (!ok) throw new Error('Gagal kirim WA: ' + body);
  return true;
}

// Dipanggil dari tombol admin
function kirimPengingatSekarang(token) {
  assertAdmin_(token);
  const s = getSettings_();
  if (!s.emailPengurus) throw new Error('Isi email pengurus di menu Pengaturan.');
  return kirimEmailTunggakan_(s.emailPengurus);
}

function kirimPengingatWaSekarang(token) {
  assertAdmin_(token);
  const s = getSettings_();
  const nomor = splitList_(s.waPengurus).map(normalizeWa_);
  if (!nomor.length) throw new Error('Isi nomor WhatsApp pengurus di menu Pengaturan.');
  const pesan = pesanTunggakanWa_();
  const gagal = [];
  nomor.forEach(n => {
    try { kirimWa_(n, pesan); } catch (e) { gagal.push(n + ': ' + e.message); }
  });
  if (gagal.length) throw new Error('Gagal ke ' + gagal.length + ' nomor. ' + gagal[0]);
  return nomor.length;
}

// Trigger harian (dipasang oleh pasangPengingatHarian)
function kirimPengingatOtomatis() {
  const s = getSettings_();
  const hariIni = Number(Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'd'));
  if (hariIni !== s.hariPengingat) return;
  if (s.emailPengurus) kirimEmailTunggakan_(s.emailPengurus);
  if (s.waPengurus) {
    const pesan = pesanTunggakanWa_();
    splitList_(s.waPengurus).forEach(n => {
      try { kirimWa_(normalizeWa_(n), pesan); } catch (e) { Logger.log(e.message); }
    });
  }
}

// JALANKAN SEKALI dari editor
function pasangPengingatHarian() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'kirimPengingatOtomatis') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('kirimPengingatOtomatis').timeBased().everyDays(1).atHour(7).create();
  Logger.log('Pengingat harian aktif, dicek setiap pukul 07.00.');
}
function diagnosa() {
  const out = [];
  const cek = (nama, fn) => {
    try { out.push('OK   ' + nama + ' -> ' + fn()); }
    catch (e) { out.push('GAGAL ' + nama + ' -> ' + e.message); }
  };
  cek('SHEET_ID di Script Properties', () => {
    const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    if (!id) throw new Error('kosong, tambahkan di Setelan proyek');
    return id.length + ' karakter';
  });
  cek('Buka spreadsheet', () => ss_().getName());
  cek('Baca sheet Kas', () => kas_().getLastRow() + ' baris');
  cek('Baca sheet Warga', () => warga_().getLastRow() + ' baris');
  cek('Baca sheet Tagihan', () => tagihan_().getLastRow() + ' baris');
  cek('Baca Pengaturan', () => getSettings_().hariPengingat + ' (hari pengingat)');
  cek('getData', () => getData(null).rt.length + ' RT');
  Logger.log(out.join('\n'));
  return out.join('\n');
}