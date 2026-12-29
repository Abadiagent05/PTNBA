// Sesuaikan dengan nama tab di spreadsheet Anda
const TAB = { plg: 'Pelanggan', aset: 'Asset ODC-ODP', tiang: 'Asset Pole', odc: 'ODC', pros: 'Calon Pelanggan' };
// Hanya kolom ini yang dikirim ke browser (huruf kecil, tanpa spasi/simbol)
const KOLOM = {
  plg: ['idpelanggan','namapelanggan','nomorteleponpelanggan','customerid','id','status','statuspelanggan','odp','namaodp','kodeodp','portodp','latitude','longitude','lat','lon','lng','koordinat','namapaket','paket','tanggal','tanggaldaftar','tanggalaktivasi','sales','namasales','tanggalisolir','lamanyaisolir','statusbayar','tanggaljatuhtempo','tanggaldismantle'],
  aset: ['kodeodp','labelodp18','labelodp','nama','label','labelodc14','odc','odpport','totalodpport','portused','portidle','odpstatus','kapasitas','latitude','longitude','latitudeodp','longitudeodp','lat','lon','koordinat'],
  tiang: ['nama','label','namatiang','pole','labelpole','latitudepole','longitudepole','latitude','longitude','lat','lon','koordinat'],
  odc: ['nama','label','namaodc','labelodc14','latitude','longitude','latitudeodc','longitudeodc','lat','lon','koordinat'],
  pros: ['tanggal','nama','hp','paket','sales','odp','lat','lon']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Dashboard FTTH')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function baca_(k) {
  const sh = tab_(TAB[k]);
  const wajib = k === 'plg' || k === 'aset';
  if (!sh || sh.getLastRow() < 2) {
    if (wajib) throw new Error('Tab "' + TAB[k] + '" tidak ada atau kosong. Tab yang ada: ' + daftarTab_());
    return [];
  }
  const data = sh.getDataRange().getValues();
  const head = data.shift();
  const pakai = head.map((h, i) => [String(h), i])
    .filter(x => KOLOM[k].includes(x[0].toLowerCase().replace(/[^a-z0-9]/g, '')));
  const tz = Session.getScriptTimeZone();
  if (wajib && pakai.length < 2) throw new Error('Judul kolom tab "' + TAB[k] + '" tidak dikenali. Judul harus di baris 1.');
  return data.map(r => {
    const o = {};
    pakai.forEach(([h, i]) => o[h] = r[i] instanceof Date ? Utilities.formatDate(r[i], tz, 'yyyy-MM-dd') : String(r[i]));
    return o;
  });
}

function ambilData() {
  return { plg: baca_('plg'), aset: baca_('aset'), tiang: baca_('tiang'), odc: baca_('odc'), pros: baca_('pros') };
}

function simpanProspek(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(TAB.pros) || ss.insertSheet(TAB.pros);
  if (sh.getLastRow() === 0) sh.appendRow(KOLOM.pros);
  // cegah isian dianggap rumus
  const aman = v => typeof v === 'number' ? v : String(v || '').replace(/^([=+\-@])/, "'$1");
  // tanda petik menjaga angka 0 di depan nomor HP
  sh.appendRow(KOLOM.pros.map(k => k === 'hp' && p[k] ? "'" + p[k] : aman(p[k])));
}

// Pelanggan dengan status ini tidak dihitung memakai port.
// Kosongkan ( [] ) kalau semua baris pelanggan harus dihitung.
const STATUS_BEBAS = ['dismantled'];

function hitungPort() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const norm = v => String(v).toLowerCase().replace(/[^a-z0-9]/g, '');
  const key = v => String(v).trim().toUpperCase();
  const buka = nama => {
    const sh = tab_(nama);
    if (!sh) throw new Error('Tab tidak ditemukan: ' + nama);
    const data = sh.getDataRange().getValues();
    const head = data.shift().map(norm);
    const kol = h => {
      const i = head.indexOf(h);
      if (i < 0) throw new Error('Kolom tidak ditemukan di ' + nama + ': ' + h);
      return i;
    };
    return { sh, data, kol };
  };

  const p = buka(TAB.plg);
  const iOdp = p.kol('kodeodp'), iPort = p.kol('portodp'), iStat = p.kol('statuspelanggan');
  const pakai = {};
  p.data.forEach(r => {
    const k = key(r[iOdp]);
    if (!k || k === 'NONE' || STATUS_BEBAS.includes(String(r[iStat]).trim().toLowerCase())) return;
    (pakai[k] = pakai[k] || []).push(Number(r[iPort]));
  });

  const a = buka(TAB.aset);
  if (!a.data.length) return;
  const iLabel = a.kol('labelodp18'), iTotal = a.kol('totalodpport');
  const hasil = { portused: [], portidle: [], portstatus: [] };
  let lebih = 0, cek = 0;
  a.data.forEach(r => {
    const k = key(r[iLabel]);
    if (!k) { Object.values(hasil).forEach(h => h.push([''])); return; }
    const total = Number(r[iTotal]) || 8;
    const ports = pakai[k] || [];
    const kosong = [];
    for (let n = 1; n <= total; n++) if (!ports.includes(n)) kosong.push(n);
    if (ports.length > total) lebih++;
    if (total - kosong.length !== ports.length) cek++; // port ganda, kosong, atau di luar 1..total
    hasil.portused.push([ports.length]);
    hasil.portidle.push([kosong.join(', ') || '-']);
    hasil.portstatus.push([ports.length >= total ? 'Full' : 'Available']);
  });

  Object.keys(hasil).forEach(h => {
    const rg = a.sh.getRange(2, a.kol(h) + 1, a.data.length, 1);
    if (h === 'portidle') rg.setNumberFormat('@'); // supaya "2, 5" tidak dibaca angka
    rg.setValues(hasil[h]);
  });
  ss.toast('Melebihi kapasitas: ' + lebih + ' ODP. Nomor port perlu dicek: ' + cek + ' ODP.', 'Hitung port selesai', 15);
}

// Jalankan sekali kalau ingin hitungan diperbarui otomatis tiap jam
function pasangPemicu() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'hitungPort')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hitungPort').timeBased().everyHours(1).create();
}

// Semua kolom tab Pelanggan, hanya untuk ID yang lolos filter
function unduhPelanggan(ids) {
  const data = tab_(TAB.plg).getDataRange().getDisplayValues();
  const head = data.shift();
  const i = head.findIndex(h => ['idpelanggan','customerid','id'].includes(h.toLowerCase().replace(/[^a-z0-9]/g, '')));
  const pilih = new Set(ids);
  return [head].concat(data.filter(r => pilih.has(r[i].trim().toUpperCase())));
}

// Cari tab tanpa membedakan huruf besar, spasi, dan tanda baca
function tab_(nama) {
  const norm = v => v.toLowerCase().replace(/[^a-z0-9]/g, '');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Skrip tidak terhubung ke spreadsheet. Buat lewat menu Ekstensi > Apps Script.');
  return ss.getSheets().find(s => norm(s.getName()) === norm(nama)) || null;
}

function daftarTab_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => '"' + s.getName() + '"').join(', ');
}

// Diagnosa: hanya nama tab, jumlah baris, dan judul kolom (tanpa data pelanggan)
function cekData() {
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(s => {
    const judul = s.getLastColumn() ? s.getRange(1, 1, 1, s.getLastColumn()).getDisplayValues()[0].join(' | ') : '';
    console.log(s.getName() + ' | baris data: ' + Math.max(0, s.getLastRow() - 1) + ' | judul: ' + judul);
  });
}
