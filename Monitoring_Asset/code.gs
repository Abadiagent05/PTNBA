// Sesuaikan dengan nama tab di spreadsheet Anda
const TAB = {
  plg: 'Pelanggan',
  aset: 'Asset ODC-ODP',
  tiang: 'Asset Pole',
  odc: 'ODC',
  pros: 'Calon Pelanggan'
};

// Hanya kolom ini yang dikirim ke browser (huruf kecil, tanpa spasi/simbol)
const KOLOM = {
  plg: [
    'idpelanggan','namapelanggan','nomorteleponpelanggan','customerid','id',
    'status','statuspelanggan','odp','namaodp','kodeodp','portodp',
    'latitude','longitude','lat','lon','lng','koordinat',
    'namapaket','paket','tanggal','tanggaldaftar','tanggalaktivasi',
    'sales','namasales','tanggalisolir','lamanyaisolir','statusbayar',
    'tanggaljatuhtempo','tanggaldismantle'
  ],
  aset: [
    'kodeodp','labelodp18','labelodp','nama','label','labelodc14','odc',
    'odpport','totalodpport','portused','portidle','odpstatus','portstatus',
    'kapasitas','latitude','longitude','latitudeodp','longitudeodp','lat','lon','koordinat'
  ],
  tiang: ['nama','label','namatiang','pole','labelpole','latitudepole','longitudepole','latitude','longitude','lat','lon','koordinat'],
  odc: ['nama','label','namaodc','labelodc14','latitude','longitude','latitudeodc','longitudeodc','lat','lon','koordinat'],
  pros: ['tanggal','nama','hp','paket','sales','odp','lat','lon']
};

const NAMA_HTML = 'Monitoring_Asset';

function doGet(e) {
  // Jika dipanggil dari GitHub dengan ?action=ambilData, kembalikan JSON
  if (e && e.parameter && e.parameter.action === 'ambilData') {
    return jsonOut_(ambilData());
  }
  return HtmlService.createHtmlOutputFromFile(NAMA_HTML)
    .setTitle('Dashboard FTTH')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Endpoint POST untuk simpanProspek & unduhPelanggan dari GitHub
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (req.action === 'simpanProspek') {
      simpanProspek(req.data);
      return jsonOut_({ ok: true });
    }
    if (req.action === 'unduhPelanggan') {
      return jsonOut_({ ok: true, rows: unduhPelanggan(req.ids || []) });
    }
    throw new Error('Action tidak dikenal');
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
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
  const pakai = head
    .map((h, i) => [String(h), i])
    .filter(x => KOLOM[k].includes(x[0].toLowerCase().replace(/[^a-z0-9]/g, '')));
  const tz = Session.getScriptTimeZone();
  if (wajib && pakai.length < 2) {
    throw new Error('Judul kolom tab "' + TAB[k] + '" tidak dikenali. Judul harus di baris 1.');
  }
  return data.map(r => {
    const o = {};
    pakai.forEach(([h, i]) => {
      o[h] = r[i] instanceof Date ? Utilities.formatDate(r[i], tz, 'yyyy-MM-dd') : String(r[i] ?? '');
    });
    return o;
  });
}

function ambilData() {
  return {
    plg: baca_('plg'),
    aset: baca_('aset'),
    tiang: baca_('tiang'),
    odc: baca_('odc'),
    pros: baca_('pros')
  };
}

function simpanProspek(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(TAB.pros) || ss.insertSheet(TAB.pros);
  if (sh.getLastRow() === 0) sh.appendRow(KOLOM.pros);
  const aman = v => typeof v === 'number' ? v : String(v ?? '').replace(/^([=+\-@])/, "'$1");
  sh.appendRow(KOLOM.pros.map(k => {
    const val = p?.[k] ?? '';
    if (k === 'hp') {
      const s = String(val).trim();
      return s ? (s.startsWith("'") ? s : "'" + s) : '';
    }
    return aman(val);
  }));
}

const STATUS_BEBAS = ['dismantled'];

function hitungPort() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const norm = v => String(v ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const key = v => String(v ?? '').trim().toUpperCase();
  const buka = nama => {
    const sh = tab_(nama);
    if (!sh) throw new Error('Tab tidak ditemukan: ' + nama);
    const data = sh.getDataRange().getValues();
    const head = data.shift().map(norm);
    const kol = (...aliases) => {
      for (const h of aliases) {
        const i = head.indexOf(norm(h));
        if (i >= 0) return i;
      }
      throw new Error('Kolom tidak ditemukan di ' + nama + ': ' + aliases.join(' / '));
    };
    const kolOpsional = (...aliases) => {
      for (const h of aliases) {
        const i = head.indexOf(norm(h));
        if (i >= 0) return i;
      }
      return -1;
    };
    return { sh, data, kol, kolOpsional };
  };

  const p = buka(TAB.plg);
  const iOdp = p.kol('kodeodp', 'namaodp', 'odp');
  const iPort = p.kolOpsional('portodp', 'port');
  const iStat = p.kolOpsional('statuspelanggan', 'status');
  const pakai = {};
  p.data.forEach(r => {
    const k = key(r[iOdp]);
    const st = iStat >= 0 ? String(r[iStat] ?? '').trim().toLowerCase() : '';
    if (!k || k === 'NONE' || STATUS_BEBAS.includes(st)) return;
    const nPort = iPort >= 0 ? Number(String(r[iPort] ?? '').replace(/[^\d]/g, '')) : NaN;
    (pakai[k] = pakai[k] || []).push(Number.isFinite(nPort) && nPort > 0 ? nPort : -1);
  });

  const a = buka(TAB.aset);
  if (!a.data.length) return;
  const iLabel = a.kol('labelodp18', 'labelodp', 'kodeodp', 'nama');
  const iTotal = a.kolOpsional('totalodpport', 'odpport', 'kapasitas');
  const iUsed = a.kolOpsional('portused');
  const iIdle = a.kolOpsional('portidle');
  const iStatus = a.kolOpsional('odpstatus', 'portstatus');

  const hasilUsed = [];
  const hasilIdle = [];
  const hasilStatus = [];
  let lebih = 0, cek = 0;

  a.data.forEach(r => {
    const k = key(r[iLabel]);
    if (!k) {
      hasilUsed.push(['']);
      hasilIdle.push(['']);
      hasilStatus.push(['']);
      return;
    }
    const total = iTotal >= 0 ? (Number(r[iTotal]) || 8) : 8;
    const rawPorts = pakai[k] || [];
    const validPorts = rawPorts.filter(n => n > 0);
    const kosong = [];
    for (let n = 1; n <= total; n++) if (!validPorts.includes(n)) kosong.push(n);

    if (rawPorts.length > total) lebih++;
    if (validPorts.length !== rawPorts.length || total - kosong.length !== validPorts.length) cek++;

    hasilUsed.push([rawPorts.length]);
    hasilIdle.push([kosong.join(', ') || '-']);
    hasilStatus.push([rawPorts.length >= total ? 'Full' : 'Available']);
  });

  if (iUsed >= 0) a.sh.getRange(2, iUsed + 1, a.data.length, 1).setValues(hasilUsed);
  if (iIdle >= 0) {
    const rgIdle = a.sh.getRange(2, iIdle + 1, a.data.length, 1);
    rgIdle.setNumberFormat('@');
    rgIdle.setValues(hasilIdle);
  }
  if (iStatus >= 0) a.sh.getRange(2, iStatus + 1, a.data.length, 1).setValues(hasilStatus);

  ss.toast('Melebihi kapasitas: ' + lebih + ' ODP. Nomor port perlu dicek: ' + cek + ' ODP.', 'Hitung port selesai', 15);
}

function pasangPemicu() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'hitungPort')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hitungPort').timeBased().everyHours(1).create();
}

function unduhPelanggan(ids) {
  const sh = tab_(TAB.plg);
  if (!sh) throw new Error('Tab "' + TAB.plg + '" tidak ditemukan.');
  const data = sh.getDataRange().getDisplayValues();
  const head = data.shift() || [];
  const i = head.findIndex(h => ['idpelanggan', 'customerid', 'id'].includes(h.toLowerCase().replace(/[^a-z0-9]/g, '')));
  if (i < 0) throw new Error('Kolom ID pelanggan tidak ditemukan di tab "' + TAB.plg + '".');
  const pilih = new Set((ids || []).map(x => String(x ?? '').trim().toUpperCase()));
  return [head].concat(data.filter(r => pilih.has(String(r[i] ?? '').trim().toUpperCase())));
}

function tab_(nama) {
  const norm = v => String(v ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Skrip tidak terhubung ke spreadsheet. Buat lewat menu Ekstensi > Apps Script.');
  return ss.getSheets().find(s => norm(s.getName()) === norm(nama)) || null;
}

function daftarTab_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => '"' + s.getName() + '"').join(', ');
}

function cekData() {
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(s => {
    const judul = s.getLastColumn() ? s.getRange(1, 1, 1, s.getLastColumn()).getDisplayValues()[0].join(' | ') : '';
    console.log(s.getName() + ' | baris data: ' + Math.max(0, s.getLastRow() - 1) + ' | judul: ' + judul);
  });
}
