const SPREADSHEET_ID = '15ImlLAVQ2NEKfNVjZEF9YfOXrWMBzG922I2K9YLEDxk';

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

const SHEET_USERS = 'USERS';
const SHEET_PEGAWAI = 'PEGAWAI';
const SHEET_PERIODE = 'PERIODE';
const SHEET_CONFIG = 'CONFIG';

const ALLOWED_UNITS = [
  'Unit Layanan Sukabumi',
  'UP3 Sukabumi',
  'ULP Sukaraja',
  'ULP Sukabumi Kota',
  'ULP Cibadak',
  'ULP Cicurug',
  'ULP Cikembar',
  'ULP Palabuhanratu'
];

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action || 'init';

    if (action === 'verify') {
      return verifySuratHtml_(p);
    }

    if (action === 'init') {
      const auth = authorize_(p.unit, p.pin);
      if (!auth.ok) return json_(auth);
      return json_(getWorkspaceData_(auth.user, p.periode || ''));
    }

    if (action === 'units') {
      return json_({ ok: true, units: ALLOWED_UNITS });
    }

    return json_({ ok: false, message: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, message: err.message });
  }
}

function buildVerifyCodeGas_(nomorSurat, noInduk, penempatan, periodeSelesai) {
  const raw = [nomorSurat || '', noInduk || '', penempatan || '', periodeSelesai || ''].join('|');
  let h = 2166136261;
  for (let i = 0; i < raw.length; i++) {
    h ^= raw.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  const hex = (h >>> 0).toString(16).toUpperCase().padStart(8, '0').slice(0, 6);
  const nik = String(noInduk || '0000').replace(/\D/g, '').slice(-6) || '000000';
  return 'STG-' + nik + '-' + hex;
}

function verifySuratHtml_(p) {
  const code = String(p.id || '').trim();
  const unitParam = normalizeUnit_(p.unit || '');
  const nikParam = String(p.nik || '').replace(/\D/g, '');
  const noParam = String(p.no || '').trim();
  const expParam = String(p.exp || '').trim();

  const ss = getSpreadsheet_();
  const pegSh = ss.getSheetByName(SHEET_PEGAWAI);
  const cfgSh = ss.getSheetByName(SHEET_CONFIG);

  let periodeSelesai = expParam || '31 DESEMBER 2026';
  if (cfgSh) {
    const cfgVals = cfgSh.getDataRange().getValues();
    for (let i = 1; i < cfgVals.length; i++) {
      if (String(cfgVals[i][0] || '').trim() === 'periodeSelesai' && cfgVals[i][1]) {
        periodeSelesai = String(cfgVals[i][1]).trim();
      }
    }
  }

  let matched = null;
  if (pegSh) {
    const vals = pegSh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      const nomorSurat = String(r[2] || '').trim();
      const pemberiTugas = String(r[3] || 'IRWAN MUNANDAR').trim();
      const noInduk = String(r[4] || '').trim();
      const namaPenerima = String(r[5] || '').trim();
      const penempatan = normalizeUnit_(r[6]);
      const jabatan = String(r[7] || '').trim();

      if (!namaPenerima && !noInduk) continue;
      const expectedCode = buildVerifyCodeGas_(nomorSurat, noInduk, penempatan, periodeSelesai);
      if (expectedCode === code) {
        matched = { nomorSurat, pemberiTugas, noInduk, namaPenerima, penempatan, jabatan, code };
        break;
      }
    }
  }

  const statusText = matched ? 'VALID / TERDAFTAR' : 'TIDAK COCOK / CEK DATA';
  const statusColor = matched ? '#0f766e' : '#b91c1c';
  const nama = matched ? matched.namaPenerima : '-';
  const nik = matched ? matched.noInduk : (nikParam || '-');
  const unit = matched ? matched.penempatan : (unitParam || '-');
  const nomor = matched ? matched.nomorSurat : (noParam || '-');
  const jabatan = matched ? matched.jabatan : '-';

  const html = `<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Verifikasi Surat Tugas P2TL</title>
  <style>
    body{font-family:Arial,sans-serif;background:#f3f5f8;margin:0;padding:20px;color:#18202c}
    .card{max-width:460px;margin:0 auto;background:#fff;border:1px solid #d6dde6;border-radius:10px;padding:18px}
    .badge{display:inline-block;padding:4px 10px;border-radius:999px;color:#fff;font-weight:700;font-size:12px;background:${statusColor}}
    table{width:100%;border-collapse:collapse;margin-top:12px;font-size:13px}
    td{padding:6px 4px;border-bottom:1px solid #eef2f6;vertical-align:top}
    td:first-child{color:#5b6778;width:120px}
  </style></head><body><div class="card">
    <h3 style="margin:0 0 8px">Verifikasi Surat Tugas P2TL</h3>
    <span class="badge">${statusText}</span>
    <table>
      <tr><td>Kode ID</td><td><b>${code}</b></td></tr>
      <tr><td>Nomor Surat</td><td>${nomor}</td></tr>
      <tr><td>Nama</td><td>${nama}</td></tr>
      <tr><td>No. Induk</td><td>${nik}</td></tr>
      <tr><td>Wilayah Kerja</td><td>${unit}</td></tr>
      <tr><td>Berlaku s.d.</td><td>${periodeSelesai}</td></tr>
      <tr><td>Jabatan</td><td>${jabatan}</td></tr>
    </table>
  </div></body></html>`;

  return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const body = JSON.parse(raw);
    const auth = authorize_(body.unit, body.pin);
    if (!auth.ok) return json_(auth);

    if (body.action === 'saveRows') {
      return json_(saveRows_(auth.user, body.payload || {}));
    }

    if (body.action === 'saveConfig') {
      if (auth.user.role !== 'SUPER_ADMIN') {
        return json_({ ok: false, message: 'Hanya Unit Layanan Sukabumi (SUPER_ADMIN) yang bisa mengubah konfigurasi global.' });
      }
      return json_(saveConfig_(body.payload || {}));
    }

    return json_({ ok: false, message: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, message: err.message });
  }
}

function authorize_(unitInput, pinInput) {
  const unitNorm = normalizeUnit_(unitInput);
  const pin = String(pinInput || '').trim();
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_USERS);

  if (!sh) {
    return { ok: false, message: 'Tab USERS belum dibuat di Google Sheets.' };
  }

  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    const u = normalizeUnit_(vals[i][0]);
    const role = String(vals[i][1] || 'UNIT_ADMIN').trim().toUpperCase();
    const storedPin = String(vals[i][2] || '').trim();
    const aktif = String(vals[i][3] || 'TRUE').trim().toUpperCase() !== 'FALSE';

    if (aktif && u.toLowerCase() === unitNorm.toLowerCase() && storedPin === pin) {
      const effectiveRole = (u === 'Unit Layanan Sukabumi') ? 'SUPER_ADMIN' : 'UNIT_ADMIN';
      return {
        ok: true,
        user: {
          unit: u,
          role: role === 'SUPER_ADMIN' && u === 'Unit Layanan Sukabumi' ? 'SUPER_ADMIN' : effectiveRole
        }
      };
    }
  }

  return { ok: false, message: 'Unit atau PIN tidak valid.' };
}

function getWorkspaceData_(user, periodeFilter) {
  const ss = getSpreadsheet_();
  const isSuper = user.role === 'SUPER_ADMIN';

  const pegSh = ss.getSheetByName(SHEET_PEGAWAI);
  const rows = [];
  if (pegSh) {
    const vals = pegSh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      if (!r[5] && !r[4]) continue;
      const penempatan = normalizeUnit_(r[6]);
      if (!isSuper && penempatan.toLowerCase() !== user.unit.toLowerCase()) continue;

      const periode = String(r[1] || '').trim();
      if (periodeFilter && periode && periode !== periodeFilter) continue;

      rows.push({
        rowIndex: i + 1,
        no: r[0] || i,
        periode: periode,
        nomorSurat: String(r[2] || '').trim(),
        pemberiTugas: String(r[3] || 'IRWAN MUNANDAR').trim(),
        noInduk: String(r[4] || '').trim(),
        namaPenerima: String(r[5] || '').trim(),
        penempatan: penempatan,
        jabatan: String(r[7] || '').trim()
      });
    }
  }

  const config = {
    kotaTerbit: 'Sukabumi',
    tanggalTerbit: '01 Desember 2026',
    periodeMulai: '01 DESEMBER 2026',
    periodeSelesai: '31 DESEMBER 2026',
    dasarSuratKuasa:
      'Surat Kuasa PT. PLN (Persero) UP3 Sukabumi Nomor 0001.Sku/DAN.01.02/F02130000/2026 Tanggal 02 Januari 2026',
    jabatanPemberi: 'Manager PT. PLN Services Unit Layanan Sukabumi & Cianjur',
    namaPerusahaan: 'PT. PLN SERVICES',
    alamatFooter:
      'PT. PLN Services • Area Layanan Sukabumi & Cianjur • Jl. Sriwidari No. 74 Sukabumi 43114 • Phone +62266 6244378',
    logoUrl: '',
    capUrl: '',
    ttdUrl: '',
    capX: '0',
    capY: '0',
    capSize: '62',
    ttdX: '-28',
    ttdY: '0',
    ttdSize: '56',
    nomorSuratUrut: '01',
    nomorSuratPrefix: 'STG/SDM.00.03/AREA.SKI-CJR',
    nomorSuratTahun: '2026'
  };

  const cfgSh = ss.getSheetByName(SHEET_CONFIG);
  if (cfgSh) {
    const mapLower = {};
    Object.keys(config).forEach(k => { mapLower[k.toLowerCase()] = k; });
    const vals = cfgSh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      const key = mapLower[String(vals[i][0] || '').trim().toLowerCase()];
      if (key) config[key] = String(vals[i][1] || '').trim();
    }
  }

  const perSh = ss.getSheetByName(SHEET_PERIODE);
  const periods = [];
  if (perSh) {
    const vals = perSh.getDataRange().getValues();
    for (let i = 1; i < vals.length; i++) {
      const pCode = String(vals[i][0] || '').trim();
      if (!pCode) continue;
      periods.push({
        periode: pCode,
        kotaTerbit: String(vals[i][1] || config.kotaTerbit).trim(),
        tanggalTerbit: String(vals[i][2] || config.tanggalTerbit).trim(),
        periodeMulai: String(vals[i][3] || config.periodeMulai).trim(),
        periodeSelesai: String(vals[i][4] || config.periodeSelesai).trim(),
        dasarSuratKuasa: String(vals[i][5] || config.dasarSuratKuasa).trim(),
        jabatanPemberi: String(vals[i][6] || config.jabatanPemberi).trim(),
        namaPerusahaan: String(vals[i][7] || config.namaPerusahaan).trim(),
        alamatFooter: String(vals[i][8] || config.alamatFooter).trim()
      });
    }
  }

  return {
    ok: true,
    user: user,
    allowedUnits: isSuper ? ALLOWED_UNITS : [user.unit],
    rows: rows,
    periods: periods,
    config: config
  };
}

function saveRows_(user, payload) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_PEGAWAI);
  if (!sh) return { ok: false, message: 'Tab PEGAWAI tidak ditemukan.' };

  const isSuper = user.role === 'SUPER_ADMIN';
  const updates = payload.updates || [];
  const newRows = payload.newRows || [];
  let updatedCount = 0;
  let addedCount = 0;

  updates.forEach(item => {
    const rowIdx = Number(item.rowIndex || 0);
    if (rowIdx < 2) return;

    const currentUnit = normalizeUnit_(sh.getRange(rowIdx, 7).getValue());
    if (!isSuper && currentUnit.toLowerCase() !== user.unit.toLowerCase()) {
      throw new Error('Akses ditolak: baris milik unit lain.');
    }

    const nextUnit = isSuper ? normalizeUnit_(item.penempatan || currentUnit) : user.unit;
    sh.getRange(rowIdx, 1, 1, 8).setValues([[
      item.no || (rowIdx - 1),
      item.periode || '',
      item.nomorSurat || '',
      item.pemberiTugas || 'IRWAN MUNANDAR',
      item.noInduk || '',
      item.namaPenerima || '',
      nextUnit,
      item.jabatan || ''
    ]]);
    updatedCount++;
  });

  newRows.forEach(item => {
    const nextUnit = isSuper ? normalizeUnit_(item.penempatan || user.unit) : user.unit;
    sh.appendRow([
      item.no || '',
      item.periode || '',
      item.nomorSurat || '',
      item.pemberiTugas || 'IRWAN MUNANDAR',
      item.noInduk || '',
      item.namaPenerima || '',
      nextUnit,
      item.jabatan || ''
    ]);
    addedCount++;
  });

  return { ok: true, updated: updatedCount, added: addedCount };
}

function saveConfig_(payload) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_CONFIG);
  if (!sh) return { ok: false, message: 'Tab CONFIG tidak ditemukan.' };

  const vals = sh.getDataRange().getValues();
  const rowMap = {};
  for (let i = 1; i < vals.length; i++) {
    const k = String(vals[i][0] || '').trim().toLowerCase();
    if (k) rowMap[k] = i + 1;
  }

  Object.keys(payload).forEach(k => {
    const kl = k.toLowerCase();
    const val = String(payload[k] ?? '');
    if (rowMap[kl]) {
      sh.getRange(rowMap[kl], 2).setValue(val);
    } else {
      sh.appendRow([k, val]);
    }
  });

  return { ok: true };
}

function normalizeUnit_(val) {
  const raw = String(val || '').trim().toLowerCase().replace(/\s+/g, ' ');
  const compact = raw.replace(/\s+/g, '');
  const map = {
    'unitlayananasukabumi': 'Unit Layanan Sukabumi',
    'unitlayanansukabumi': 'Unit Layanan Sukabumi',
    'up3sukabumi': 'UP3 Sukabumi',
    'ulpsukaraja': 'ULP Sukaraja',
    'ulpsukabumikota': 'ULP Sukabumi Kota',
    'ulpcibadak': 'ULP Cibadak',
    'ulpcicurug': 'ULP Cicurug',
    'ulpcikembar': 'ULP Cikembar',
    'ulppalabuhanratu': 'ULP Palabuhanratu'
  };
  return map[compact] || String(val || '').trim();
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
