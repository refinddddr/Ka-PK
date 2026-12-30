const SPREADSHEET_ID = '1IrxfcA0q6S4iosTckfIRGIzJL979AdJ2CINjNPE8Fl8';
const PHOTO_FOLDER_ID = '1qszJFogwiGxVL0iQDfXl5EljM-O3UYBw';

function getDb() {
  try {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  } catch (err) {
    const files = DriveApp.getFilesByName('DB_Kas_PK');
    if (files.hasNext()) {
      return SpreadsheetApp.open(files.next());
    }
    throw new Error('Spreadsheet DB_Kas_PK tidak ditemukan');
  }
}

function getPhotoFolder() {
  try {
    return DriveApp.getFolderById(PHOTO_FOLDER_ID);
  } catch (err) {
    const folders = DriveApp.getFoldersByName('Foto_Nota_Kas_PK');
    if (folders.hasNext()) {
      return folders.next();
    }
    throw new Error('Folder Foto_Nota_Kas_PK tidak ditemukan');
  }
}

function ensureSheets(ss) {
  const specs = {
    TRANSAKSI: ['id', 'tanggal', 'jenis', 'peran', 'kategori', 'nama', 'nominal', 'lokasi', 'catatan', 'foto_url', 'created_at'],
    KATEGORI: ['id', 'jenis', 'nama', 'ikon'],
    ANGGOTA: ['id', 'nama', 'jabatan', 'status', 'created_at'],
    ADMIN: ['id', 'nama', 'pin', 'status'],
    PENGATURAN: ['key', 'value']
  };

  Object.keys(specs).forEach(function(name) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(specs[name]);
      seedSheet(sheet, name);
    }
  });
}

function seedSheet(sheet, name) {
  const now = new Date().toISOString();
  if (name === 'KATEGORI') {
    const rows = [
      ['KAT01', 'Pemasukan', 'Kas Rutin', 'wallet'],
      ['KAT02', 'Pemasukan', 'Sumbangan', 'gift'],
      ['KAT03', 'Pemasukan', 'Sisa Kegiatan', 'coins'],
      ['KAT04', 'Pemasukan', 'Lainnya', 'plus-circle'],
      ['KAT05', 'Pengeluaran', 'Galon / Air', 'droplet'],
      ['KAT06', 'Pengeluaran', 'Kebersihan & Ruang', 'sparkles'],
      ['KAT07', 'Pengeluaran', 'Perlengkapan & Listrik', 'zap'],
      ['KAT08', 'Pengeluaran', 'ATK & Cetak', 'printer'],
      ['KAT09', 'Pengeluaran', 'Konsumsi / Rapat', 'coffee'],
      ['KAT10', 'Pengeluaran', 'Kegiatan', 'flag'],
      ['KAT11', 'Pengeluaran', 'Lainnya', 'more-horizontal']
    ];
    rows.forEach(function(r) { sheet.appendRow(r); });
  } else if (name === 'ANGGOTA') {
    const members = ['Refin', 'Afifah', 'Riri', 'Adri', 'Yuk Ida', 'Kak Adit'];
    members.forEach(function(m, idx) {
      sheet.appendRow(['ANG0' + (idx + 1), m, 'Anggota PK', 'Aktif', now]);
    });
  } else if (name === 'ADMIN') {
    sheet.getRange('C2:C100').setNumberFormat('@');
    sheet.appendRow(['ADM01', 'Refin', '1221', 'Aktif']);
    sheet.appendRow(['ADM02', 'Afifah', '3321', 'Aktif']);
  } else if (name === 'PENGATURAN') {
    const settings = [
      ['nama_aplikasi', 'Kas PK'],
      ['instansi', 'Bidang Pencegahan dan Kesiapsiagaan — BPBD Kab. OKU Timur'],
      ['folder_foto', PHOTO_FOLDER_ID],
      ['target_bulanan', '500000'],
      ['iuran_rutin', '20000']
    ];
    settings.forEach(function(s) { sheet.appendRow(s); });
  }
}

function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  const result = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row.join('') === '') continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      let val = row[j];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      obj[headers[j]] = val;
    }
    result.push(obj);
  }
  return result;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const ss = getDb();
    ensureSheets(ss);
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';

    if (action === 'verifyPin') {
      const pin = String(e.parameter.pin || '').trim();
      const admins = sheetToObjects(ss.getSheetByName('ADMIN'));
      const match = admins.find(function(a) {
        return String(a.pin).trim() === pin && String(a.status).toLowerCase() === 'aktif';
      });
      if (match) {
        return jsonResponse({ status: 'ok', valid: true, admin: { id: match.id, nama: match.nama } });
      }
      return jsonResponse({ status: 'ok', valid: false });
    }

    const transaksi = sheetToObjects(ss.getSheetByName('TRANSAKSI'));
    const kategori = sheetToObjects(ss.getSheetByName('KATEGORI'));
    const anggota = sheetToObjects(ss.getSheetByName('ANGGOTA'));
    const pengaturanRows = sheetToObjects(ss.getSheetByName('PENGATURAN'));
    const pengaturan = {};
    pengaturanRows.forEach(function(r) {
      pengaturan[r.key] = r.value;
    });

    return jsonResponse({
      status: 'ok',
      transaksi: transaksi,
      kategori: kategori,
      anggota: anggota,
      pengaturan: pengaturan
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}

function uploadBase64Photo(base64Data, filename) {
  if (!base64Data) return '';
  const folder = getPhotoFolder();
  const parts = base64Data.split(',');
  const raw = parts.length > 1 ? parts[1] : parts[0];
  let mime = 'image/jpeg';
  if (parts.length > 1 && parts[0].indexOf('image/png') !== -1) {
    mime = 'image/png';
  }
  const blob = Utilities.newBlob(Utilities.base64Decode(raw), mime, filename || ('nota_' + Date.now() + '.jpg'));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://lh3.googleusercontent.com/d/' + file.getId();
}

function findRowIndexById(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      return i + 1;
    }
  }
  return -1;
}

function doPost(e) {
  try {
    const ss = getDb();
    ensureSheets(ss);
    const rawBody = (e.postData && e.postData.contents) ? e.postData.contents : (e.parameter && e.parameter.payload ? e.parameter.payload : '{}');
    const body = JSON.parse(rawBody);
    const action = body.action;

    if (action === 'verifyPin') {
      const pin = String(body.pin || '').trim();
      const admins = sheetToObjects(ss.getSheetByName('ADMIN'));
      const match = admins.find(function(a) {
        return String(a.pin).trim() === pin && String(a.status).toLowerCase() === 'aktif';
      });
      if (match) {
        return jsonResponse({ status: 'ok', valid: true, admin: { id: match.id, nama: match.nama } });
      }
      return jsonResponse({ status: 'ok', valid: false });
    }

    if (action === 'addTransaksi') {
      const sheet = ss.getSheetByName('TRANSAKSI');
      const item = body.data;
      let fotoUrl = item.foto_url || '';
      if (item.foto_base64) {
        fotoUrl = uploadBase64Photo(item.foto_base64, 'nota_' + item.id + '.jpg');
      }
      sheet.appendRow([
        item.id,
        item.tanggal,
        item.jenis,
        item.peran,
        item.kategori,
        item.nama,
        Number(item.nominal) || 0,
        item.lokasi || '',
        item.catatan || '',
        fotoUrl,
        item.created_at || new Date().toISOString()
      ]);
      return jsonResponse({ status: 'ok', foto_url: fotoUrl });
    }

    if (action === 'addBatchTransaksi') {
      const sheet = ss.getSheetByName('TRANSAKSI');
      const items = body.data || [];
      const urls = {};
      items.forEach(function(item) {
        let fotoUrl = item.foto_url || '';
        if (item.foto_base64) {
          fotoUrl = uploadBase64Photo(item.foto_base64, 'nota_' + item.id + '.jpg');
        }
        urls[item.id] = fotoUrl;
        sheet.appendRow([
          item.id,
          item.tanggal,
          item.jenis,
          item.peran,
          item.kategori,
          item.nama,
          Number(item.nominal) || 0,
          item.lokasi || '',
          item.catatan || '',
          fotoUrl,
          item.created_at || new Date().toISOString()
        ]);
      });
      return jsonResponse({ status: 'ok', urls: urls });
    }

    if (action === 'updateTransaksi') {
      const sheet = ss.getSheetByName('TRANSAKSI');
      const item = body.data;
      const rowIdx = findRowIndexById(sheet, item.id);
      if (rowIdx === -1) return jsonResponse({ status: 'error', message: 'Transaksi tidak ditemukan' });
      let fotoUrl = item.foto_url || '';
      if (item.foto_base64) {
        fotoUrl = uploadBase64Photo(item.foto_base64, 'nota_' + item.id + '.jpg');
      }
      sheet.getRange(rowIdx, 1, 1, 11).setValues([[
        item.id,
        item.tanggal,
        item.jenis,
        item.peran,
        item.kategori,
        item.nama,
        Number(item.nominal) || 0,
        item.lokasi || '',
        item.catatan || '',
        fotoUrl,
        item.created_at || new Date().toISOString()
      ]]);
      return jsonResponse({ status: 'ok', foto_url: fotoUrl });
    }

    if (action === 'deleteTransaksi') {
      const sheet = ss.getSheetByName('TRANSAKSI');
      const rowIdx = findRowIndexById(sheet, body.id);
      if (rowIdx !== -1) sheet.deleteRow(rowIdx);
      return jsonResponse({ status: 'ok' });
    }

    if (action === 'addAnggota') {
      const sheet = ss.getSheetByName('ANGGOTA');
      const item = body.data;
      sheet.appendRow([item.id, item.nama, item.jabatan || 'Anggota PK', item.status || 'Aktif', item.created_at || new Date().toISOString()]);
      return jsonResponse({ status: 'ok' });
    }

    if (action === 'updateAnggota') {
      const sheet = ss.getSheetByName('ANGGOTA');
      const item = body.data;
      const rowIdx = findRowIndexById(sheet, item.id);
      if (rowIdx === -1) return jsonResponse({ status: 'error', message: 'Anggota tidak ditemukan' });
      sheet.getRange(rowIdx, 1, 1, 5).setValues([[item.id, item.nama, item.jabatan || 'Anggota PK', item.status || 'Aktif', item.created_at || new Date().toISOString()]]);
      return jsonResponse({ status: 'ok' });
    }

    if (action === 'deleteAnggota') {
      const sheet = ss.getSheetByName('ANGGOTA');
      const rowIdx = findRowIndexById(sheet, body.id);
      if (rowIdx !== -1) sheet.deleteRow(rowIdx);
      return jsonResponse({ status: 'ok' });
    }

    if (action === 'addKategori') {
      const sheet = ss.getSheetByName('KATEGORI');
      const item = body.data;
      sheet.appendRow([item.id, item.jenis, item.nama, item.ikon || 'tag']);
      return jsonResponse({ status: 'ok' });
    }

    if (action === 'deleteKategori') {
      const sheet = ss.getSheetByName('KATEGORI');
      const rowIdx = findRowIndexById(sheet, body.id);
      if (rowIdx !== -1) sheet.deleteRow(rowIdx);
      return jsonResponse({ status: 'ok' });
    }

    if (action === 'updatePengaturan') {
      const sheet = ss.getSheetByName('PENGATURAN');
      const settings = body.data || {};
      const data = sheet.getDataRange().getValues();
      Object.keys(settings).forEach(function(k) {
        let found = false;
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][0]) === k) {
            sheet.getRange(i + 1, 2).setValue(String(settings[k]));
            found = true;
            break;
          }
        }
        if (!found) {
          sheet.appendRow([k, String(settings[k])]);
        }
      });
      return jsonResponse({ status: 'ok' });
    }

    return jsonResponse({ status: 'error', message: 'Action tidak dikenal' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}
