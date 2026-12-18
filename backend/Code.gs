const SPREADSHEET_ID = '1odhj1mj_ZiyaXX2SRqMKq3Mrno1CzAkjGlRTAFLrVDo';
const SHEET_COMPLAINTS = 'Complaints';
const SHEET_USERS = 'Users';
const SHEET_TOKO = 'Toko';
const SHEET_TRACELOG = 'TraceLog';
const FOLDER_LAMPIRAN_NAME = 'Lampiran Usulan Online';
const FOLDER_LAMPIRAN_ID = '1LkFS_lmPLpW5WMVqDL2ncZ3FWQ-0S6X4';

function getTargetSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'getAll';
    if (action === 'ping') {
      return jsonResponse({ status: 'ok', message: 'Web Usulan Online Standalone API aktif' });
    }
    return jsonResponse({ status: 'ok', data: getAllData() });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = payload.action;

    if (action === 'createComplaint') {
      const created = createComplaintRow(payload.data || {});
      return jsonResponse({ status: 'ok', data: created, allData: getAllData() });
    }
    if (action === 'updateComplaint') {
      const updated = updateComplaintRow(payload.data || {});
      return jsonResponse({ status: 'ok', data: updated, allData: getAllData() });
    }
    if (action === 'updatePin') {
      const pinRes = updateUserPin(payload.data || {});
      return jsonResponse({ status: 'ok', data: pinRes, allData: getAllData() });
    }

    return jsonResponse({ status: 'error', message: 'Action tidak dikenali: ' + action });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message });
  } finally {
    lock.releaseLock();
  }
}

function ensureComplaintsHeaders(sheet) {
  const requiredHeaders = ['Toko', 'Estimasi_GO'];
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());

  let nextCol = lastCol + 1;
  requiredHeaders.forEach(req => {
    if (currentHeaders.indexOf(req) === -1) {
      sheet.getRange(1, nextCol).setValue(req);
      currentHeaders.push(req);
      nextCol++;
    }
  });
  return currentHeaders;
}

function appendTraceLog(entry) {
  const ss = getTargetSpreadsheet();
  let logSheet = ss.getSheetByName(SHEET_TRACELOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_TRACELOG);
    logSheet.appendRow([
      'Timestamp',
      'Action',
      'ID_Tiket',
      'Pelaku_NIK',
      'Pelaku_Nama',
      'Ringkasan'
    ]);
  } else if (logSheet.getLastRow() === 0) {
    logSheet.appendRow([
      'Timestamp',
      'Action',
      'ID_Tiket',
      'Pelaku_NIK',
      'Pelaku_Nama',
      'Ringkasan'
    ]);
  }

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  logSheet.appendRow([
    nowStr,
    String(entry.Action || ''),
    String(entry.ID_Tiket || ''),
    String(entry.Pelaku_NIK || ''),
    String(entry.Pelaku_Nama || ''),
    String(entry.Ringkasan || '')
  ]);
}

function getAllData() {
  const ss = getTargetSpreadsheet();
  const cSheet = ss.getSheetByName(SHEET_COMPLAINTS);
  const uSheet = ss.getSheetByName(SHEET_USERS);
  const tSheet = ss.getSheetByName(SHEET_TOKO);
  const lSheet = ss.getSheetByName(SHEET_TRACELOG);

  return {
    complaints: cSheet ? sheetToObjects(cSheet) : [],
    users: uSheet ? sheetToObjects(uSheet) : [],
    toko: tSheet ? sheetToObjects(tSheet) : [],
    tracelog: lSheet ? sheetToObjects(lSheet) : []
  };
}

function sheetToObjects(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h).trim());
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row.some(cell => String(cell).trim() !== '')) continue;

    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      let val = row[j];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      obj[headers[j]] = val === null || val === undefined ? '' : String(val);
    }
    rows.push(obj);
  }
  return rows;
}

function generateNextTicketId(sheet) {
  const lastRow = sheet.getLastRow();
  let maxNum = 0;
  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 1, lastRow, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const m = String(ids[i][0]).match(/#?CMP-(\d+)/i);
      if (m) {
        const num = parseInt(m[1], 10);
        if (num > maxNum) maxNum = num;
      }
    }
  }
  return '#CMP-' + String(maxNum + 1).padStart(3, '0');
}

function saveAttachmentToDrive(ticketId, fileName, mimeType, base64Data) {
  if (!base64Data) return '';
  const folder = DriveApp.getFolderById(FOLDER_LAMPIRAN_ID);
  const bytes = Utilities.base64Decode(base64Data);
  const safeName = ticketId.replace('#', '') + '_' + (fileName || 'lampiran');
  const blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', safeName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function createComplaintRow(item) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_COMPLAINTS);
  if (!sheet) throw new Error('Sheet "' + SHEET_COMPLAINTS + '" tidak ditemukan.');

  const headers = ensureComplaintsHeaders(sheet);
  const id = generateNextTicketId(sheet);
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  let fileUrl = '';
  const base64 = String(item.Lampiran_Base64 || item.Foto_Base64 || '').trim();
  if (base64) {
    fileUrl = saveAttachmentToDrive(
      id,
      String(item.Lampiran_Nama || item.Foto_Nama || 'lampiran').trim(),
      String(item.Lampiran_MimeType || item.Foto_MimeType || '').trim(),
      base64
    );
  }

  let catatan = String(item.Catatan || 'Menunggu eksekutor mengambil tiket.').trim();
  if (fileUrl) {
    catatan += ` | Lampiran: ${fileUrl}`;
  }

  const fieldMap = {
    ID: id,
    NIK_Pengusul: String(item.NIK_Pengusul || '').trim(),
    Pengusul: String(item.Pengusul || '').trim(),
    Toko: String(item.Toko || '').trim(),
    Perihal: String(item.Perihal || '').trim(),
    Tanggal_Usulan: String(item.Tanggal_Usulan || today).trim(),
    Estimasi_GO: String(item.Estimasi_GO || '').trim(),
    NIK_Eksekutor: '',
    Eksekutor: '',
    Tanggal_Diambil: '',
    Tanggal_Selesai: '',
    Progres_Persen: '0%',
    Status: 'Menunggu',
    Catatan: catatan
  };

  const row = headers.map(h => (Object.prototype.hasOwnProperty.call(fieldMap, h) ? fieldMap[h] : ''));
  sheet.appendRow(row);

  appendTraceLog({
    Action: 'CREATE_COMPLAINT',
    ID_Tiket: id,
    Pelaku_NIK: fieldMap.NIK_Pengusul,
    Pelaku_Nama: fieldMap.Pengusul,
    Ringkasan: `Toko: ${fieldMap.Toko || '-'} | Perihal: ${fieldMap.Perihal} | Estimasi GO: ${fieldMap.Estimasi_GO || '-'} | Status: Menunggu`
  });

  return { ID: id, Toko: fieldMap.Toko, Estimasi_GO: fieldMap.Estimasi_GO, fileUrl: fileUrl };
}

function updateComplaintRow(item) {
  if (!item.ID) throw new Error('ID tiket wajib diisi.');
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_COMPLAINTS);
  if (!sheet) throw new Error('Sheet "' + SHEET_COMPLAINTS + '" tidak ditemukan.');

  const headers = ensureComplaintsHeaders(sheet);
  const lastRow = sheet.getLastRow();
  const lastCol = headers.length;
  const dataRange = sheet.getRange(2, 1, lastRow, lastCol);
  const values = dataRange.getValues();

  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(item.ID).trim()) {
      for (let colIdx = 0; colIdx < headers.length; colIdx++) {
        const key = headers[colIdx];
        if (Object.prototype.hasOwnProperty.call(item, key) && key !== 'ID') {
          values[i][colIdx] = item[key];
        }
      }
      dataRange.setValues(values);

      appendTraceLog({
        Action: 'UPDATE_COMPLAINT',
        ID_Tiket: item.ID,
        Pelaku_NIK: String(item.NIK_Eksekutor || ''),
        Pelaku_Nama: String(item.Eksekutor || ''),
        Ringkasan: `Status: ${item.Status || '-'} | Progres: ${item.Progres_Persen || '0%'} | Estimasi GO: ${item.Estimasi_GO || '-'} | Tgl Selesai: ${item.Tanggal_Selesai || '-'}`
      });

      return item;
    }
  }
  throw new Error('Tiket ' + item.ID + ' tidak ditemukan.');
}

function updateUserPin(payload) {
  const nik = String(payload.NIK || '').trim();
  const oldPin = String(payload.oldPin || '').trim();
  const newPin = String(payload.newPin || payload.PIN || '').trim();
  if (!nik || !newPin) throw new Error('NIK dan password baru wajib diisi.');

  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) throw new Error('Sheet "' + SHEET_USERS + '" tidak ditemukan.');

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const nikCol = headers.indexOf('NIK') + 1;
  const namaCol = headers.indexOf('Nama') + 1;
  const pinCol = headers.indexOf('PIN') + 1;

  for (let r = 2; r <= lastRow; r++) {
    if (String(sheet.getRange(r, nikCol).getValue()).trim() === nik) {
      const namaUser = namaCol > 0 ? String(sheet.getRange(r, namaCol).getValue()).trim() : '';
      const currentPin = String(sheet.getRange(r, pinCol).getValue()).trim().replace(/^'/, '');
      if (currentPin !== '' && currentPin !== oldPin) {
        throw new Error('Password lama tidak sesuai.');
      }
      sheet.getRange(r, pinCol).setValue("'" + newPin);

      appendTraceLog({
        Action: 'UPDATE_PIN',
        ID_Tiket: nik,
        Pelaku_NIK: nik,
        Pelaku_Nama: namaUser,
        Ringkasan: 'Password / PIN diperbarui.'
      });

      return { NIK: nik, updated: true };
    }
  }
  throw new Error('Pengguna dengan NIK ' + nik + ' tidak ditemukan.');
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

