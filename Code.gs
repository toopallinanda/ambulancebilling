const ID = '1EFmRYk7dq7t3tWWQyPgw9n0gMot7Iar9_W4JBhX2pNg';
const COLS = ["serial","date","customer","phone","institution","caseNo","service","vehicle","driver","actingDriver","technicianName","technicianAmount","actDriverAmount","pickup","drop","distance","basic","waitingCharges","freezerOption","freezer","medicalSale","other","total","advance","balance","received","due","status","petrolExpense","otherExpense","referenceAmount","referenceName","referenceContact","billEnteredBy","billClosedBy"];
const MON_ = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];

const ss_ = () => SpreadsheetApp.openById(ID);
const nowIst_ = (pat) => Utilities.formatDate(new Date(), 'Asia/Kolkata', pat || 'yyyy-MM-dd HH:mm:ss');
const fmt_ = x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Kolkata', 'yyyy-MM-dd') : x;
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const row_ = (h, r) => { const o = {}; h.forEach((k, i) => o[k] = fmt_(r[i])); return o; };
const safeCell_ = x => String(x == null ? '' : x).replace(/^([=+\-@])/, "'$1");

function parsePostBody_(e) {
  if (e && e.parameter && e.parameter.postData) {
    return JSON.parse(e.parameter.postData);
  }
  if (e && e.postData && e.postData.contents) {
    return JSON.parse(e.postData.contents);
  }
  return {};
}

function saveImageToDrive(base64Data, fileName, subFolderName) {
  if (!base64Data) return '';
  if (String(base64Data).indexOf('http') === 0) return String(base64Data);

  const rootName = 'SVIMS_Ambulance_Photos';
  const rootIter = DriveApp.getFoldersByName(rootName);
  const rootFolder = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(rootName);

  const dateFolderName = nowIst_('yyyy-MM-dd');
  const dateIter = rootFolder.getFoldersByName(dateFolderName);
  const dateFolder = dateIter.hasNext() ? dateIter.next() : rootFolder.createFolder(dateFolderName);

  let targetFolder = dateFolder;
  if (subFolderName) {
    const cleanSub = String(subFolderName).replace(/[\\/:*?"<>|]/g, '_');
    const subIter = dateFolder.getFoldersByName(cleanSub);
    targetFolder = subIter.hasNext() ? subIter.next() : dateFolder.createFolder(cleanSub);
  }

  const cleanBase64 = String(base64Data).replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');
  const decoded = Utilities.base64Decode(cleanBase64);
  const safeName = String(fileName || ('photo_' + Date.now())).replace(/[\\/:*?"<>|]/g, '_');
  const blob = Utilities.newBlob(decoded, 'image/jpeg', safeName + '.jpg');

  const file = targetFolder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return 'https://lh3.googleusercontent.com/d/' + file.getId();
}

function processPhotosInPayload_(obj, defaultFolder, prefix) {
  if (!obj || typeof obj !== 'object') return obj;
  const folder = obj.imageCategory || defaultFolder || 'General';
  const baseTag = prefix || obj.vehicle || obj.voucher || obj.id || 'svims';

  if (typeof obj.photo === 'string' && obj.photo.indexOf('data:image') === 0) {
    const saved = saveImageToDrive(obj.photo, baseTag + '_' + nowIst_('HHmmss'), folder);
    obj.photo = saved;
    obj.photoUrl = saved;
  }
  if (typeof obj.photoUrl === 'string' && obj.photoUrl.indexOf('data:image') === 0) {
    obj.photoUrl = saveImageToDrive(obj.photoUrl, baseTag + '_' + nowIst_('HHmmss'), folder);
    if (!obj.photo) obj.photo = obj.photoUrl;
  }
  if (Array.isArray(obj.photos)) {
    obj.photos = obj.photos.map((p, idx) => {
      if (typeof p === 'string' && p.indexOf('data:image') === 0) {
        return saveImageToDrive(p, baseTag + '_' + (idx + 1) + '_' + nowIst_('HHmmss'), folder);
      }
      if (p && typeof p === 'object' && typeof p.dataUrl === 'string' && p.dataUrl.indexOf('data:image') === 0) {
        const url = saveImageToDrive(p.dataUrl, baseTag + '_' + (p.label || (idx + 1)) + '_' + nowIst_('HHmmss'), folder);
        return Object.assign({}, p, { dataUrl: url, url: url });
      }
      return p;
    });
  }
  return obj;
}

function getSheetRowsAsObjects_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const vals = sheet.getDataRange().getValues();
  const headers = vals.shift();
  return vals
    .filter(r => r.some(cell => cell !== ''))
    .map(r => row_(headers, r));
}

function upsertGenericRecord_(ss, sheetName, headers, keyField, record) {
  const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    const existingHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    if (existingHeaders.length < headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }

  const keyVal = String(record[keyField] || '');
  const data = sh.getDataRange().getValues();
  let targetRow = -1;
  if (keyVal) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === keyVal) {
        targetRow = i + 1;
        break;
      }
    }
  }
  if (targetRow < 0) targetRow = sh.getLastRow() + 1;

  const rowVals = headers.map(h => {
    const v = record[h];
    if (v == null) return '';
    if (typeof v === 'object') return JSON.stringify(v);
    return v;
  });

  sh.getRange(targetRow, 1, 1, headers.length).setValues([rowVals]);
  return targetRow;
}

function doGet(e) {
  const p = (e && e.parameter) || {}, ss = ss_(), sh = ss.getSheets()[0];

  if (p.action === 'archive' || p.action === 'reset') {
    const lk = LockService.getScriptLock();
    lk.waitLock(30000);
    try {
      if (p.action === 'archive') {
        const stamp = nowIst_('yyyyMMdd_HHmm'), name = 'Archive_' + stamp, rows = Math.max(0, sh.getLastRow() - 1);
        sh.copyTo(ss).setName(name);
        const es0 = ss.getSheetByName('Expenses');
        let er = 0;
        if (es0) {
          er = Math.max(0, es0.getLastRow() - 1);
          es0.copyTo(ss).setName('ArchiveExp_' + stamp);
        }
        return json_({ ok: true, name: name, rows: rows, expRows: er });
      }
      const name = String(p.name || ''), ar = ss.getSheetByName(name);
      if (!ar || name.indexOf('Archive_') !== 0) return json_({ ok: false, error: 'archive tab not found' });
      if (ar.getLastRow() !== sh.getLastRow()) return json_({ ok: false, error: 'archive does not match current data' });
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getMaxColumns()).clearContent();
      const es1 = ss.getSheetByName('Expenses');
      if (es1 && es1.getLastRow() > 1) es1.getRange(2, 1, es1.getLastRow() - 1, es1.getMaxColumns()).clearContent();
      return json_({ ok: true });
    } finally {
      lk.releaseLock();
    }
  }

  if (p.action === 'reserve') {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const d = p.date || nowIst_('yyyy-MM-dd'), pre = 'SVIMS/' + MON_[+d.slice(5, 7) - 1] + '/', rows = sh.getDataRange().getValues();
      let m = 0;
      for (let i = 1; i < rows.length; i++) {
        const q = String(rows[i][0]);
        if (q.indexOf(pre) === 0) m = Math.max(m, parseInt(q.slice(pre.length)) || 0);
      }
      const serial = pre + String(m + 1).padStart(2, '0'), r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, 3).setNumberFormat('@');
      sh.getRange(r, 1).setValue(serial);
      sh.getRange(r, 2).setValue(d);
      sh.getRange(r, 28).setValue('Reserved');
      return json_({ result: 'success', serial });
    } finally {
      lock.releaseLock();
    }
  }

  const v = sh.getDataRange().getValues(), h = v.shift();
  if (p.action === 'has') {
    const i = v.findIndex(r => String(r[0]) === String(p.serial));
    return json_({ found: i >= 0 && String(v[i][27]) !== 'Reserved' });
  }
  if (p.action === 'phone') {
    const ph = String(p.phone);
    return json_({ result: 'success', trips: v.filter(r => String(r[3]) === ph && String(r[27]) !== 'Reserved').slice(-30).map(r => row_(h, r)) });
  }
  if (p.action === 'audit') {
    const as = ss.getSheetByName('Audit');
    let a = [];
    if (as && as.getLastRow() > 1) {
      const n = Math.min(300, as.getLastRow() - 1);
      a = as.getRange(as.getLastRow() - n + 1, 1, n, 5).getValues().reverse().map(r => ({ at: r[0], by: r[1], action: r[2], ref: r[3], detail: r[4] }));
    }
    return json_({ result: 'success', audit: a });
  }

  const since = p.since || '', until = p.until || '', inR = d => (!since || d >= since) && (!until || d <= until);
  const trips = v.filter(r => r[0] !== '' && String(r[27]) !== 'Reserved').map(r => row_(h, r))
    .filter(o => { const st = String(o.status); return inR(String(o.date)) || (st !== 'Paid' && st !== 'Cancelled'); });

  let config = null;
  const cs = ss.getSheetByName('Config');
  try { if (cs) config = JSON.parse(cs.getRange('A1').getValue()); } catch (x) {}

  let expenses = [];
  const es = ss.getSheetByName('Expenses');
  if (es && es.getLastRow() > 1) {
    expenses = es.getRange(2, 1, es.getLastRow() - 1, Math.max(11, es.getLastColumn())).getValues()
      .map(r => ({
        voucher: r[0],
        date: fmt_(r[1]),
        category: r[2],
        amount: r[3],
        note: r[4],
        trip: r[5],
        by: r[6],
        vehicle: r[7],
        odo: r[8],
        litres: r[9],
        full: r[10],
        photoUrl: r[11] || '',
        paymentMode: r[12] || '',
        verifiedBy: r[13] || '',
        verifiedAt: r[14] || ''
      }))
      .filter(x => inR(String(x.date)));
  }

  const v2Data = {
    shifts: getSheetRowsAsObjects_(ss.getSheetByName('Shift_Logs')),
    inspections: getSheetRowsAsObjects_(ss.getSheetByName('Inspections_9AM')),
    washes: getSheetRowsAsObjects_(ss.getSheetByName('Water_Wash')),
    swaps: getSheetRowsAsObjects_(ss.getSheetByName('Vehicle_Swaps')),
    tasks: getSheetRowsAsObjects_(ss.getSheetByName('Tasks')),
    verifications: getSheetRowsAsObjects_(ss.getSheetByName('Photo_Verifications')),
    hrStaff: getSheetRowsAsObjects_(ss.getSheetByName('HR_Staff'))
  };

  return json_({ result: 'success', trips, config, expenses, v2Data });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const t = parsePostBody_(e), ss = ss_();

    if (t.__config) {
      const cs = ss.getSheetByName('Config') || ss.insertSheet('Config');
      cs.getRange('A1').setNumberFormat('@').setValue(JSON.stringify(t.__config));
    } else if (t.__batch) {
      const sh = ss.getSheets()[0], rows = sh.getDataRange().getValues(), idx = {};
      for (let i = 1; i < rows.length; i++) idx[String(rows[i][0])] = i + 1;
      const add = [];
      t.__batch.forEach(o => {
        const vals = COLS.map(c => o[c] == null ? '' : o[c]);
        if (idx[o.serial]) sh.getRange(idx[o.serial], 1, 1, COLS.length).setValues([vals]);
        else add.push(vals);
      });
      if (add.length) {
        const r = sh.getLastRow() + 1;
        [1, 2, 4, 6].forEach(c => sh.getRange(r, c, add.length, 1).setNumberFormat('@'));
        sh.getRange(r, 1, add.length, COLS.length).setValues(add);
      }
    } else if (t.__audit) {
      const as = ss.getSheetByName('Audit') || ss.insertSheet('Audit');
      if (as.getLastRow() === 0) as.appendRow(['at', 'by', 'action', 'ref', 'detail']);
      const a = t.__audit;
      as.appendRow([nowIst_('yyyy-MM-dd HH:mm:ss'), safeCell_(a.by), safeCell_(a.action), safeCell_(a.ref), safeCell_(a.detail)]);
    } else if (t.__expense || t.__expDelete) {
      const es = ss.getSheetByName('Expenses') || ss.insertSheet('Expenses');
      es.getRange(1, 1, 1, 15).setValues([['voucher', 'date', 'category', 'amount', 'note', 'trip', 'by', 'vehicle', 'odo', 'litres', 'full', 'photoUrl', 'paymentMode', 'verifiedBy', 'verifiedAt']]);
      const rows = es.getDataRange().getValues();
      if (t.__expDelete) {
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0]) === String(t.__expDelete)) es.deleteRow(i + 1);
        }
      } else {
        const v = processPhotosInPayload_(Object.assign({}, t.__expense), 'Fuel_Receipts', t.__expense.voucher || t.__expense.vehicle || 'exp');
        let r = -1;
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][0]) === String(v.voucher)) { r = i + 1; break; }
        }
        if (r < 0) r = es.getLastRow() + 1;
        es.getRange(r, 1, 1, 2).setNumberFormat('@');
        es.getRange(r, 1, 1, 15).setValues([[
          v.voucher, v.date, v.category, v.amount, v.note, v.trip, v.by,
          v.vehicle || '', v.odo || '', v.litres || '', v.full || '',
          v.photoUrl || v.photo || '', v.paymentMode || '', v.verifiedBy || '', v.verifiedAt || ''
        ]]);
      }
    } else if (t.__shift) {
      const rec = processPhotosInPayload_(Object.assign({ id: t.__shift.id || ('SHF_' + Date.now()), updatedAt: nowIst_() }, t.__shift), 'Odometer', t.__shift.vehicle || 'shift');
      upsertGenericRecord_(ss, 'Shift_Logs', ['id', 'vehicle', 'driver', 'startAt', 'endAt', 'startOdo', 'endOdo', 'gpsKm', 'status', 'cashCollected', 'upiCollected', 'photos', 'updatedAt'], 'id', rec);
    } else if (t.__inspection) {
      const rec = processPhotosInPayload_(Object.assign({ id: t.__inspection.id || ('INSP_' + Date.now()), updatedAt: nowIst_() }, t.__inspection), '9AM_Inspections', t.__inspection.vehicle || 'insp');
      upsertGenericRecord_(ss, 'Inspections_9AM', ['id', 'date', 'vehicle', 'bodyType', 'role', 'inspector', 'status', 'holdReason', 'photos', 'verifiedBy', 'verifiedAt', 'updatedAt'], 'id', rec);
    } else if (t.__wash) {
      const rec = processPhotosInPayload_(Object.assign({ id: t.__wash.id || ('WASH_' + Date.now()), updatedAt: nowIst_() }, t.__wash), 'Water_Wash', t.__wash.vehicle || 'wash');
      upsertGenericRecord_(ss, 'Water_Wash', ['id', 'date', 'vehicle', 'stage', 'washType', 'beforePhoto', 'afterPhoto', 'startedAt', 'completedAt', 'amount', 'paymentMode', 'by', 'verifiedBy', 'verifiedAt', 'updatedAt'], 'id', rec);
    } else if (t.__swap) {
      const rec = processPhotosInPayload_(Object.assign({ id: t.__swap.id || ('SWAP_' + Date.now()), swappedAt: nowIst_() }, t.__swap), 'Vehicle_Swaps', t.__swap.driver || 'swap');
      upsertGenericRecord_(ss, 'Vehicle_Swaps', ['id', 'swappedAt', 'driver', 'fromVehicle', 'toVehicle', 'fromOdo', 'toOdo', 'reason', 'photos'], 'id', rec);
    } else if (t.__task) {
      const rec = processPhotosInPayload_(Object.assign({ id: t.__task.id || ('TASK_' + Date.now()), updatedAt: nowIst_() }, t.__task), 'Tasks', t.__task.id || 'task');
      upsertGenericRecord_(ss, 'Tasks', ['id', 'createdAt', 'assignedBy', 'assignedToRole', 'assignedTo', 'vehicle', 'category', 'priority', 'dueAt', 'status', 'photoRequired', 'photoUrl', 'startedAt', 'completedAt', 'verifiedBy', 'verifiedAt', 'notes', 'updatedAt'], 'id', rec);
    } else if (t.__photoVerify) {
      const rec = Object.assign({ id: t.__photoVerify.id || ('VER_' + Date.now()), verifiedAt: nowIst_() }, t.__photoVerify);
      upsertGenericRecord_(ss, 'Photo_Verifications', ['id', 'recordType', 'recordId', 'vehicle', 'decision', 'note', 'verifiedBy', 'verifiedRole', 'verifiedAt'], 'id', rec);
    } else if (t.__hrStaff) {
      const rec = Object.assign({ id: t.__hrStaff.id || ('HR_' + Date.now()), updatedAt: nowIst_() }, t.__hrStaff);
      upsertGenericRecord_(ss, 'HR_Staff', ['id', 'name', 'role', 'dlNumber', 'phone', 'status', 'updatedAt'], 'id', rec);
    } else {
      const sh = ss.getSheets()[0], rows = sh.getDataRange().getValues();
      let r = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(t.serial)) { r = i + 1; break; }
      }
      if (r < 0) r = sh.getLastRow() + 1;
      [2, 4, 6].forEach(c => sh.getRange(r, c).setNumberFormat('@'));
      sh.getRange(r, 1, 1, COLS.length).setValues([COLS.map(c => t[c] == null ? '' : t[c])]);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

function setupBackup() {
  ScriptApp.newTrigger('nightlyBackup').timeBased().everyDays(1).atHour(2).create();
}

function nightlyBackup() {
  const d = nowIst_('yyyy-MM-dd');
  DriveApp.getFileById(ID).makeCopy('SVIMS billing backup ' + d);
  const it = DriveApp.searchFiles('title contains "SVIMS billing backup " and trashed=false'), all = [];
  while (it.hasNext()) {
    const f = it.next();
    all.push({ f, n: f.getName() });
  }
  all.sort((a, b) => b.n.localeCompare(a.n)).slice(30).forEach(x => x.f.setTrashed(true));
}
