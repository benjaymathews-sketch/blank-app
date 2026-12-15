const CONFIG = {
  spreadsheetId: '1wc4RyP-dkqzkCIL-tEjq28cM7zG5O0zCaMxRnbPkozI',
  sheetName: 'Entries',
  operationsSheetName: 'Meet Operations',
  adminResetEmail: 'benjaymathews@gmail.com',
  headers: [
    'Entry ID',
    'Submitted At',
    'Full Name',
    'Mobile Number',
    'Email',
    'Organization Type',
    'School / College / Club',
    'Date of Birth',
    'Group',
    'Gender',
    'Individual Events',
    'Relays',
    'Displayed Total (INR)',
    'Photo Link',
    'Bonafide Certificate Link',
    'Age Proof Link',
    'Payment Proof Link',
    'ID Card Link',
    'Age Proof Status',
    'Age Proof Review',
    'Age Proof Notes',
    'Entry Status'
  ]
};

function doGet(e) {
  const parameters = e && e.parameter ? e.parameter : {};
  if (parameters.action === 'readResult') {
    return readQueuedResponse_(parameters);
  }
  if (parameters.action === 'publicConfig') {
    const config = readPublicConfig_();
    if (parameters.callback) {
      return jsonpOutput_(parameters.callback, config);
    }
    return jsonOutput_(config);
  }
  return jsonOutput_({ ok: true, message: 'KESPA entry endpoint is ready.' });
}

function doPost(e) {
  let body = null;
  try {
    body = parseRequest_(e);
    if (body.requestId) {
      requestId_(body.requestId);
    }
    if (body.action === 'requestAdminPasswordReset') {
      const requestId = requestId_(body.requestId);
      cacheApiResponse_(requestId, requestAdminPasswordReset_(), 45);
      return jsonOutput_({ ok: true, requestId: requestId });
    }
    if (body.action === 'completeAdminPasswordReset') {
      const requestId = requestId_(body.requestId);
      cacheApiResponse_(requestId, completeAdminPasswordReset_(body), 45);
      return jsonOutput_({ ok: true, requestId: requestId });
    }
    if (body.action === 'bulkImport') {
      return importBulkEntries_(body);
    }
    if (body.action === 'entryLookup') {
      return queueEntryLookup_(body);
    }
    if (body.action === 'entryUpdate') {
      return updateEntry_(body);
    }
    if (body.action === 'adminRead') {
      return queueAdminRead_(body);
    }
    if (body.action === 'adminCommand') {
      return handleAdminCommand_(body);
    }
    ensureEntriesOpen_();
    const entry = validateEntry_(body);
    const uploads = validateUploads_(body.files);
    const cardImage = validateCardImage_(body.cardImage);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
      ensureEntriesOpen_();
      assertOrganizationTypeAllowed_(entry.organizationType, activeCompetitionType_());
      const spreadsheetId = CONFIG.spreadsheetId.trim();
      if (!spreadsheetId || spreadsheetId === 'PASTE_GOOGLE_SHEET_ID_HERE' || /^AKfy/.test(spreadsheetId)) {
        throw new Error('Set CONFIG.spreadsheetId to the ID from the Google Sheet URL (/spreadsheets/d/{ID}/edit), not the Apps Script deployment ID.');
      }
      const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
      let sheet = spreadsheet.getSheetByName(CONFIG.sheetName);
      if (!sheet) {
        sheet = spreadsheet.insertSheet(CONFIG.sheetName);
      }
      ensureHeaders_(sheet);

      const entryId = entry.entryId;
      if (entryIdExists_(sheet, entryId)) {
        throw new Error('Duplicate entry ID. Please submit again.');
      }
      const rootFolder = getOrCreateEntryPhotosFolder_();
      const entryFolder = rootFolder.createFolder(safeFolderName_(entry.fullName) + ' - ' + entryId);
      let fileLinks;
      let cardBlob;
      try {
        fileLinks = saveUploads_(entryFolder, uploads);
        cardBlob = Utilities.newBlob(cardImage, 'image/png', 'KESPA-ID-Card-' + entryId + '.png');
        const cardFile = entryFolder.createFile(cardBlob);
        fileLinks.idCard = cardFile.getUrl();
        appendEntryRow_(sheet, {
          'Entry ID': entryId,
          'Submitted At': new Date(),
          'Full Name': safeCell_(entry.fullName),
          'Mobile Number': safeCell_(entry.mobile),
          'Email': safeCell_(entry.email),
          'Organization Type': safeCell_(entry.organizationType),
          'School / College / Club': safeCell_(entry.organizationName),
          'Date of Birth': safeCell_(entry.dateOfBirth),
          'Group': safeCell_(entry.group),
          'Gender': safeCell_(entry.gender),
          'Individual Events': safeCell_(entry.individualEvents.join(', ')),
          'Relays': safeCell_(entry.relays.join(', ')),
          'Displayed Total (INR)': entry.totalFee,
          'Photo Link': fileLinks.photo,
          'Bonafide Certificate Link': fileLinks.bonafide,
          'Age Proof Link': fileLinks.ageProof,
          'Payment Proof Link': fileLinks.paymentProof,
          'ID Card Link': fileLinks.idCard,
          'Age Proof Status': body.ageProofCheck === 'ocr_match' ? 'Client OCR DOB match - pending Admin' : 'Manual review required',
          'Age Proof Review': 'Pending',
          'Age Proof Notes': '',
          'Entry Status': 'Active'
        });
      } catch (saveError) {
        try {
          entryFolder.setTrashed(true);
        } catch (cleanupError) {
          console.error('Could not remove incomplete entry folder: ' + cleanupError);
        }
        throw saveError;
      }

      let emailSent = false;
      if (entry.email) {
        try {
          MailApp.sendEmail({
            to: entry.email,
            subject: 'KESPA entry received - ' + entryId,
            body: [
              'Hello ' + entry.fullName + ',',
              '',
              'Your KESPA entry was received.',
              'Entry ID: ' + entryId,
              'Individual events: ' + (entry.individualEvents.join(', ') || 'None'),
              'Relays: ' + (entry.relays.join(', ') || 'None'),
              'Displayed total: INR ' + entry.totalFee,
              '',
              'Your participant ID card is attached as a PNG image.',
              '',
              'Please keep this email for your records.'
            ].join('\n'),
            name: 'KESPA Entry Desk',
            attachments: [cardBlob.copyBlob()]
          });
          emailSent = true;
        } catch (emailError) {
          console.error('Entry was saved, but confirmation email failed: ' + emailError);
        }
      }

      const result = { ok: true, entryId: entryId, emailSent: emailSent };
      if (body.requestId) {
        const requestId = requestId_(body.requestId);
        cacheApiResponse_(requestId, result, 45);
        return jsonOutput_({ ok: true, requestId: requestId });
      }
      return jsonOutput_(result);
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.error(error);
    if (body && typeof body.requestId === 'string' && /^[a-f0-9]{32,64}$/i.test(body.requestId)) {
      cacheApiResponse_(body.requestId, { ok: false, message: error.message || 'Request failed.' }, 45);
    }
    return jsonOutput_({ ok: false, message: 'The entry could not be saved. Check the submitted details and try again.' });
  }
}

function importBulkEntries_(body) {
  verifyAdminKey_(body.adminKey);
  if (!Array.isArray(body.entries) || !body.entries.length || body.entries.length > 100) {
    throw new Error('Upload between 1 and 100 valid entries at a time.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureEntriesOpen_();
    const competitionType = activeCompetitionType_();
    const entries = body.entries.map(function(value) { return validateBulkEntry_(value, competitionType); });
    const spreadsheetId = CONFIG.spreadsheetId.trim();
    if (!spreadsheetId || spreadsheetId === 'PASTE_GOOGLE_SHEET_ID_HERE' || /^AKfy/.test(spreadsheetId)) {
      throw new Error('Set CONFIG.spreadsheetId to the ID from the Google Sheet URL, not the Apps Script deployment ID.');
    }
    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    let sheet = spreadsheet.getSheetByName(CONFIG.sheetName);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(CONFIG.sheetName);
    }
    ensureHeaders_(sheet);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const rows = entries.map(function(entry) {
      const entryId = 'KESPA-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();
      const values = {
        'Entry ID': entryId,
        'Submitted At': new Date(),
        'Full Name': safeCell_(entry.fullName),
        'Mobile Number': safeCell_(entry.mobile),
        'Email': safeCell_(entry.email),
        'Organization Type': safeCell_(entry.organizationType),
        'School / College / Club': safeCell_(entry.organizationName),
        'Date of Birth': safeCell_(entry.dateOfBirth),
        'Group': safeCell_(entry.group),
        'Gender': safeCell_(entry.gender),
        'Individual Events': safeCell_(entry.individualEvents.join(', ')),
        'Relays': safeCell_(entry.relays.join(', ')),
        'Displayed Total (INR)': entry.totalFee,
        'Photo Link': '',
        'Bonafide Certificate Link': '',
        'Age Proof Link': '',
        'Payment Proof Link': '',
        'ID Card Link': '',
        'Age Proof Status': 'Not submitted - bulk entry',
        'Age Proof Review': 'Pending',
        'Age Proof Notes': '',
        'Entry Status': 'Active'
      };
      return headers.map(function(header) {
        return Object.prototype.hasOwnProperty.call(values, header) ? values[header] : '';
      });
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
    const result = { ok: true, count: entries.length };
    if (body.requestId) {
      const requestId = requestId_(body.requestId);
      cacheApiResponse_(requestId, result, 45);
      return jsonOutput_({ ok: true, requestId: requestId });
    }
    return jsonOutput_(result);
  } finally {
    lock.releaseLock();
  }
}

function queueEntryLookup_(body) {
  const requestId = requestId_(body.requestId);
  const entryId = textField_(body.entryId, 'Entry ID', 18, true);
  const mobile = textField_(body.mobile, 'Mobile number', 25, true);
  const sheet = entriesSheet_();
  const match = findEntry_(sheet, entryId);
  if (!match || String(match.record['Mobile Number']).replace(/\D/g, '') !== mobile.replace(/\D/g, '')) {
    throw new Error('Entry ID and mobile number did not match.');
  }
  const entry = match.record;
  const photoFileId = driveFileId_(entry['Photo Link']);
  if (photoFileId) {
    const photoFile = DriveApp.getFileById(photoFileId);
    const photoBlob = photoFile.getBlob();
    entry.photoMimeType = photoBlob.getContentType();
    entry.photoData = Utilities.base64Encode(photoBlob.getBytes());
  }
  cacheApiResponse_(requestId, { ok: true, entry: entry }, 45);
  return jsonOutput_({ ok: true, requestId: requestId });
}

function queueAdminRead_(body) {
  verifyAdminKey_(body.adminKey);
  const requestId = requestId_(body.requestId);
  const sheet = entriesSheet_();
  const entries = sheetRecords_(sheet);
  const operations = readOperations_();
  cacheApiResponse_(requestId, {
    ok: true,
    entries: entries,
    operations: operations
  }, 60);
  return jsonOutput_({ ok: true, requestId: requestId });
}

function readQueuedResponse_(parameters) {
  const callback = String(parameters.callback || '');
  if (!/^[A-Za-z_$][A-Za-z0-9_$]{0,80}$/.test(callback)) {
    return ContentService.createTextOutput('/* Invalid callback */')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  if (typeof parameters.requestId !== 'string' || !/^[a-f0-9]{32,64}$/i.test(parameters.requestId)) {
    return jsonpOutput_(callback, { ok: false, message: 'Invalid request token.' });
  }
  const requestId = parameters.requestId;
  const cache = CacheService.getScriptCache();
  const count = Number(cache.get('api-response:' + requestId + ':count') || 0);
  let serialized = '';
  for (let index = 0; index < count; index += 1) {
    const chunk = cache.get('api-response:' + requestId + ':' + index);
    if (chunk === null) {
      serialized = '';
      break;
    }
    serialized += chunk;
  }
  for (let index = 0; index < count; index += 1) {
    cache.remove('api-response:' + requestId + ':' + index);
  }
  cache.remove('api-response:' + requestId + ':count');
  const response = serialized ? JSON.parse(serialized) : { ok: false, message: 'Request expired. Please retry.' };
  return jsonpOutput_(callback, response);
}

function jsonpOutput_(callback, value) {
  if (typeof callback !== 'string' || !/^[A-Za-z_$][A-Za-z0-9_$]{0,80}$/.test(callback)) {
    return ContentService.createTextOutput('/* Invalid callback */')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(callback + '(' + JSON.stringify(value) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function cacheApiResponse_(requestId, response, seconds) {
  const cache = CacheService.getScriptCache();
  const serialized = JSON.stringify(response);
  const chunkSize = 20000;
  const count = Math.ceil(serialized.length / chunkSize);
  for (let index = 0; index < count; index += 1) {
    cache.put('api-response:' + requestId + ':' + index, serialized.slice(index * chunkSize, (index + 1) * chunkSize), seconds);
  }
  cache.put('api-response:' + requestId + ':count', String(count), seconds);
}

function requestId_(value) {
  if (typeof value !== 'string' || !/^[a-f0-9]{32,64}$/i.test(value)) {
    throw new Error('Invalid request token.');
  }
  return value;
}

function driveFileId_(url) {
  const match = String(url || '').match(/\/d\/([A-Za-z0-9_-]+)/) ||
    String(url || '').match(/[?&]id=([A-Za-z0-9_-]+)/);
  return match ? match[1] : '';
}

function verifyAdminKey_(value) {
  if (typeof value !== 'string' || !value) {
    throw new Error('Admin access is not authorized. Configure and use the private Admin key.');
  }
  const properties=PropertiesService.getScriptProperties();
  const storedCredential=properties.getProperty('adminCredential');
  if(storedCredential){
    const credential=JSON.parse(storedCredential);
    if(!credential||typeof credential.salt!=='string'||typeof credential.hash!=='string'){
      throw new Error('The saved Admin credential is invalid. Ask the Apps Script owner to reset it.');
    }
    if(!constantTimeEquals_(sha256Hex_(credential.salt+value),credential.hash)){
      throw new Error('Admin access is not authorized. Check the Admin password and try again.');
    }
    return;
  }
  const bootstrapKey=properties.getProperty('bulkAdminKey');
  if(!bootstrapKey){
    throw new Error('Admin password is not initialized. Add the bulkAdminKey Script Property in Apps Script Project Settings.');
  }
  if(!constantTimeEquals_(sha256Hex_('bootstrap:'+value),sha256Hex_('bootstrap:'+bootstrapKey))){
    throw new Error('Admin access is not authorized. Check the Admin password and try again.');
  }
  const salt=Utilities.getUuid()+Utilities.getUuid();
  properties.setProperty('adminCredential',JSON.stringify({salt:salt,hash:sha256Hex_(salt+bootstrapKey)}));
  properties.deleteProperty('bulkAdminKey');
}

function sha256Hex_(value) {
  return Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  ).map(function(byte) {
    return ('0' + ((byte + 256) % 256).toString(16)).slice(-2);
  }).join('');
}

function constantTimeEquals_(left, right) {
  if(typeof left!=='string'||typeof right!=='string')return false;
  let difference=left.length^right.length;
  const length=Math.max(left.length,right.length);
  for(let index=0;index<length;index++){
    difference|=(left.charCodeAt(index)||0)^(right.charCodeAt(index)||0);
  }
  return difference===0;
}

function entriesSheet_() {
  const spreadsheetId = CONFIG.spreadsheetId.trim();
  if (!spreadsheetId || spreadsheetId === 'PASTE_GOOGLE_SHEET_ID_HERE' || /^AKfy/.test(spreadsheetId)) {
    throw new Error('Set CONFIG.spreadsheetId to the ID from the Google Sheet URL (/spreadsheets/d/{ID}/edit), not the Apps Script deployment ID.');
  }
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  let sheet = spreadsheet.getSheetByName(CONFIG.sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(CONFIG.sheetName);
  }
  ensureHeaders_(sheet);
  return sheet;
}

function findEntry_(sheet, entryId) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idColumn = headers.indexOf('Entry ID') + 1;
  if (!idColumn) {
    throw new Error('Entries sheet is missing the Entry ID header.');
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return null;
  }
  const matches = sheet.getRange(2, idColumn, lastRow - 1, 1).getValues();
  const matchIndex = matches.findIndex(function(row) { return String(row[0]) === entryId; });
  if (matchIndex < 0) {
    return null;
  }
  const rowNumber = matchIndex + 2;
  const values = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
  return {
    rowNumber: rowNumber,
    headers: headers,
    values: values,
    record: recordFromRow_(headers, values)
  };
}

function recordFromRow_(headers, values) {
  const record = {};
  headers.forEach(function(header, index) {
    const value = values[index];
    record[header] = value instanceof Date ? value.toISOString() : value;
  });
  return record;
}

function sheetRecords_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < 2 || lastColumn < 1) {
    return [];
  }
  const values = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  const headers = values.shift();
  return values.map(function(row) { return recordFromRow_(headers, row); });
}

function updateEntry_(body) {
  const requestId = requestId_(body.requestId);
  const entryId = textField_(body.entryId, 'Entry ID', 18, true);
  const loginMobile = textField_(body.loginMobile, 'Mobile number', 25, true);
  const entry = validateEntry_(body);
  const uploads = validateOptionalUploads_(body.files);
  const cardImage = body.cardImage ? validateCardImage_(body.cardImage) : null;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureEntriesOpen_();
    assertOrganizationTypeAllowed_(entry.organizationType, activeCompetitionType_());
    const sheet = entriesSheet_();
    const match = findEntry_(sheet, entryId);
    if (!match || String(match.record['Mobile Number']).replace(/\D/g, '') !== loginMobile.replace(/\D/g, '')) {
      throw new Error('Entry ID and mobile number did not match.');
    }
    const rootFolder = getOrCreateEntryPhotosFolder_();
    const folderName = safeFolderName_(entry.fullName) + ' - ' + entryId;
    const folders = rootFolder.getFoldersByName(folderName);
    const folder = folders.hasNext() ? folders.next() : rootFolder.createFolder(folderName);
    const uploadedLinks = saveUploads_(folder, uploads);
    const valuesByHeader = {
      'Full Name': safeCell_(entry.fullName),
      'Mobile Number': safeCell_(entry.mobile),
      'Email': safeCell_(entry.email),
      'Organization Type': safeCell_(entry.organizationType),
      'School / College / Club': safeCell_(entry.organizationName),
      'Date of Birth': safeCell_(entry.dateOfBirth),
      'Group': safeCell_(entry.group),
      'Gender': safeCell_(entry.gender),
      'Individual Events': safeCell_(entry.individualEvents.join(', ')),
      'Relays': safeCell_(entry.relays.join(', ')),
      'Displayed Total (INR)': entry.totalFee
    };
    const uploadColumns = {
      photo: 'Photo Link',
      bonafide: 'Bonafide Certificate Link',
      ageProof: 'Age Proof Link',
      paymentProof: 'Payment Proof Link'
    };
    Object.keys(uploadedLinks).forEach(function(key) {
      valuesByHeader[uploadColumns[key]] = uploadedLinks[key];
    });
    let cardBlob = null;
    if (cardImage) {
      cardBlob = Utilities.newBlob(cardImage, 'image/png', 'KESPA-ID-Card-' + entryId + '.png');
      const cardFile = folder.createFile(cardBlob);
      valuesByHeader['ID Card Link'] = cardFile.getUrl();
    }
    const changedDob = String(match.record['Date of Birth'] || '').slice(0, 10) !== entry.dateOfBirth;
    if (Object.prototype.hasOwnProperty.call(uploadedLinks, 'ageProof') || changedDob) {
      valuesByHeader['Age Proof Status'] = Object.prototype.hasOwnProperty.call(uploadedLinks, 'ageProof') && body.ageProofCheck === 'ocr_match' ?
        'Client OCR DOB match - pending Admin' : 'Manual review required';
      valuesByHeader['Age Proof Review'] = 'Pending';
      valuesByHeader['Age Proof Notes'] = '';
    }
    const updatedValues = match.values.slice();
    match.headers.forEach(function(header, index) {
      if (Object.prototype.hasOwnProperty.call(valuesByHeader, header)) {
        updatedValues[index] = valuesByHeader[header];
      }
    });
    sheet.getRange(match.rowNumber, 1, 1, updatedValues.length).setValues([updatedValues]);
    let emailSent = false;
    if (entry.email) {
      try {
        MailApp.sendEmail({
          to: entry.email,
          subject: 'KESPA entry updated - ' + entryId,
          body: 'Your KESPA entry details were updated.\nEntry ID: ' + entryId +
            (cardBlob ? '\nThe updated ID card is attached.' : ''),
          name: 'KESPA Entry Desk',
          attachments: cardBlob ? [cardBlob.copyBlob()] : []
        });
        emailSent = true;
      } catch (emailError) {
        console.error('Entry was updated, but the ID card email failed: ' + emailError);
      }
    }
    cacheApiResponse_(requestId, { ok: true, entryId: entryId, emailSent: emailSent }, 45);
    return jsonOutput_({ ok: true, requestId: requestId });
  } finally {
    lock.releaseLock();
  }
}

function validateOptionalUploads_(value) {
  if (value === undefined || value === null) {
    return [];
  }
  if (typeof value !== 'object' || Array.isArray(value)) {
    throw new Error('Invalid replacement files.');
  }
  const specs = {
    photo: 'Photo',
    bonafide: 'Bonafide Certificate',
    ageProof: 'Age Proof',
    paymentProof: 'Payment Proof'
  };
  const keys = Object.keys(value);
  if (keys.some(function(key) { return !Object.prototype.hasOwnProperty.call(specs, key); })) {
    throw new Error('Unexpected replacement file.');
  }
  return keys.map(function(key) {
    const upload = value[key];
    const mimeType = upload && upload.mimeType;
    const extension = imageExtension_(mimeType);
    const bytes = decodeBase64Data_(upload, specs[key], 500 * 1024);
    if (!hasValidImageSignature_(mimeType, bytes)) {
      throw new Error(specs[key] + ' content does not match its image format.');
    }
    return { key: key, label: specs[key], mimeType: mimeType, extension: extension, bytes: bytes };
  });
}

function handleAdminCommand_(body) {
  verifyAdminKey_(body.adminKey);
  const requestId = requestId_(body.requestId);
  const command = body.command;
  let response = { ok: true };
  if (command === 'reviewAgeProof') {
    reviewAgeProof_(body);
  } else if (command === 'updateEntryStatus') {
    updateEntryStatus_(body);
  } else if (command === 'saveOperation') {
    saveOperation_(body);
  } else if (command === 'uploadMeetAsset') {
    response = uploadMeetAsset_(body);
  } else if (command === 'changeAdminKey') {
    response = changeAdminKey_(body);
  } else {
    throw new Error('Unknown Admin command.');
  }
  cacheApiResponse_(requestId, response, 45);
  return jsonOutput_({ ok: true, requestId: requestId });
}

function changeAdminKey_(body) {
  const newKey=textField_(body.newAdminKey,'New Admin password',128,true);
  const confirmation=textField_(body.confirmAdminKey,'Password confirmation',128,true);
  if(newKey.length<16){
    throw new Error('Choose a new Admin password with at least 16 characters.');
  }
  if(newKey!==confirmation){
    throw new Error('The new Admin password and confirmation do not match.');
  }
  if(newKey===String(body.adminKey||'').trim()){
    throw new Error('Choose a password different from the current one.');
  }
  const lock=LockService.getScriptLock();
  lock.waitLock(10000);
  try{
    const salt=Utilities.getUuid()+Utilities.getUuid();
    PropertiesService.getScriptProperties().setProperty('adminCredential',JSON.stringify({
      salt:salt,
      hash:sha256Hex_(salt+newKey)
    }));
  }finally{
    lock.releaseLock();
  }
  return {ok:true};
}

function requestAdminPasswordReset_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const lastSentAt = Number(properties.getProperty('adminResetLastSentAt') || 0);
    const now = Date.now();
    if (now - lastSentAt >= 15 * 60 * 1000) {
      const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
      properties.setProperty('adminResetToken', JSON.stringify({
        hash: sha256Hex_(token),
        expiresAt: now + 30 * 60 * 1000
      }));
      properties.setProperty('adminResetLastSentAt', String(now));
      try {
        MailApp.sendEmail({
          to: CONFIG.adminResetEmail,
          subject: 'KESPA Admin password reset code',
          body: [
            'A password reset was requested for the KESPA Admin account.',
            '',
            'Your one-time reset code is:',
            token,
            '',
            'Enter this code in the Admin panel to choose a new password.',
            'The code expires in 30 minutes. If you did not request this, ignore this email.'
          ].join('\n'),
          name: 'KESPA Admin'
        });
      } catch (emailError) {
        properties.deleteProperty('adminResetToken');
        console.error('Admin password reset email failed: ' + emailError);
      }
    }
  } finally {
    lock.releaseLock();
  }
  return {
    ok: true,
    message: 'If the configured Admin email is correct, a reset code will arrive shortly. Check your inbox and spam folder.'
  };
}

function completeAdminPasswordReset_(body) {
  const token = textField_(body.resetCode, 'Reset code', 128, true).toLowerCase();
  const newKey = textField_(body.newAdminKey, 'New Admin password', 128, true);
  const confirmation = textField_(body.confirmAdminKey, 'Password confirmation', 128, true);
  if (!/^[a-f0-9]{64}$/.test(token)) {
    throw new Error('The reset code is invalid or expired. Request a new code.');
  }
  if (newKey.length < 16) {
    throw new Error('Choose a new Admin password with at least 16 characters.');
  }
  if (newKey !== confirmation) {
    throw new Error('The new Admin password and confirmation do not match.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const savedToken = properties.getProperty('adminResetToken');
    let credential;
    try {
      credential = savedToken ? JSON.parse(savedToken) : null;
    } catch (parseError) {
      throw new Error('The reset code is invalid or expired. Request a new code.');
    }
    if (!credential || typeof credential.hash !== 'string' ||
        typeof credential.expiresAt !== 'number' || credential.expiresAt < Date.now() ||
        !constantTimeEquals_(sha256Hex_(token), credential.hash)) {
      throw new Error('The reset code is invalid or expired. Request a new code.');
    }
    const salt = Utilities.getUuid() + Utilities.getUuid();
    properties.setProperty('adminCredential', JSON.stringify({
      salt: salt,
      hash: sha256Hex_(salt + newKey)
    }));
    properties.deleteProperty('bulkAdminKey');
    properties.deleteProperty('adminResetToken');
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: 'Admin password reset. Sign in with your new password.' };
}

function uploadMeetAsset_(body) {
  const assetType = textField_(body.assetType, 'Meet asset type', 30, true);
  if (assetType !== 'logo' && assetType !== 'certificateBackground') {
    throw new Error('Choose a supported meet asset.');
  }
  const mimeType = textField_(body.mimeType, 'Image type', 50, true);
  const extension = imageExtension_(mimeType);
  const bytes = decodeBase64Data_({ data: body.dataBase64 }, 'Meet image', 5 * 1024 * 1024);
  if (!hasValidImageSignature_(mimeType, bytes)) {
    throw new Error('The uploaded image content does not match its image format.');
  }

  const label = assetType === 'logo' ? 'Meet Logo' : 'Certificate Background';
  const file = getOrCreateMeetAssetsFolder_().createFile(
    Utilities.newBlob(bytes, mimeType, label + '-' + Utilities.getUuid() + '.' + extension)
  );
  const fileId = file.getId();
  const url = 'https://drive.google.com/uc?export=view&id=' + encodeURIComponent(fileId);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    saveOperation_({
      type: 'meetAssets',
      key: assetType,
      value: { fileId: fileId, url: url, updatedAt: new Date().toISOString() }
    });
  } catch (error) {
    try {
      file.setTrashed(true);
    } catch (cleanupError) {
      console.error('Could not remove incomplete meet asset: ' + cleanupError);
    }
    throw error;
  }
  return { ok: true, assetType: assetType, fileId: fileId, url: url };
}

function reviewAgeProof_(body) {
  const entryId = textField_(body.entryId, 'Entry ID', 18, true);
  const status = textField_(body.status, 'Review status', 30, true);
  const note = textField_(body.note || '', 'Review note', 500, false);
  if (!['Approved', 'Needs correction', 'Rejected'].includes(status)) {
    throw new Error('Invalid age-proof review status.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = entriesSheet_();
    const match = findEntry_(sheet, entryId);
    if (!match) {
      throw new Error('Entry was not found.');
    }
    if (status === 'Approved' && !match.record['Age Proof Link']) {
      throw new Error('An age-proof document must be uploaded before approval.');
    }
    setRecordValues_(sheet, match, {
      'Age Proof Review': status,
      'Age Proof Status': status === 'Approved' ? 'Admin verified' : status,
      'Age Proof Notes': note
    });
  } finally {
    lock.releaseLock();
  }
}

function updateEntryStatus_(body) {
  const entryId = textField_(body.entryId, 'Entry ID', 18, true);
  const status = textField_(body.status, 'Entry status', 30, true);
  if (!['Active', 'Withdrawn', 'Needs correction'].includes(status)) {
    throw new Error('Invalid entry status.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = entriesSheet_();
    const match = findEntry_(sheet, entryId);
    if (!match) {
      throw new Error('Entry was not found.');
    }
    setRecordValues_(sheet, match, { 'Entry Status': status });
  } finally {
    lock.releaseLock();
  }
}

function setRecordValues_(sheet, match, valuesByHeader) {
  const values = match.values.slice();
  match.headers.forEach(function(header, index) {
    if (Object.prototype.hasOwnProperty.call(valuesByHeader, header)) {
      values[index] = valuesByHeader[header];
    }
  });
  sheet.getRange(match.rowNumber, 1, 1, values.length).setValues([values]);
}

function saveOperation_(body) {
  const type = textField_(body.type, 'Operation type', 40, true);
  const key = textField_(body.key, 'Operation key', 100, true);
  const allowedTypes = ['meetSettings', 'meetAssets', 'paymentSettings', 'feeSettings', 'eventSettings', 'schedule', 'trackSettings', 'entrySettings', 'heatAssignments', 'activeHeat', 'results', 'announcementSettings', 'eventControl', 'awards', 'certificateTemplate'];
  if (allowedTypes.indexOf(type) < 0 || !body.value || typeof body.value !== 'object' || Array.isArray(body.value)) {
    throw new Error('Invalid saved operation.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let resetMeetState = false;
    if (type === 'meetSettings' && key === 'current') {
      const operations = readOperations_();
      const previous = operations.meetSettings && operations.meetSettings.current || {};
      const competitionType = body.value.competitionType || activeCompetitionType_();
      if (competitionType !== 'Club' && competitionType !== 'School/College') {
        throw new Error('Choose a School/College or Club-only competition.');
      }
      assertExistingEntriesMatchCompetition_(competitionType);
      body.value.competitionType = competitionType;
      body.value.meetId = body.value.meetId || previous.meetId || Utilities.getUuid();
      const identityChanged=(previous.competitionType&&previous.competitionType!==competitionType)||
        (previous.meetId&&previous.meetId!==body.value.meetId);
      if(previous.meetId&&identityChanged)assertNoActiveEntriesForNewMeet_();
      resetMeetState=!previous.meetId||identityChanged;
    }
    const sheet = operationsSheet_();
    upsertOperationRow_(sheet, type, key, body.value);
    if(resetMeetState){
      upsertOperationRow_(sheet, 'eventControl', 'current', { status: 'Events Open' });
      upsertOperationRow_(sheet, 'awards', 'current', {});
      upsertOperationRow_(sheet, 'entrySettings', 'current', { status: 'Entry Open' });
      upsertOperationRow_(sheet, 'heatAssignments', 'current', { heats: [], trackCount: 6 });
      upsertOperationRow_(sheet, 'activeHeat', 'current', { heatIndex: 0 });
      upsertOperationRow_(sheet, 'results', 'current', { relayResults: {} });
    }
  } finally {
    lock.releaseLock();
  }
}

function upsertOperationRow_(sheet, type, key, value) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const current = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    const index = current.findIndex(function(row) { return row[0] === type && row[1] === key; });
    if (index >= 0) {
      sheet.getRange(index + 2, 3, 1, 2).setValues([[JSON.stringify(value), new Date()]]);
      return;
    }
  }
  sheet.appendRow([type, key, JSON.stringify(value), new Date()]);
}

function operationsSheet_() {
  const spreadsheet = spreadsheet_();
  let sheet = spreadsheet.getSheetByName(CONFIG.operationsSheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(CONFIG.operationsSheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Type', 'Key', 'Value JSON', 'Updated At']);
  }
  return sheet;
}

function readOperations_() {
  const sheet = operationsSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return {};
  }
  const rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  const operations = {};
  rows.forEach(function(row) {
    const type = String(row[0] || '');
    const key = String(row[1] || '');
    if (!operations[type]) {
      operations[type] = {};
    }
    operations[type][key] = JSON.parse(String(row[2] || '{}'));
  });
  return operations;
}

function readPublicConfig_() {
  const operations = readOperations_();
  return {
    ok: true,
    meetSettings: operations.meetSettings && operations.meetSettings.current || {},
    meetAssets: operations.meetAssets || {},
    paymentSettings: operations.paymentSettings && operations.paymentSettings.current || {},
    feeSettings: operations.feeSettings && operations.feeSettings.current || {},
    eventSettings: operations.eventSettings && operations.eventSettings.current || {},
    activeHeat: operations.activeHeat && operations.activeHeat.current || {},
    trackSettings: operations.trackSettings && operations.trackSettings.current || {},
    entrySettings: operations.entrySettings && operations.entrySettings.current || {},
    heatAssignments: operations.heatAssignments && operations.heatAssignments.current || {},
    results: operations.results && operations.results.current || {},
    announcementSettings: operations.announcementSettings && operations.announcementSettings.current || {},
    eventControl: operations.eventControl && operations.eventControl.current || {},
    awards: operations.awards && operations.awards.current || {},
    certificateTemplate: operations.certificateTemplate && operations.certificateTemplate.current || {},
    schedule: operations.schedule || {}
  };
}

function activeCompetitionType_() {
  const operations = readOperations_();
  const settings = operations.meetSettings && operations.meetSettings.current || {};
  return settings.competitionType === 'Club' ? 'Club' : 'School/College';
}

function assertOrganizationTypeAllowed_(organizationType, competitionType) {
  const allowed = competitionType === 'Club' ? ['Club'] : ['School', 'College'];
  if (allowed.indexOf(organizationType) < 0) {
    throw new Error(competitionType === 'Club' ?
      'This is a Club-only competition. Submit entries under Club.' :
      'This is a School/College competition. Club entries are not accepted.');
  }
}

function assertExistingEntriesMatchCompetition_(competitionType) {
  const allowed = competitionType === 'Club' ? ['Club'] : ['School', 'College'];
  const records = sheetRecords_(entriesSheet_());
  const incompatible = records.find(function(entry) {
    return String(entry['Entry Status'] || 'Active') !== 'Withdrawn' &&
      allowed.indexOf(String(entry['Organization Type'] || 'School')) < 0;
  });
  if (incompatible) {
    throw new Error('Cannot change competition type while active entries from another organization type remain.');
  }
}

function assertNoActiveEntriesForNewMeet_() {
  const records = sheetRecords_(entriesSheet_());
  if (records.some(function(entry) { return String(entry['Entry Status'] || 'Active') !== 'Withdrawn'; })) {
    throw new Error('Withdraw the previous competition entries before starting a new meet period.');
  }
}

function ensureEntriesOpen_() {
  const operations = readOperations_();
  const settings = operations.entrySettings && operations.entrySettings.current || {};
  if (settings.status === 'Entry Closed') {
    throw new Error('Entries are closed. Contact the meet administrator.');
  }
}

function spreadsheet_() {
  const spreadsheetId = CONFIG.spreadsheetId.trim();
  if (!spreadsheetId || spreadsheetId === 'PASTE_GOOGLE_SHEET_ID_HERE' || /^AKfy/.test(spreadsheetId)) {
    throw new Error('Set CONFIG.spreadsheetId to the ID from the Google Sheet URL (/spreadsheets/d/{ID}/edit), not the Apps Script deployment ID.');
  }
  return SpreadsheetApp.openById(spreadsheetId);
}

function validateBulkEntry_(value, competitionType) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new Error('Each bulk entry must be an object.');
  }
  const entry = {
    fullName: textField_(value.fullName, 'Full name', 100, true),
    mobile: textField_(value.mobile, 'Mobile number', 25, true),
    email: textField_(value.email, 'Email', 254, false),
    organizationType: textField_(value.organizationType, 'Organization type', 20, true),
    organizationName: textField_(value.organizationName, 'School / college / club', 150, true),
    dateOfBirth: textField_(value.dateOfBirth, 'Date of birth', 10, true),
    gender: textField_(value.gender, 'Gender', 10, true),
    individualEvents: listField_(value.individualEvents, 'Individual events', 5),
    relays: listField_(value.relays, 'Relays', 3),
    totalFee: Number(value.totalFee)
  };
  if (!/^[0-9+().\-\s]{7,25}$/.test(entry.mobile)) {
    throw new Error('Invalid mobile number in bulk entry.');
  }
  if (entry.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(entry.email)) {
    throw new Error('Invalid email address in bulk entry.');
  }
  if (!['School', 'College', 'Club'].includes(entry.organizationType)) {
    throw new Error('Invalid organization type in bulk entry.');
  }
  assertOrganizationTypeAllowed_(entry.organizationType, competitionType || activeCompetitionType_());
  if (!['Boys', 'Girls'].includes(entry.gender)) {
    throw new Error('Invalid gender in bulk entry.');
  }
  entry.group = groupForBulkEntry_(entry.organizationType, entry.dateOfBirth);
  if (!entry.individualEvents.length && !entry.relays.length) {
    throw new Error('Each bulk entry must select at least one event or relay.');
  }
  const groupEvents = eligibleEventsForGroup_(entry.group);
  const groupRelays = eligibleRelaysForGroup_(entry.group);
  if (!groupEvents || entry.individualEvents.some(function(event) { return groupEvents.indexOf(event) === -1; })) {
    throw new Error('Bulk entry contains an individual event that is not eligible for ' + entry.group + '.');
  }
  if (!groupRelays || entry.relays.some(function(relay) { return groupRelays.indexOf(relay) === -1; })) {
    throw new Error('Bulk entry contains a relay that is not eligible for ' + entry.group + '.');
  }
  if (new Set(entry.individualEvents).size !== entry.individualEvents.length ||
      new Set(entry.relays).size !== entry.relays.length) {
    throw new Error('Duplicate events or relays are not allowed in a bulk entry.');
  }
  if (!Number.isFinite(entry.totalFee) || entry.totalFee < 0 || entry.totalFee > 1000000) {
    throw new Error('Invalid displayed total in bulk entry.');
  }
  validateDisplayedFee_(entry);
  return entry;
}

function groupForBulkEntry_(organizationType, dateOfBirth) {
  if (organizationType === 'College') {
    return 'College';
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateOfBirth)) {
    throw new Error('Bulk entry date of birth must use YYYY-MM-DD format.');
  }
  const birthDate = new Date(dateOfBirth + 'T00:00:00Z');
  if (isNaN(birthDate.getTime()) || birthDate.toISOString().slice(0, 10) !== dateOfBirth) {
    throw new Error('Invalid date of birth in bulk entry.');
  }
  const year = birthDate.getUTCFullYear();
  if (year >= 2006 && year <= 2008) return 'Group I';
  if (year >= 2009 && year <= 2011) return 'Group II';
  if (year >= 2012 && year <= 2013) return 'Group III';
  if (year === 2014) return 'Group IV';
  if (year === 2015) return 'Group V';
  if (year === 2016) return 'Group VI';
  if (year === 2017) return 'Group VII';
  return 'Group VIII';
}

const bulkIndividualEvents_ = {
  'Group I': ['25m Freestyle', '50m Freestyle', '100m Freestyle', '200m Freestyle', '400m Freestyle', '25m Backstroke', '50m Backstroke', '100m Backstroke', '25m Breaststroke', '50m Breaststroke', '100m Breaststroke', '50m Butterfly', '100m Butterfly', '200m Individual Medley'],
  'Group II': ['25m Freestyle', '50m Freestyle', '100m Freestyle', '200m Freestyle', '400m Freestyle', '25m Backstroke', '50m Backstroke', '100m Backstroke', '25m Breaststroke', '50m Breaststroke', '100m Breaststroke', '50m Butterfly', '100m Butterfly', '100m Individual Medley'],
  'Group III': ['25m Freestyle', '50m Freestyle', '100m Freestyle', '200m Freestyle', '25m Backstroke', '50m Backstroke', '25m Breaststroke', '50m Breaststroke', '50m Butterfly', '100m Individual Medley'],
  'Group IV': ['25m Freestyle', '50m Freestyle', '100m Freestyle', '25m Backstroke', '50m Backstroke', '25m Breaststroke', '50m Breaststroke', '50m Butterfly'],
  'Group V': ['25m Freestyle', '50m Freestyle', '100m Freestyle', '25m Backstroke', '50m Backstroke', '25m Breaststroke', '50m Breaststroke'],
  'Group VI': ['25m Freestyle', '50m Freestyle', '25m Backstroke', '50m Backstroke', '25m Breaststroke', '50m Breaststroke'],
  'Group VII': ['25m Freestyle', '50m Freestyle', '25m Backstroke', '50m Backstroke', '25m Breaststroke'],
  'Group VIII': ['25m Freestyle', '50m Freestyle', '25m Backstroke', '25m Breaststroke'],
  College: ['25m Freestyle', '50m Freestyle', '100m Freestyle', '200m Freestyle', '400m Freestyle', '25m Backstroke', '50m Backstroke', '100m Backstroke', '25m Breaststroke', '50m Breaststroke', '100m Breaststroke', '50m Butterfly', '100m Butterfly', '200m Individual Medley']
};
const bulkRelayEvents_ = {
  'Group I': ['4x50m Freestyle', '4x50m Medley', '4x50m Mixed'],
  'Group II': ['4x50m Freestyle', '4x50m Medley', '4x50m Mixed'],
  'Group III': ['4x50m Freestyle', '4x50m Medley', '4x50m Mixed'],
  'Group IV': ['4x50m Freestyle', '4x50m Medley', '4x50m Mixed'],
  'Group V': ['4x50m Freestyle', '4x50m Medley', '4x50m Mixed'],
  'Group VI': ['4x25m Freestyle', '4x25m Medley', '4x25m Mixed'],
  'Group VII': ['4x25m Freestyle', '4x25m Medley', '4x25m Mixed'],
  'Group VIII': ['4x25m Freestyle', '4x25m Medley', '4x25m Mixed'],
  College: ['4x50m Freestyle', '4x50m Medley', '4x50m Mixed']
};

function eligibleEventsForGroup_(group) {
  const operations = readOperations_();
  const configured = operations.eventSettings && operations.eventSettings.current;
  const events = configured && configured.elig && configured.elig[group];
  return Array.isArray(events) ? events : bulkIndividualEvents_[group];
}

function eligibleRelaysForGroup_(group) {
  const operations = readOperations_();
  const configured = operations.eventSettings && operations.eventSettings.current;
  const relays = configured && configured.relayElig && configured.relayElig[group];
  return Array.isArray(relays) ? relays : bulkRelayEvents_[group];
}

function validateDisplayedFee_(entry) {
  const operations = readOperations_();
  const configured = operations.feeSettings && operations.feeSettings.current || {};
  const individualFee = configured.individual === undefined ? 100 : Number(configured.individual);
  const relay50Fee = configured.relay50 === undefined ? 400 : Number(configured.relay50);
  const relay25Fee = configured.relay25 === undefined ? 300 : Number(configured.relay25);
  if (![individualFee, relay50Fee, relay25Fee].every(function(fee) { return Number.isFinite(fee) && fee >= 0; })) {
    throw new Error('Admin fee settings are invalid.');
  }
  const expected = entry.individualEvents.length * individualFee + entry.relays.reduce(function(total, relay) {
    return total + (relay.indexOf('4x25m') === 0 ? relay25Fee : relay50Fee);
  }, 0);
  if (Math.abs(entry.totalFee - expected) > 0.01) {
    throw new Error('Displayed total does not match the saved event and relay fees.');
  }
}

function validateUploads_(value) {
  const specs = [
    { key: 'photo', label: 'Photo' },
    { key: 'bonafide', label: 'Bonafide Certificate' },
    { key: 'ageProof', label: 'Age Proof' },
    { key: 'paymentProof', label: 'Payment Proof' }
  ];
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new Error('All four image files are required.');
  }
  const keys = Object.keys(value);
  if (keys.length !== specs.length || specs.some(function(spec) { return !Object.prototype.hasOwnProperty.call(value, spec.key); })) {
    throw new Error('All four image files are required.');
  }

  return specs.map(function(spec) {
    const upload = value[spec.key];
    if (!upload || typeof upload.mimeType !== 'string') {
      throw new Error(spec.label + ' must be a supported image file.');
    }
    const extension = imageExtension_(upload.mimeType);
    const bytes = decodeBase64Data_(upload, spec.label, 500 * 1024);
    if (!hasValidImageSignature_(upload.mimeType, bytes)) {
      throw new Error(spec.label + ' content does not match its image format.');
    }
    return {
      key: spec.key,
      label: spec.label,
      mimeType: upload.mimeType,
      extension: extension,
      bytes: bytes
    };
  });
}

function validateCardImage_(value) {
  return decodePngData_(value, 'Generated ID card', 5 * 1024 * 1024);
}

function decodePngData_(value, label, maxBytes) {
  if (!value || value.mimeType !== 'image/png' || typeof value.data !== 'string' || !value.data) {
    throw new Error(label + ' must be a PNG file.');
  }
  const bytes = decodeBase64Data_(value, label, maxBytes);
  const pngSignature = [137, 80, 78, 71, 13, 10, 26, 10];
  if (bytes.length < pngSignature.length || pngSignature.some(function(byte, index) {
    return (bytes[index] + 256) % 256 !== byte;
  })) {
    throw new Error(label + ' is not a valid PNG image.');
  }
  return bytes;
}

function decodeBase64Data_(value, label, maxBytes) {
  if (!value || typeof value.data !== 'string' || !value.data) {
    throw new Error(label + ' has invalid image data.');
  }
  const maxBase64Length = Math.ceil(maxBytes / 3) * 4;
  if (value.data.length > maxBase64Length || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value.data)) {
    throw new Error(label + ' has invalid image data.');
  }
  const bytes = Utilities.base64Decode(value.data);
  if (!bytes.length || bytes.length > maxBytes) {
    const maxSize = maxBytes <= 500 * 1024 ? '500KB' : '5MB';
    throw new Error(label + ' must be ' + maxSize + ' or smaller.');
  }
  return bytes;
}

function imageExtension_(mimeType) {
  const extensions = {
    'image/png': 'png',
    'image/jpeg': 'jpg',
    'image/gif': 'gif',
    'image/webp': 'webp',
    'image/bmp': 'bmp',
    'image/avif': 'avif',
    'image/tiff': 'tiff',
    'image/heic': 'heic',
    'image/heif': 'heif'
  };
  if (!Object.prototype.hasOwnProperty.call(extensions, mimeType)) {
    throw new Error('Unsupported image type: ' + mimeType);
  }
  return extensions[mimeType];
}

function hasValidImageSignature_(mimeType, bytes) {
  if (mimeType === 'image/png') {
    return bytes.length >= 8 && [137, 80, 78, 71, 13, 10, 26, 10].every(function(byte, index) {
      return (bytes[index] + 256) % 256 === byte;
    });
  }
  if (mimeType === 'image/jpeg') {
    return bytes.length >= 3 && (bytes[0] + 256) % 256 === 255 && (bytes[1] + 256) % 256 === 216 && (bytes[2] + 256) % 256 === 255;
  }
  if (mimeType === 'image/gif') {
    return bytes.length >= 6 && (asciiAt_(bytes, 0, 'GIF87a') || asciiAt_(bytes, 0, 'GIF89a'));
  }
  if (mimeType === 'image/webp') {
    return bytes.length >= 12 && asciiAt_(bytes, 0, 'RIFF') && asciiAt_(bytes, 8, 'WEBP');
  }
  if (mimeType === 'image/bmp') {
    return bytes.length >= 2 && asciiAt_(bytes, 0, 'BM');
  }
  if (mimeType === 'image/avif') {
    return hasFtypBrand_(bytes, ['avif', 'avis']);
  }
  if (mimeType === 'image/heic' || mimeType === 'image/heif') {
    return hasFtypBrand_(bytes, ['heic', 'heix', 'hevc', 'hevx', 'mif1', 'msf1']);
  }
  if (mimeType === 'image/tiff') {
    return bytes.length >= 4 && (asciiAt_(bytes, 0, 'II') && bytes[2] === 42 && bytes[3] === 0 ||
      asciiAt_(bytes, 0, 'MM') && bytes[2] === 0 && bytes[3] === 42);
  }
  return false;
}

function hasFtypBrand_(bytes, brands) {
  if (bytes.length < 12 || !asciiAt_(bytes, 4, 'ftyp')) {
    return false;
  }
  if (brands.some(function(brand) { return asciiAt_(bytes, 8, brand); })) {
    return true;
  }
  for (let offset = 16; offset + 4 <= Math.min(bytes.length, 64); offset += 4) {
    if (brands.some(function(brand) { return asciiAt_(bytes, offset, brand); })) {
      return true;
    }
  }
  return false;
}

function asciiAt_(bytes, offset, text) {
  for (let index = 0; index < text.length; index += 1) {
    if ((bytes[offset + index] + 256) % 256 !== text.charCodeAt(index)) {
      return false;
    }
  }
  return true;
}

function getOrCreateEntryPhotosFolder_() {
  const root = DriveApp.getRootFolder();
  const matches = root.getFoldersByName('entry photos');
  return matches.hasNext() ? matches.next() : root.createFolder('entry photos');
}

function getOrCreateMeetAssetsFolder_() {
  const root = DriveApp.getRootFolder();
  const matches = root.getFoldersByName('KESPA Meet Assets');
  return matches.hasNext() ? matches.next() : root.createFolder('KESPA Meet Assets');
}

function safeFolderName_(value) {
  const name = String(value).replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/[\/\\]/g, '-').trim().slice(0, 100);
  return name || 'Entry';
}

function saveUploads_(folder, uploads) {
  const links = {};
  uploads.forEach(function(upload) {
    const file = folder.createFile(Utilities.newBlob(upload.bytes, upload.mimeType, upload.label + '.' + upload.extension));
    links[upload.key] = file.getUrl();
  });
  return links;
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(CONFIG.headers);
    return;
  }
  const lastColumn = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const missing = CONFIG.headers.filter(function(header) { return headers.indexOf(header) === -1; });
  if (missing.length) {
    sheet.getRange(1, lastColumn + 1, 1, missing.length).setValues([missing]);
  }
}

function appendEntryRow_(sheet, valuesByHeader) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.appendRow(headers.map(function(header) {
    return Object.prototype.hasOwnProperty.call(valuesByHeader, header) ? valuesByHeader[header] : '';
  }));
}

function entryIdExists_(sheet, entryId) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const entryIdColumn = headers.indexOf('Entry ID') + 1;
  if (!entryIdColumn) {
    throw new Error('Entries sheet is missing the Entry ID header.');
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return false;
  }
  return sheet.getRange(2, entryIdColumn, lastRow - 1, 1).getValues().some(function(row) {
    return row[0] === entryId;
  });
}

function parseRequest_(e) {
  if (!e || !e.postData || !e.postData.contents) {
    throw new Error('Missing request body.');
  }
  const body = JSON.parse(e.postData.contents);
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    throw new Error('Expected a JSON object.');
  }
  return body;
}

function validateEntry_(body) {
  const entry = {
    entryId: textField_(body.entryId, 'Entry ID', 18, true),
    fullName: textField_(body.fullName, 'Full name', 100, true),
    mobile: textField_(body.mobile, 'Mobile number', 25, true),
    email: textField_(body.email, 'Email', 254, false),
    organizationType: textField_(body.organizationType, 'Organization type', 20, true),
    organizationName: textField_(body.organizationName, 'School / college / club', 150, true),
    dateOfBirth: textField_(body.dateOfBirth, 'Date of birth', 10, true),
    group: textField_(body.group, 'Group', 20, true),
    gender: textField_(body.gender, 'Gender', 10, true),
    individualEvents: listField_(body.individualEvents, 'Individual events', 5),
    relays: listField_(body.relays, 'Relays', 3),
    totalFee: Number(body.totalFee)
  };

  if (!/^KESPA-[A-F0-9]{12}$/.test(entry.entryId)) {
    throw new Error('Invalid entry ID.');
  }
  if (!/^[0-9+().\-\s]{7,25}$/.test(entry.mobile)) {
    throw new Error('Invalid mobile number.');
  }
  if (entry.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(entry.email)) {
    throw new Error('Invalid email address.');
  }
  if (!['School', 'College', 'Club'].includes(entry.organizationType)) {
    throw new Error('Invalid organization type.');
  }
  assertOrganizationTypeAllowed_(entry.organizationType, activeCompetitionType_());
  if (!['Boys', 'Girls'].includes(entry.gender)) {
    throw new Error('Invalid gender.');
  }
  if (!/^Group (I|II|III|IV|V|VI|VII|VIII)$/.test(entry.group) && entry.group !== 'College') {
    throw new Error('Invalid group.');
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(entry.dateOfBirth)) {
    throw new Error('Date of birth must use YYYY-MM-DD format.');
  }
  const birthDate = new Date(entry.dateOfBirth + 'T00:00:00Z');
  if (isNaN(birthDate.getTime()) || birthDate.toISOString().slice(0, 10) !== entry.dateOfBirth) {
    throw new Error('Invalid date of birth.');
  }
  if (groupForBulkEntry_(entry.organizationType, entry.dateOfBirth) !== entry.group) {
    throw new Error('Group does not match the organization type and date of birth.');
  }
  if (!entry.individualEvents.length && !entry.relays.length) {
    throw new Error('Select at least one event or relay.');
  }
  const allowedEvents = eligibleEventsForGroup_(entry.group) || [];
  const allowedRelays = eligibleRelaysForGroup_(entry.group) || [];
  if (entry.individualEvents.some(function(event) { return allowedEvents.indexOf(event) < 0; })) {
    throw new Error('One or more individual events are not eligible for ' + entry.group + '.');
  }
  if (entry.relays.some(function(relay) { return allowedRelays.indexOf(relay) < 0; })) {
    throw new Error('One or more relays are not eligible for ' + entry.group + '.');
  }
  if (!Number.isFinite(entry.totalFee) || entry.totalFee < 0 || entry.totalFee > 1000000) {
    throw new Error('Invalid displayed total.');
  }
  validateDisplayedFee_(entry);

  return entry;
}

function textField_(value, label, maxLength, required) {
  if (typeof value !== 'string') {
    throw new Error(label + ' must be text.');
  }
  const text = value.trim();
  if (required && !text) {
    throw new Error(label + ' is required.');
  }
  if (text.length > maxLength) {
    throw new Error(label + ' is too long.');
  }
  return text;
}

function listField_(value, label, maxItems) {
  if (!Array.isArray(value) || value.length > maxItems) {
    throw new Error('Invalid ' + label + '.');
  }
  const items = value.map(function(item) {
    return textField_(item, label, 80, true);
  });
  if (new Set(items).size !== items.length) {
    throw new Error('Duplicate ' + label + ' are not allowed.');
  }
  return items;
}

function safeCell_(value) {
  const text = String(value).replace(/[\u0000-\u001F\u007F]/g, ' ');
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function jsonOutput_(value) {
  return ContentService
    .createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function authorizeEmail() {
  MailApp.getRemainingDailyQuota();
}

function authorizeEntryStorage() {
  const spreadsheetId = CONFIG.spreadsheetId.trim();
  if (!spreadsheetId || spreadsheetId === 'PASTE_GOOGLE_SHEET_ID_HERE' || /^AKfy/.test(spreadsheetId)) {
    throw new Error('Set CONFIG.spreadsheetId to the ID from the Google Sheet URL (/spreadsheets/d/{ID}/edit), not the Apps Script deployment ID.');
  }
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const folder = getOrCreateEntryPhotosFolder_();
  console.log('Entry storage authorized. Sheet: ' + spreadsheet.getName() + '; Drive folder: ' + folder.getName());
}
