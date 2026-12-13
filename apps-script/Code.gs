const CONFIG = {
  spreadsheetId: 'PASTE_GOOGLE_SHEET_ID_HERE',
  sheetName: 'Entries',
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
    'ID Card Link'
  ]
};

function doGet() {
  return jsonOutput_({ ok: true, message: 'KESPA entry endpoint is ready.' });
}

function doPost(e) {
  try {
    const body = parseRequest_(e);
    const entry = validateEntry_(body);
    const uploads = validateUploads_(body.files);
    const cardImage = validateCardImage_(body.cardImage);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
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
          'ID Card Link': fileLinks.idCard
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

      return jsonOutput_({ ok: true, entryId: entryId, emailSent: emailSent });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.error(error);
    return jsonOutput_({ ok: false, message: 'The entry could not be saved. Check the submitted details and try again.' });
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
  if (!entry.individualEvents.length && !entry.relays.length) {
    throw new Error('Select at least one event or relay.');
  }
  if (!Number.isFinite(entry.totalFee) || entry.totalFee < 0 || entry.totalFee > 1000000) {
    throw new Error('Invalid displayed total.');
  }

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
