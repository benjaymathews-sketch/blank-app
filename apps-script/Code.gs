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
    'Payment Proof Link'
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

      const entryId = 'KESPA-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();
      const rootFolder = getOrCreateEntryPhotosFolder_();
      const entryFolder = rootFolder.createFolder(safeFolderName_(entry.fullName) + ' - ' + entryId);
      let fileLinks;
      try {
        fileLinks = saveUploads_(entryFolder, uploads);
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
          'Payment Proof Link': fileLinks.paymentProof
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
              'Please keep this email for your records.'
            ].join('\n'),
            name: 'KESPA Entry Desk'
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
    throw new Error('All four PNG files are required.');
  }
  const keys = Object.keys(value);
  if (keys.length !== specs.length || specs.some(function(spec) { return !Object.prototype.hasOwnProperty.call(value, spec.key); })) {
    throw new Error('All four PNG files are required.');
  }

  const pngSignature = [137, 80, 78, 71, 13, 10, 26, 10];
  return specs.map(function(spec) {
    const upload = value[spec.key];
    if (!upload || upload.mimeType !== 'image/png' || typeof upload.data !== 'string' || !upload.data) {
      throw new Error(spec.label + ' must be a PNG file.');
    }
    if (upload.data.length > 700000 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(upload.data)) {
      throw new Error(spec.label + ' has invalid PNG data.');
    }
    const bytes = Utilities.base64Decode(upload.data);
    if (!bytes.length || bytes.length > 500 * 1024) {
      throw new Error(spec.label + ' must be 500KB or smaller.');
    }
    if (bytes.length < pngSignature.length || pngSignature.some(function(byte, index) {
      return (bytes[index] + 256) % 256 !== byte;
    })) {
      throw new Error(spec.label + ' is not a valid PNG image.');
    }
    return { key: spec.key, label: spec.label, bytes: bytes };
  });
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
    const file = folder.createFile(Utilities.newBlob(upload.bytes, 'image/png', upload.label + '.png'));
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
