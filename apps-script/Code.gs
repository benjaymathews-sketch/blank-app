const CONFIG = {
  spreadsheetId: 'REPLACE_WITH_YOUR_SPREADSHEET_ID',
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
    'Displayed Total (INR)'
  ]
};

function doGet() {
  return jsonOutput_({ ok: true, message: 'KESPA entry endpoint is ready.' });
}

function doPost(e) {
  try {
    const body = parseRequest_(e);
    const entry = validateEntry_(body);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
      const spreadsheet = SpreadsheetApp.openById(CONFIG.spreadsheetId);
      let sheet = spreadsheet.getSheetByName(CONFIG.sheetName);
      if (!sheet) {
        sheet = spreadsheet.insertSheet(CONFIG.sheetName);
      }
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(CONFIG.headers);
      }

      const entryId = 'KESPA-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();
      sheet.appendRow([
        entryId,
        new Date(),
        safeCell_(entry.fullName),
        safeCell_(entry.mobile),
        safeCell_(entry.email),
        safeCell_(entry.organizationType),
        safeCell_(entry.organizationName),
        safeCell_(entry.dateOfBirth),
        safeCell_(entry.group),
        safeCell_(entry.gender),
        safeCell_(entry.individualEvents.join(', ')),
        safeCell_(entry.relays.join(', ')),
        entry.totalFee
      ]);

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
