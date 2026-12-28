
const HEAD = [
  'ID', 'Date', 'Name', 'Mobile', 'Village', 'Department', 'Category',
  'Description', 'Location', 'GPS', 'Photo', 'Previous', 'Status',
  'PublicNote', 'Updated', 'HideName'
];

const OLD_HEAD = HEAD.slice(0, 15);

const DEPTS = [
  'Electricity', 'Water Supply', 'Healthcare', 'Education',
  'Roads and Infrastructure', 'Sanitation and Waste',
  'Police and Public Safety', 'Municipal Services', 'Other'
];

const STATUSES = [
  'Submitted', 'Under Review', 'Forwarded to Department',
  'In Progress', 'Resolved', 'Rejected'
];

const MAX_PHOTO_BASE64_LENGTH = 3000000;

/* SETUP */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from the bound Google Sheet.');

  let sh = ss.getSheetByName('Complaints');

  if (!sh) {
    sh = ss.insertSheet('Complaints');
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  } else {
    const existing = sh.getRange(
      1, 1, 1, Math.max(sh.getLastColumn(), HEAD.length)
    ).getValues()[0];

    const oldMatches = OLD_HEAD.every(
      (h, i) => String(existing[i] || '').trim() === h
    );

    const newMatches = HEAD.every(
      (h, i) => String(existing[i] || '').trim() === h
    );

    if (oldMatches && !newMatches) {
      sh.getRange(1, 16).setValue('HideName');
      if (sh.getLastRow() > 1) {
        sh.getRange(2, 16, sh.getLastRow() - 1, 1).setValue(false);
      }
    } else if (!newMatches) {
      throw new Error('Complaints sheet headers do not match. Existing data was not changed.');
    }
  }

  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');

  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('FOLDER_ID');
  let valid = false;

  if (folderId) {
    try {
      DriveApp.getFolderById(folderId).getName();
      valid = true;
    } catch (e) {}
  }

  if (!valid) {
    const folder = DriveApp.createFolder('BPIP photos');
    props.setProperty('FOLDER_ID', folder.getId());
  }

  pinSheet_();
  imageSheet_();

  return 'Setup complete.';
}

/* WEBSITE ROUTING */

function doGet(e) {
  const page = String(
    e && e.parameter && e.parameter.page || ''
  ).trim().toLowerCase();

  let fileName = 'Index';
  let title = 'Barikot Public Issue Portal';

  if (page === 'admin') {
    fileName = 'Admin';
    title = 'BPIP Admin Portal';
  } else if (page === 'find') {
    fileName = 'Find';
    title = 'Find My Complaints';
  }

  return HtmlService.createHtmlOutputFromFile(fileName)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* GENERAL HELPERS */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss && ss.getSheetByName('Complaints');
  if (!sh) throw new Error('SETUP');
  return sh;
}

function clean_(value, maxLength) {
  const s = String(value == null ? '' : value)
    .trim()
    .slice(0, maxLength);

  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function hit_(key, limit, seconds) {
  const cache = CacheService.getScriptCache();
  const count = Number(cache.get(key) || 0);

  if (count >= limit) throw new Error('BUSY');

  cache.put(key, String(count + 1), seconds || 600);
}

// Always use the complete Pakistani mobile number.
function mobile_(value) {
  let mobile = String(value == null ? '' : value)
    .replace(/\D/g, '');

  if (/^3[0-9]{9}$/.test(mobile)) {
    mobile = '0' + mobile;
  }

  return mobile;
}

function validMobile_(value) {
  return /^03[0-9]{9}$/.test(String(value || ''));
}

function hideName_(value) {
  return value === true ||
    value === 1 ||
    ['true', 'yes', 'on', '1'].includes(
      String(value || '').trim().toLowerCase()
    );
}

function rows_() {
  const sh = sheet_();
  if (sh.getLastRow() < 2) return [];

  return sh.getRange(
    2, 1, sh.getLastRow() - 1, HEAD.length
  ).getValues();
}

/* COMPLAINT SUBMISSION */

function submitComplaint(data) {
  if (!data || typeof data !== 'object') throw new Error('MISSING');
  if (data.website) throw new Error('SPAM');

  const mobile = mobile_(data.mobile);

  if (!validMobile_(mobile)) throw new Error('MOBILE');

  const village = clean_(data.village, 80);
  const description = clean_(data.description, 2000);
  const location = clean_(data.location, 200);
  const department = String(data.department || '');

  if (
    !village ||
    !description ||
    !location ||
    DEPTS.indexOf(department) === -1
  ) {
    throw new Error('MISSING');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    hit_('public_submits', 30, 600);

    const id = 'BK-' +
      Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase();

    let photoUrl = '';

    if (data.photo) {
      const encoded = String(data.photo);

      if (
        encoded.length > MAX_PHOTO_BASE64_LENGTH ||
        !/^[A-Za-z0-9+/]+={0,2}$/.test(encoded)
      ) {
        throw new Error('PHOTO');
      }

      let bytes;
      try {
        bytes = Utilities.base64Decode(encoded);
      } catch (e) {
        throw new Error('PHOTO');
      }

      if (!bytes || bytes.length === 0 || bytes.length > 2250000) {
        throw new Error('PHOTO');
      }

      const folderId =
        PropertiesService.getScriptProperties().getProperty('FOLDER_ID');

      if (!folderId) throw new Error('SETUP');

      const blob = Utilities.newBlob(bytes, 'image/jpeg', id + '.jpg');
      const file = DriveApp.getFolderById(folderId).createFile(blob);
      photoUrl = file.getUrl();
    }

    const now = new Date();
    const hidden = hideName_(data.hideName);

    sheet_().appendRow([
      id,
      now,
      hidden ? '' : clean_(data.name, 80),
      mobile,
      village,
      department,
      clean_(data.category, 80),
      description,
      location,
      clean_(data.gps, 50),
      photoUrl,
      clean_(data.previous, 200),
      'Submitted',
      '',
      now,
      hidden
    ]);

    return id;
  } finally {
    lock.releaseLock();
  }
}

/* PIN STORAGE */

function pinSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Pins');

  if (!sh) {
    sh = ss.insertSheet('Pins');
    sh.appendRow(['Mobile', 'PinHash']);
  }

  return sh;
}

function hashPin_(mobile, pin) {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('PIN_SECRET');

  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PIN_SECRET', secret);
  }

  return Utilities.base64Encode(
    Utilities.computeHmacSha256Signature(mobile + ':' + pin, secret)
  );
}

// Supports old PIN records saved using the last 10 digits.
function findPin_(mobile) {
  const sh = pinSheet_();
  const values = sh.getDataRange().getValues();

  const fullKey = 'm' + mobile;
  const oldKey = 'm' + mobile.slice(-10);

  for (let i = 1; i < values.length; i++) {
    const savedKey = String(values[i][0] || '');

    if (savedKey === fullKey) {
      return {
        row: i + 1,
        hash: values[i][1],
        hashMobile: mobile
      };
    }

    if (savedKey === oldKey) {
      return {
        row: i + 1,
        hash: values[i][1],
        hashMobile: mobile.slice(-10)
      };
    }
  }

  return null;
}

function savePin_(mobile, pin) {
  const sh = pinSheet_();
  const found = findPin_(mobile);

  const record = [
    'm' + mobile,
    hashPin_(mobile, pin)
  ];

  if (found) {
    sh.getRange(found.row, 1, 1, 2).setValues([record]);
  } else {
    sh.appendRow(record);
  }
}

function checkPin_(mobile, pin, found) {
  if (!/^[0-9]{6}$/.test(String(pin || ''))) {
    throw new Error('PIN');
  }

  const key = 'pin_' + mobile;
  const cache = CacheService.getScriptCache();

  if (Number(cache.get(key) || 0) >= 5) {
    throw new Error('LOCKED');
  }

  const hashMobile = found && found.hashMobile
    ? found.hashMobile
    : mobile;

  if (!found || found.hash !== hashPin_(hashMobile, pin)) {
    hit_(key, 5, 900);
    throw new Error('PIN');
  }

  cache.remove(key);
}

/* CITIZEN SUBMISSION WITH PIN */

function submitCitizen(data) {
  if (!data || typeof data !== 'object') throw new Error('MISSING');

  const mobile = mobile_(data.mobile);
  const pin = String(data.pin || '');
  const pin2 = String(data.pin2 || '');

  if (!validMobile_(mobile)) throw new Error('MOBILE');
  if (!/^[0-9]{6}$/.test(pin)) throw new Error('PIN');
  if (pin !== pin2) throw new Error('PIN_MISMATCH');

  data.mobile = mobile;

  const department = String(data.department || '');
  const existingRows = rows_();

  const open = existingRows.some(r =>
    mobile_(r[3]) === mobile &&
    r[5] === department &&
    ['Resolved', 'Rejected'].indexOf(r[12]) === -1
  );

  if (open) throw new Error('DUPLICATE');

  const found = findPin_(mobile);

  if (found) {
    checkPin_(mobile, pin, found);
  }

  // If this number already has complaints but no PIN,
  // the office must set a PIN before the old complaints can be viewed.
  const needsOffice = !found &&
    existingRows.some(r => mobile_(r[3]) === mobile);

  const citizenData = Object.assign({}, data);
  if (hideName_(citizenData.hideName)) citizenData.name = '';

  const id = submitComplaint(citizenData);

  if (!found && !needsOffice) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);

    try {
      if (!findPin_(mobile)) savePin_(mobile, pin);
    } finally {
      lock.releaseLock();
    }
  }

  return {
    id: id,
    needsOffice: needsOffice
  };
}

/* FIND MY COMPLAINTS */

function findMyComplaints(mobileInput, pin) {
  hit_('public_find', 120, 600);

  const mobile = mobile_(mobileInput);

  if (!validMobile_(mobile)) throw new Error('MOBILE');
  if (!/^[0-9]{6}$/.test(String(pin || ''))) throw new Error('PIN');

  const found = findPin_(mobile);
  checkPin_(mobile, String(pin), found);

  // Only complaint ID, date, department and status are returned.
  return rows_()
    .filter(r => mobile_(r[3]) === mobile)
    .reverse()
    .map(r => ({
      id: String(r[0]),
      date: r[1] instanceof Date
        ? Utilities.formatDate(
            r[1], Session.getScriptTimeZone(), 'dd MMM yyyy'
          )
        : String(r[1]),
      department: String(r[5]),
      status: String(r[12])
    }));
}

/* ADMIN CAN SET / RESET A CITIZEN PIN */

function adminSetPin(password, mobileInput, pin) {
  auth_(password);

  const mobile = mobile_(mobileInput);
  const code = String(pin || '');

  if (!validMobile_(mobile)) throw new Error('MOBILE');
  if (!/^[0-9]{6}$/.test(code)) throw new Error('PIN');

  savePin_(mobile, code);
  CacheService.getScriptCache().remove('pin_' + mobile);

  return true;
}

/* PUBLIC COMPLAINT TRACKING */

function trackComplaint(id) {
  hit_('public_tracking', 120, 600);

  const key = String(id || '').trim().toUpperCase();

  if (!/^BK-[A-F0-9]{16}$/.test(key)) return null;

  const row = rows_().find(
    r => String(r[0]).toUpperCase() === key
  );

  if (!row) return null;

  return {
    department: String(row[5] || ''),
    status: String(row[12] || ''),
    note: String(row[13] || '')
  };
}

/* ADMIN AUTHENTICATION */

function auth_(password) {
  const cache = CacheService.getScriptCache();

  if (Number(cache.get('admin_password_fails') || 0) >= 10) {
    throw new Error('LOCKED');
  }

  const realPassword =
    PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');

  if (!realPassword) throw new Error('CONFIG');

  if (String(password || '') !== realPassword) {
    hit_('admin_password_fails', 10, 600);
    throw new Error('DENIED');
  }

  cache.remove('admin_password_fails');
}

/* ADMIN COMPLAINT LIST */

function adminList(password) {
  auth_(password);

  return rows_().map(row => {
    const item = {};

    HEAD.forEach((heading, index) => {
      const value = row[index];

      item[heading] = value instanceof Date
        ? Utilities.formatDate(
            value, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'
          )
        : value == null ? '' : value;
    });

    item.HideName = hideName_(row[15]);
    return item;
  }).reverse();
}

/* ADMIN UPDATE COMPLAINT */

function adminUpdate(password, id, status, note) {
  auth_(password);

  const complaintId = String(id || '').trim().toUpperCase();

  if (!/^BK-[A-F0-9]{16}$/.test(complaintId)) {
    throw new Error('NOTFOUND');
  }

  if (STATUSES.indexOf(status) === -1) throw new Error('STATUS');

  const publicNote = clean_(note, 500);
  if (status === 'Rejected' && !publicNote.trim()) {
    throw new Error('NOTE');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    const allRows = rows_();
    const index = allRows.findIndex(
      row => String(row[0]).toUpperCase() === complaintId
    );

    if (index === -1) throw new Error('NOTFOUND');

    sheet_().getRange(index + 2, 13, 1, 3)
      .setValues([[status, publicNote, new Date()]]);

    return true;
  } finally {
    lock.releaseLock();
  }
}

/* IMAGE MANAGEMENT */

function imageSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Images');

  if (!sh) sh = ss.insertSheet('Images');

  return sh;
}

function imageRows_() {
  const sh = imageSheet_();
  if (sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}



/* WEBSITE DATA AND BANNER */

function getSiteData() {
  const all = imageRows_().map(r => ({
    key: String(r[0] || ''),
    caption: String(r[1] || ''),
    src: r.slice(2).join('')
  }));

  const banner = all.find(i => i.key === 'banner');

  const solved = all.filter(i =>
    i.key.indexOf('solved_') === 0
  );

  const props = PropertiesService.getScriptProperties();

  return {
    url: ScriptApp.getService().getUrl(),
    banner: banner ? banner.src : '',

    noticeEn: props.getProperty('HOMEPAGE_NOTICE_EN') ||
              props.getProperty('HOMEPAGE_NOTICE') || '',

    noticeUr: props.getProperty('HOMEPAGE_NOTICE_UR') || '',

    solved: solved
  };
}

/* ADMIN SAVE IMAGE */

function adminSaveImage(password, type, caption, src) {
  auth_(password);

  if (
    typeof src !== 'string' ||
    !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+=*$/.test(src) ||
    src.length > 600000
  ) {
    throw new Error('PHOTO');
  }

  if (type !== 'banner' && type !== 'solved') {
    throw new Error('TYPE');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    const sh = imageSheet_();
    const key = type === 'banner' ? 'banner' : 'solved_' + Date.now();

    if (type === 'banner') {
      const oldRows = imageRows_();

      for (let i = oldRows.length - 1; i >= 0; i--) {
        if (String(oldRows[i][0]) === 'banner') sh.deleteRow(i + 1);
      }
    }

    const pieces = src.match(/.{1,45000}/g) || [];

    sh.appendRow([key, clean_(caption, 150)].concat(pieces));

    return 'Picture uploaded successfully.';
  } finally {
    lock.releaseLock();
  }
}

/* ADMIN REMOVE IMAGE */

function adminRemoveImage(password, key) {
  auth_(password);

  const sh = imageSheet_();
  const all = imageRows_();

  const index = all.findIndex(r => String(r[0]) === String(key));

  if (index > -1) sh.deleteRow(index + 1);

  return true;
}

function adminSaveNotice(password, note, language) {
  auth_(password);

  const text = String(note || '').trim();
  const lang = String(language || 'en').toLowerCase();

  if (text.length > 500) {
    throw new Error('Notice must be 500 characters or less.');
  }

  if (lang !== 'en' && lang !== 'ur') {
    throw new Error('Invalid notice language.');
  }

  const key = lang === 'ur'
    ? 'HOMEPAGE_NOTICE_UR'
    : 'HOMEPAGE_NOTICE_EN';

  PropertiesService.getScriptProperties()
    .setProperty(key, text);

  return true;
}
