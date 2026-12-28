
/* =========================================
   BPIP - CITIZEN MOBILE NUMBER + PIN SYSTEM
========================================= */


/* =========================================
   1. PIN SHEET
========================================= */

function pinSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sh = ss.getSheetByName('Pins');

  if (!sh) {
    sh = ss.insertSheet('Pins');
    sh.appendRow(['Mobile', 'PinHash']);
    sh.setFrozenRows(1);
  }

  return sh;
}


/* =========================================
   2. SECURE PIN HASHING
========================================= */

function hashPin_(mobile, pin) {
  const props = PropertiesService.getScriptProperties();

  let secret = props.getProperty('PIN_SECRET');

  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PIN_SECRET', secret);
  }

  return Utilities.base64Encode(
    Utilities.computeHmacSha256Signature(
      mobile + ':' + pin,
      secret
    )
  );
}


/* =========================================
   3. FIND REGISTERED PIN
========================================= */

function findPin_(mobile) {
  const values = pinSheet_().getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {

    if (String(values[i][0]) === 'm' + mobile) {
      return {
        row: i + 1,
        hash: String(values[i][1] || '')
      };
    }
  }

  return null;
}


/* =========================================
   4. SAVE OR UPDATE CITIZEN PIN
========================================= */

function savePin_(mobile, pin) {
  const found = findPin_(mobile);

  const record = [
    'm' + mobile,
    hashPin_(mobile, pin)
  ];

  if (found) {

    pinSheet_()
      .getRange(found.row, 1, 1, 2)
      .setValues([record]);

  } else {

    pinSheet_().appendRow(record);
  }
}


/* =========================================
   5. VERIFY CITIZEN PIN
========================================= */

function checkPin_(mobile, pin, found) {

  const key = 'pin_' + mobile;

  const cache = CacheService.getScriptCache();

  if (Number(cache.get(key) || 0) >= 5) {
    throw new Error('LOCKED');
  }

  if (
    !found ||
    found.hash !== hashPin_(mobile, pin)
  ) {

    hit_(key, 5, 900);

    throw new Error('PIN');
  }

  cache.remove(key);
}


/* =========================================
   6. REGISTER COMPLAINT WITH PIN
========================================= */

function submitWithPin(data) {

  if (!data || typeof data !== 'object') {
    throw new Error('MISSING');
  }

  const mobile = mobile_(data.mobile);

  const pin = String(data.pin || '');

  if (
    !mobile ||
    !/^\d{4,6}$/.test(pin)
  ) {
    throw new Error('MISSING');
  }

  const lock = LockService.getScriptLock();

  lock.waitLock(20000);

  try {

    const found = findPin_(mobile);

    // Existing PIN must always be verified.
    if (found) {
      checkPin_(mobile, pin, found);
    }

    // Existing complaints without a PIN
    // cannot be claimed by a stranger.
    const needsOffice = !found &&
      rows_().some(r => mobile_(r[3]) === mobile);

    // Register complaint.
    const id = submitComplaint(data);

    // First-time citizens get a PIN.
    if (!found && !needsOffice) {
      savePin_(mobile, pin);
    }

    return {
      id: id,
      needsOffice: needsOffice
    };

  } finally {

    lock.releaseLock();

  }
}


/* =========================================
   7. FIND MY COMPLAINTS
========================================= */

function findMyComplaints(mobileInput, pin) {

  hit_('public_find', 120, 600);

  const mobile = mobile_(mobileInput);

  const enteredPin = String(pin || '');

  if (
    !mobile ||
    !/^\d{4,6}$/.test(enteredPin)
  ) {
    throw new Error('PIN');
  }

  const found = findPin_(mobile);

  checkPin_(mobile, enteredPin, found);

  // Return only safe complaint information.
  // Do not expose citizen name, mobile, location,
  // description, GPS or photo.

  return rows_()
    .filter(r => mobile_(r[3]) === mobile)
    .reverse()
    .map(r => ({

      id: String(r[0] || ''),

      date: r[1] instanceof Date
        ? Utilities.formatDate(
            r[1],
            Session.getScriptTimeZone(),
            'dd MMM yyyy'
          )
        : String(r[1] || ''),

      department: String(r[5] || ''),

      status: String(r[12] || '')

    }));

}


/* =========================================
   8. ADMIN REGISTER / RESET CITIZEN PIN
========================================= */

function adminSetPin(password, mobileInput, pin) {

  auth_(password);

  const mobile = mobile_(mobileInput);

  const enteredPin = String(pin || '');

  if (
    !mobile ||
    !/^\d{4,6}$/.test(enteredPin)
  ) {
    throw new Error('MISSING');
  }

  // Only allow setting a PIN for an existing
  // registered complaint mobile number.
  const exists = rows_().some(
    r => mobile_(r[3]) === mobile
  );

  if (!exists) {
    throw new Error('NOTFOUND');
  }

  const lock = LockService.getScriptLock();

  lock.waitLock(20000);

  try {

    savePin_(mobile, enteredPin);

    CacheService.getScriptCache()
      .remove('pin_' + mobile);

    return true;

  } finally {

    lock.releaseLock();

  }
}
