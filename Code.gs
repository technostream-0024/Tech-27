/* ============================================================
   TECHNOSTREAM BACKEND
   Uses FIVE tabs in this Spreadsheet, named exactly:

   "Registrations" — header row (A1:M1):
   Timestamp | Institute | Full Name | Enrollment No | Branch | Semester |
   Mobile | Email | Event | Coordinator | Receipt No | Amount | Team Members

   "Coordinators" (Student Coordinators) — header row (A1:E1):
   Coordinator Name | Branch | Password | From | To
   (one row per receipt book — two rows per coordinator, since each
   coordinator holds two books)

   "TeacherCoordinators" — header row (A1:D1):
   Teacher Name | Branch | Password | Assigned Event
   (one row per event a teacher is allowed to print — a teacher
   assigned to two events gets two rows, same name/password)

   "EventStudentCoordinators" — header row (A1:E1):
   Name | Enrollment No | Branch | Semester | Event
   (students who help run an event, used only for their certificates;
   one row per student per event. Created automatically the first time
   the certificates tab is opened in admin.html. Not the same as
   "Coordinators", which holds receipt books and passwords.)

   "EventRankings" — header row (A1:F1):
   Event | First Receipt No | Second Receipt No | Third Receipt No |
   Saved By | Saved At
   (one row per event, filled in by teachers from coordinator.html and
   used for the ranking certificates in admin.html. Created automatically.)
   ============================================================ */

function getRegistrationsSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Registrations');
}

function getCoordinatorsSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Coordinators');
}

function getTeacherCoordinatorsSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('TeacherCoordinators');
}

var EVENT_STUDENT_COORDINATORS_SHEET = 'EventStudentCoordinators';
var EVENT_STUDENT_COORDINATOR_HEADERS = ['Name', 'Enrollment No', 'Branch', 'Semester', 'Event'];

function getOrCreateEventStudentCoordinatorsSheet() {
  return getOrCreateSheet(EVENT_STUDENT_COORDINATORS_SHEET, EVENT_STUDENT_COORDINATOR_HEADERS);
}

var RANKS = ['First', 'Second', 'Third'];
var EVENT_RANKINGS_SHEET = 'EventRankings';
var EVENT_RANKING_HEADERS = ['Event']
  .concat(RANKS.map(function (rank) { return rank + ' Receipt No'; }))
  .concat(['Saved By', 'Saved At']);

function getOrCreateEventRankingsSheet() {
  return getOrCreateSheet(EVENT_RANKINGS_SHEET, EVENT_RANKING_HEADERS);
}

/** Returns the named tab, creating it with a bold, frozen header row if it is missing. */
function getOrCreateSheet(name, headers) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(name);
  if (sheet) return sheet;

  sheet = spreadsheet.insertSheet(name, spreadsheet.getNumSheets());
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

/* ---------------- Coordinator matching ----------------
   Names and passwords are typed into the sheet by hand, so a stray space
   or a number format must not lock anyone out.
   ------------------------------------------------------ */

// Zero-width and text-direction marks that come along when text is pasted from chat apps.
var INVISIBLE_CHARACTERS = /[\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g;

/** Cell text without invisible characters or spaces at either end. */
function cleanText(value) {
  return String(value).replace(INVISIBLE_CHARACTERS, '').trim();
}

/** A name as shown to people: also has single spaces between words. */
function cleanName(name) {
  return cleanText(name).replace(/\s+/g, ' ');
}

function isSameName(a, b) {
  return cleanName(a).toLowerCase() === cleanName(b).toLowerCase();
}

/**
 * Rows of a coordinator sheet. Both sheets start with Name, Branch, Password.
 * A password cell such as 0123 may hold the number 123, so the text shown in the
 * sheet and the stored value are both accepted.
 */
function readCoordinatorRows(sheet) {
  var range = sheet.getDataRange();
  var shown = range.getDisplayValues();
  return range.getValues()
    .map(function (cells, i) {
      return {
        name: cleanName(cells[0]),
        branch: cleanText(cells[1]),
        passwords: [cleanText(shown[i][2]), cleanText(cells[2])],
        cells: cells
      };
    })
    .slice(1);
}

/** Rows this person may use. A blank password never matches. */
function findCoordinatorRows(sheet, name, password) {
  var typedPassword = cleanText(password || '');
  if (!sheet || !cleanName(name || '') || !typedPassword) return [];
  return readCoordinatorRows(sheet).filter(function (row) {
    return isSameName(row.name, name) && row.passwords.indexOf(typedPassword) !== -1;
  });
}

/** Each coordinator once, however many rows they have. */
function listCoordinators(rows) {
  var seen = {};
  return rows
    .filter(function (row) {
      var key = row.name.toLowerCase();
      if (!key || seen[key]) return false;
      seen[key] = true;
      return true;
    })
    .map(function (row) { return { name: row.name, branch: row.branch }; });
}

/* ---------------- Receipt code helpers (supports "R-001" style codes) ---------------- */

function parseReceiptCode(code) {
  var str = String(code).trim();
  var match = str.match(/^(\D*)(\d+)(\D*)$/);
  if (!match) return null;
  return {
    prefix: match[1],
    suffix: match[3],
    num: parseInt(match[2], 10),
    width: match[2].length
  };
}

function expandReceiptRange(fromCode, toCode) {
  var from = parseReceiptCode(fromCode);
  var to = parseReceiptCode(toCode);
  if (!from || !to) return [];
  var result = [];
  for (var n = from.num; n <= to.num; n++) {
    var numStr = '' + n;
    while (numStr.length < from.width) numStr = '0' + numStr;
    result.push(from.prefix + numStr + from.suffix);
  }
  return result;
}

function getUsedReceiptNumbers() {
  var sheet = getRegistrationsSheet();
  var used = {};
  if (!sheet) return used;
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var receiptCol = headers.indexOf('Receipt No');
  if (receiptCol === -1) return used;
  data.slice(1).forEach(function (row) {
    var val = String(row[receiptCol]).trim();
    if (val) used[val] = true;
  });
  return used;
}

/** Every receipt number in one coordinator's books, used or not. */
function getAllocatedReceipts(coordinatorRows, coordinatorName) {
  return coordinatorRows
    .filter(function (row) { return row.name && isSameName(row.name, coordinatorName); })
    .reduce(function (receipts, row) {
      // Columns: A=Name, B=Branch, C=Password, D=From, E=To
      return receipts.concat(expandReceiptRange(row.cells[3], row.cells[4]));
    }, []);
}

function getAvailableReceipts(coordinatorName) {
  var sheet = getCoordinatorsSheet();
  if (!sheet || !coordinatorName) return [];

  var used = getUsedReceiptNumbers();
  var available = getAllocatedReceipts(readCoordinatorRows(sheet), coordinatorName)
    .filter(function (code) { return !used[code]; });

  available.sort(function (a, b) {
    var pa = parseReceiptCode(a);
    var pb = parseReceiptCode(b);
    return (pa ? pa.num : 0) - (pb ? pb.num : 0);
  });

  return available;
}

/* ---------------- Student Coordinator login + submission ---------------- */

function isValidStudentCoordinator(name, password) {
  return findCoordinatorRows(getCoordinatorsSheet(), name, password).length > 0;
}

function studentLogin(name, password) {
  var sheet = getCoordinatorsSheet();
  if (!sheet) return { status: 'error', message: 'Coordinators sheet not set up' };
  var match = findCoordinatorRows(sheet, name, password)[0];
  if (!match) return { status: 'error', message: 'unauthorized' };
  return { status: 'ok', name: match.name, branch: match.branch };
}

// Saved for every registration, whatever amount the browser sends.
var REGISTRATION_FEE = 100;

function doPost(e) {
  var p = e.parameter;

  if (p.action === 'saveRankings') {
    return ContentService
      .createTextOutput(JSON.stringify(saveEventRankings(p)))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (!isValidStudentCoordinator(p.coordinator, p.coordinatorPassword)) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: 'unauthorized' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var sheet = getRegistrationsSheet();
  sheet.appendRow([
    new Date(),
    p.institute || '',
    p.fullName || '',
    p.enrollment || '',
    p.branch || '',
    p.semester || '',
    p.mobile || '',
    p.email || '',
    p.event || '',
    cleanName(p.coordinator),
    p.receiptNo || '',
    REGISTRATION_FEE,
    p.teamMembers || ''
  ]);
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Teacher Coordinator login + scoped report ---------------- */

function teacherLogin(name, password) {
  var sheet = getTeacherCoordinatorsSheet();
  if (!sheet) return { status: 'error', message: 'TeacherCoordinators sheet not set up' };
  var matches = findCoordinatorRows(sheet, name, password);
  if (matches.length === 0) return { status: 'error', message: 'unauthorized' };
  var events = matches.map(function (row) { return row.cells[3]; }).filter(Boolean);
  return { status: 'ok', name: matches[0].name, branch: matches[0].branch, events: events };
}

function normalizeEventTitle(title) {
  return String(title).trim().toLowerCase().replace(/\s+/g, ' ');
}

function getEventReportRows(eventTitle, teacherName, password) {
  var teacherSheet = getTeacherCoordinatorsSheet();
  if (!teacherSheet) return null;
  var authorized = findCoordinatorRows(teacherSheet, teacherName, password).some(function (row) {
    return row.cells[3] === eventTitle;
  });
  if (!authorized) return null;

  return filterRowsByEvent(getRegistrationRows(), eventTitle);
}

/** Every registration as an object keyed by column header. */
function getRegistrationRows() {
  var data = getRegistrationsSheet().getDataRange().getValues();
  var headers = data[0];
  return data.slice(1).map(function (row) {
    var obj = {};
    headers.forEach(function (h, i) {
      obj[h] = row[i] instanceof Date ? row[i].toString() : row[i];
    });
    return obj;
  });
}

function filterRowsByEvent(rows, eventTitle) {
  var target = normalizeEventTitle(eventTitle);
  return rows.filter(function (row) { return normalizeEventTitle(row['Event']) === target; });
}

function getStudentCoordinatorNames() {
  var sheet = getCoordinatorsSheet();
  return sheet ? listCoordinators(readCoordinatorRows(sheet)) : [];
}

function getTeacherCoordinatorNames() {
  var sheet = getTeacherCoordinatorsSheet();
  return sheet ? listCoordinators(readCoordinatorRows(sheet)) : [];
}

function getStudentStats(name, password) {
  if (!isValidStudentCoordinator(name, password)) return null;

  var sheet = getRegistrationsSheet();
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var coordCol = headers.indexOf('Coordinator');
  var eventCol = headers.indexOf('Event');
  var amountCol = headers.indexOf('Amount');

  var myRows = data.slice(1).filter(function (r) { return isSameName(r[coordCol], name); });

  var eventCounts = {};
  var totalAmount = 0;
  myRows.forEach(function (r) {
    var ev = r[eventCol] || '(unknown)';
    eventCounts[ev] = (eventCounts[ev] || 0) + 1;
    totalAmount += parseFloat(r[amountCol]) || 0;
  });
  var eventCountsList = Object.keys(eventCounts).map(function (k) {
    return { event: k, count: eventCounts[k] };
  });

  var allocatedTotal = getAllocatedReceipts(readCoordinatorRows(getCoordinatorsSheet()), name).length;
  var remaining = getAvailableReceipts(name).length;

  return {
    totalRegistrations: myRows.length,
    amountCollected: totalAmount,
    eventCounts: eventCountsList,
    receiptsAllocated: allocatedTotal,
    receiptsRemaining: remaining
  };
}

function getCoordinatorUsage() {
  var coordinatorsSheet = getCoordinatorsSheet();
  if (!coordinatorsSheet) return [];
  var coordinatorRows = readCoordinatorRows(coordinatorsSheet);
  var usedReceipts = getUsedReceiptNumbers();

  var regSheet = getRegistrationsSheet();
  var rData = regSheet.getDataRange().getValues();
  var rHeaders = rData[0];
  var coordCol = rHeaders.indexOf('Coordinator');
  var amountCol = rHeaders.indexOf('Amount');
  var stats = {};
  rData.slice(1).forEach(function (r) {
    var name = cleanName(r[coordCol]).toLowerCase();
    if (!name) return;
    if (!stats[name]) stats[name] = { count: 0, amount: 0 };
    stats[name].count++;
    stats[name].amount += parseFloat(r[amountCol]) || 0;
  });

  return listCoordinators(coordinatorRows).map(function (coordinator) {
    var receipts = getAllocatedReceipts(coordinatorRows, coordinator.name);
    var used = receipts.filter(function (code) { return usedReceipts[code]; }).length;
    var s = stats[coordinator.name.toLowerCase()] || { count: 0, amount: 0 };
    return {
      name: coordinator.name,
      branch: coordinator.branch,
      allocated: receipts.length,
      remaining: receipts.length - used,
      used: used,
      registrations: s.count,
      amount: s.amount
    };
  });
}

/* ---------------- Event rankings (First, Second, Third) ----------------
   Teachers pick the winning registration for each rank. Only its receipt
   number is stored, so names always come from the Registrations sheet.
   ---------------------------------------------------------------------- */

function receiptOf(row) {
  return String(row['Receipt No']).trim();
}

/** Saved rankings, one per event. sheetRow is the row number in the sheet. */
function readRankings(sheet) {
  return sheet.getDataRange().getDisplayValues().slice(1)
    .map(function (row, i) {
      var receipts = {};
      RANKS.forEach(function (rank, r) { receipts[rank] = row[r + 1].trim(); });
      return {
        sheetRow: i + 2, // sheet rows start at 1, and row 1 is the header
        event: row[0].trim(),
        receipts: receipts,
        savedBy: row[RANKS.length + 1],
        savedAt: row[RANKS.length + 2]
      };
    })
    .filter(function (ranking) { return ranking.event; });
}

function findRanking(sheet, eventTitle) {
  var target = normalizeEventTitle(eventTitle);
  return readRankings(sheet).find(function (ranking) {
    return normalizeEventTitle(ranking.event) === target;
  });
}

/** What a teacher needs to rank one event: the registered entries and the saved choice. */
function getEventRankings(eventTitle, teacherName, password) {
  var rows = getEventReportRows(eventTitle, teacherName, password);
  if (rows === null) return { status: 'error', message: 'unauthorized' };

  var ranking = findRanking(getOrCreateEventRankingsSheet(), eventTitle);
  return {
    status: 'ok',
    entries: rows.map(function (row) {
      return {
        receipt: receiptOf(row),
        names: getParticipantNames(row),
        institute: String(row['Institute']).trim()
      };
    }),
    receipts: ranking ? ranking.receipts : {},
    savedBy: ranking ? ranking.savedBy : '',
    savedAt: ranking ? ranking.savedAt : ''
  };
}

/**
 * Saves a teacher's ranking, replacing the event's earlier one.
 * params: event, name, password, and a receipt number (or blank) under each rank's name.
 */
function saveEventRankings(params) {
  var eventTitle = params.event || '';
  var rows = getEventReportRows(eventTitle, params.name || '', params.password || '');
  if (rows === null) return { status: 'error', message: 'unauthorized' };

  var receipts = RANKS.map(function (rank) { return String(params[rank] || '').trim(); });
  var problem = findRankingProblem(receipts, rows);
  if (problem) return { status: 'error', message: problem };

  // The lock stops two teachers of one event from each adding a row for it.
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = getOrCreateEventRankingsSheet();
    var existing = findRanking(sheet, eventTitle);
    var savedAt = Utilities.formatDate(
      new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'dd MMM yyyy, HH:mm');
    var values = [eventTitle].concat(receipts, [params.name, savedAt]);
    sheet.getRange(existing ? existing.sheetRow : sheet.getLastRow() + 1, 1, 1, values.length)
      .setNumberFormat('@') // plain text, so a receipt such as "001" keeps its zeros
      .setValues([values]);
    SpreadsheetApp.flush(); // write before the lock is released
    return { status: 'ok', saved: true, savedBy: params.name, savedAt: savedAt };
  } finally {
    lock.releaseLock();
  }
}

/** Returns a message for the teacher, or '' if the ranking can be saved. */
function findRankingProblem(receipts, eventRows) {
  var chosen = receipts.filter(Boolean);
  for (var i = 0; i < chosen.length; i++) {
    if (chosen.indexOf(chosen[i]) !== i) return 'Receipt ' + chosen[i] + ' is chosen for more than one rank.';
    var count = countReceipt(eventRows, chosen[i]);
    if (count === 0) return 'Receipt ' + chosen[i] + ' is not registered for this event.';
    if (count > 1) return 'Receipt ' + chosen[i] + ' is used by more than one registration. Ask your admin to correct the sheet.';
  }
  return '';
}

function countReceipt(rows, receipt) {
  return rows.filter(function (row) { return receiptOf(row) === receipt; }).length;
}

/* ---------------- Certificate verification QR ----------------
   Each certificate's QR opens verify.html with the participant's details
   and a signature. Only this script can create or check a signature,
   because the key stays in Script Properties.

   The key is created automatically the first time certificates are made.
   Do NOT delete the CERTIFICATE_SIGNING_KEY property: every certificate
   already issued would stop verifying.
   -------------------------------------------------------------- */

var CERTIFICATE_KEY_PROPERTY = 'CERTIFICATE_SIGNING_KEY';
var CERTIFICATE_SIGNATURE_BYTES = 16;

/**
 * Signs one certificate per student in a registration, so a team of two gets two.
 * Names come from the Registrations sheet, never from the browser, so a valid
 * QR cannot be requested for someone who did not register.
 * rank is given only for ranking certificates.
 */
function createStudentCertificates(row, eventTitle, key, rank) {
  return getParticipantNames(row).map(function (name, i) {
    var certificate = {
      name: name,
      institute: String(row['Institute']).trim(),
      event: eventTitle,
      receipt: receiptOf(row),
      branch: String(row['Branch']).trim(),
      // The sheet holds only the registrant's enrollment number, not the team members'.
      enrollment: i === 0 ? String(row['Enrollment No']).trim() : ''
    };
    if (rank) certificate.rank = rank;
    certificate.signature = signCertificate(certificate, key);
    return certificate;
  });
}

/** Day of registration as yyyy-MM-dd in the sheet's time zone, or '' if the timestamp is not a date. */
function getRegistrationDate(row, timeZone) {
  var timestamp = new Date(row['Timestamp']);
  return isNaN(timestamp.getTime()) ? '' : Utilities.formatDate(timestamp, timeZone, 'yyyy-MM-dd');
}

/**
 * Signs a certificate for every participant of every event.
 * Rows with only a name or only an event are reported by row number, not signed.
 */
function issueParticipantCertificates() {
  var key = getOrCreateCertificateKey();
  var timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  var certificates = [];
  var incompleteRows = [];

  getRegistrationRows().forEach(function (row, i) {
    var event = String(row['Event']).trim();
    var hasName = getParticipantNames(row).length > 0;
    if (!event && !hasName) return;
    if (!event || !hasName) {
      incompleteRows.push(i + 2); // sheet rows start at 1, and row 1 is the header
      return;
    }
    var registeredOn = getRegistrationDate(row, timeZone);
    createStudentCertificates(row, event, key).forEach(function (certificate) {
      certificate.registeredOn = registeredOn; // only for grouping in admin.html, so it is not signed
      certificates.push(certificate);
    });
  });

  return {
    status: 'ok',
    certificates: certificates,
    incompleteRows: incompleteRows,
    sheetUrl: getSheetUrl(getRegistrationsSheet())
  };
}

// Printed on the certificate and covered by its signature.
var STUDENT_COORDINATOR_ROLE = 'Student Coordinator';

/**
 * Signs one certificate per filled row of the EventStudentCoordinators sheet.
 * Rows with only a name or only an event are reported by row number, not signed.
 */
function issueStudentCoordinatorCertificates() {
  var sheet = getOrCreateEventStudentCoordinatorsSheet();
  // Display values keep enrollment numbers exactly as they look in the sheet.
  var data = sheet.getDataRange().getDisplayValues();
  var headers = data[0].map(function (header) { return header.trim(); });
  var missing = EVENT_STUDENT_COORDINATOR_HEADERS.filter(function (header) {
    return headers.indexOf(header) === -1;
  });
  if (missing.length > 0) {
    return {
      status: 'error',
      message: 'The ' + EVENT_STUDENT_COORDINATORS_SHEET + ' sheet is missing these columns in row 1: ' + missing.join(', ')
    };
  }

  var key = getOrCreateCertificateKey();
  var certificates = [];
  var incompleteRows = [];
  data.slice(1).forEach(function (row, i) {
    var cell = function (header) { return row[headers.indexOf(header)].trim(); };
    var name = cell('Name');
    var event = cell('Event');
    if (!name && !event) return;
    if (!name || !event) {
      incompleteRows.push(i + 2); // sheet rows start at 1, and row 1 is the header
      return;
    }

    var certificate = {
      name: name,
      event: event,
      role: STUDENT_COORDINATOR_ROLE,
      enrollment: cell('Enrollment No'),
      branch: cell('Branch'),
      semester: cell('Semester')
    };
    certificate.signature = signCertificate(certificate, key);
    certificates.push(certificate);
  });

  return {
    status: 'ok',
    certificates: certificates,
    incompleteRows: incompleteRows,
    sheetUrl: getSheetUrl(sheet)
  };
}

/**
 * Signs one certificate for each student in a ranked entry, so a team of two gets two.
 * A saved rank whose registration cannot be identified is reported, not signed.
 */
function issueRankingCertificates() {
  var sheet = getOrCreateEventRankingsSheet();
  var registrations = getRegistrationRows();
  var key = getOrCreateCertificateKey();
  var certificates = [];
  var problems = [];

  readRankings(sheet).forEach(function (ranking) {
    var eventRows = filterRowsByEvent(registrations, ranking.event);
    RANKS.forEach(function (rank) {
      var receipt = ranking.receipts[rank];
      if (!receipt) return;
      if (countReceipt(eventRows, receipt) !== 1) {
        problems.push(ranking.event + ', ' + rank + ' (receipt ' + receipt + ')');
        return;
      }

      var row = eventRows.find(function (r) { return receiptOf(r) === receipt; });
      certificates = certificates.concat(createStudentCertificates(row, ranking.event, key, rank));
    });
  });

  return {
    status: 'ok',
    certificates: certificates,
    problems: problems,
    sheetUrl: getSheetUrl(sheet)
  };
}

function getSheetUrl(sheet) {
  return SpreadsheetApp.getActiveSpreadsheet().getUrl() + '#gid=' + sheet.getSheetId();
}

/** Public check used by verify.html. */
function isGenuineCertificate(certificate, signature) {
  var key = PropertiesService.getScriptProperties().getProperty(CERTIFICATE_KEY_PROPERTY);
  if (!key) return false; // no certificate has been issued yet
  return signature === signCertificate(certificate, key);
}

/** Registrant first, then team members. Must match participantNames() in coordinator.html. */
function getParticipantNames(row) {
  return [row['Full Name']]
    .concat(String(row['Team Members']).split('\n'))
    .map(function (name) { return String(name).trim(); })
    .filter(Boolean);
}

function signCertificate(certificate, key) {
  // A JSON array keeps the fields separate, so text cannot be moved from one to another.
  var fields = [
    certificate.name, certificate.institute || '', certificate.event, certificate.receipt || ''
  ];
  // Added only when present, so certificates issued before roles and ranks existed stay valid.
  // A rank keeps its own position, so a role can never pass as a rank.
  if (certificate.role || certificate.rank) fields.push(certificate.role || '');
  if (certificate.rank) fields.push(certificate.rank);
  var digest = Utilities.computeHmacSha256Signature(JSON.stringify(fields), key, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(digest.slice(0, CERTIFICATE_SIGNATURE_BYTES)).replace(/=+$/, '');
}

function getOrCreateCertificateKey() {
  // The lock stops two requests from creating different keys at the same moment.
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var properties = PropertiesService.getScriptProperties();
    var key = properties.getProperty(CERTIFICATE_KEY_PROPERTY);
    if (!key) {
      key = Utilities.getUuid() + Utilities.getUuid();
      properties.setProperty(CERTIFICATE_KEY_PROPERTY, key);
    }
    return key;
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- Web app requests ---------------- */

function doGet(e) {
  var ADMIN_KEY = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  var result;

  if (e.parameter.action === 'list') {
    if (e.parameter.key === ADMIN_KEY) {
      result = { status: 'ok', rows: getRegistrationRows() };
    } else {
      result = { status: 'error', message: 'unauthorized' };
    }
  } else if (e.parameter.action === 'receipts') {
    result = { status: 'ok', receipts: getAvailableReceipts(e.parameter.coordinator || '') };
  } else if (e.parameter.action === 'myStats') {
    var stats = getStudentStats(e.parameter.name || '', e.parameter.password || '');
    result = (stats === null)
      ? { status: 'error', message: 'unauthorized' }
      : {
          status: 'ok',
          totalRegistrations: stats.totalRegistrations,
          amountCollected: stats.amountCollected,
          eventCounts: stats.eventCounts,
          receiptsAllocated: stats.receiptsAllocated,
          receiptsRemaining: stats.receiptsRemaining
        };
  } else if (e.parameter.action === 'coordinatorUsage') {
    if (e.parameter.key === ADMIN_KEY) {
      result = { status: 'ok', coordinators: getCoordinatorUsage() };
    } else {
      result = { status: 'error', message: 'unauthorized' };
    }
  } else if (e.parameter.action === 'studentNames') {
    result = { status: 'ok', coordinators: getStudentCoordinatorNames() };
  } else if (e.parameter.action === 'teacherNames') {
    result = { status: 'ok', coordinators: getTeacherCoordinatorNames() };
  } else if (e.parameter.action === 'studentLogin') {
    result = studentLogin(e.parameter.name || '', e.parameter.password || '');
  } else if (e.parameter.action === 'teacherLogin') {
    result = teacherLogin(e.parameter.name || '', e.parameter.password || '');
  } else if (e.parameter.action === 'eventReport') {
    var rows2 = getEventReportRows(e.parameter.event || '', e.parameter.name || '', e.parameter.password || '');
    result = (rows2 === null)
      ? { status: 'error', message: 'unauthorized' }
      : { status: 'ok', rows: rows2 };
  } else if (e.parameter.action === 'participantCertificates') {
    result = (ADMIN_KEY && e.parameter.key === ADMIN_KEY)
      ? issueParticipantCertificates()
      : { status: 'error', message: 'unauthorized' };
  } else if (e.parameter.action === 'studentCoordinatorCertificates') {
    result = (ADMIN_KEY && e.parameter.key === ADMIN_KEY)
      ? issueStudentCoordinatorCertificates()
      : { status: 'error', message: 'unauthorized' };
  } else if (e.parameter.action === 'eventRankings') {
    result = getEventRankings(e.parameter.event || '', e.parameter.name || '', e.parameter.password || '');
  } else if (e.parameter.action === 'rankingCertificates') {
    result = (ADMIN_KEY && e.parameter.key === ADMIN_KEY)
      ? issueRankingCertificates()
      : { status: 'error', message: 'unauthorized' };
  } else if (e.parameter.action === 'verifyCertificate') {
    var claimed = {
      name: e.parameter.name || '',
      institute: e.parameter.institute || '',
      event: e.parameter.event || '',
      receipt: e.parameter.receipt || '',
      role: e.parameter.role || '',
      rank: e.parameter.rank || ''
    };
    result = { status: 'ok', valid: isGenuineCertificate(claimed, e.parameter.signature || '') };
  } else {
    result = { status: 'ok', message: 'Technostream backend is live.' };
  }

  if (e.parameter.callback) {
    return ContentService
      .createTextOutput(e.parameter.callback + '(' + JSON.stringify(result) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}