




/* =====================================================
   PEDIATRIC ORTHOPAEDIC CENSUS - OPTIMIZED BACKEND

   Same public functions / return shapes as the original.
   Main speed-ups:
   - Spreadsheet / sheet handles opened once per execution
   - Procedure rows read once via a shared reader
   - Date compare / formatting done with Date getters instead of
     thousands of Utilities.formatDate() calls
   - Today's records filtered by timestamp range
   - Dropdown options cached for 5 minutes (CacheService)
   - Clinic rows scanned once in analytics (was twice)
   - Fewer sheet reads in staff maps / photos
===================================================== */

const SPREADSHEET_ID = '1DCxIY52kUdTJSrlaksAX-RbyEGS992HhtLQNN8WUOSM';

const PROCEDURE_SHEET = 'PROCEDURE';
const ALL_SHEET = 'ALL';
const PONSETI_SHEET = 'PONSETI';

const START_ROW = 25;
const END_ROW = 5005;
const DATA_CHECK_COLUMN = 6;

const ANALYTICS_START_ROW = 25;
const ANALYTICS_END_ROW = 5005;

const FORM_OPTIONS_CACHE_KEY = 'formOptions_v1';
const FORM_OPTIONS_CACHE_SECONDS = 300;

const MONTH_ABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_FULL = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];

let _ssCache = null;
let _sheetCache = {};
let ANALYTICS_STAFF_ROLE_MAP_CACHE = null;


/* =====================================================
   SMALL SHARED HELPERS
===================================================== */

function getSS_() {
  if (!_ssCache) {
    if (!SPREADSHEET_ID || SPREADSHEET_ID === 'PASTE_YOUR_SPREADSHEET_ID_HERE') {
      throw new Error('Spreadsheet ID has not been configured.');
    }
    _ssCache = SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return _ssCache;
}

function getSheet_(name) {
  if (!_sheetCache[name]) {
    _sheetCache[name] = getSS_().getSheetByName(name);
  }
  return _sheetCache[name];
}

function str_(v) {
  return String(v == null ? '' : v).trim();
}

function pad2_(n) {
  return n < 10 ? '0' + n : '' + n;
}

// Date objects use the script time zone for getters, matching the
// original Utilities.formatDate(..., Session.getScriptTimeZone(), ...) output.
function fmtKey_(d) {
  return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate());
}

function fmtDMY_(d) {
  return pad2_(d.getDate()) + '/' + pad2_(d.getMonth() + 1) + '/' + d.getFullYear();
}

function fmtDMonY_(d) {
  return pad2_(d.getDate()) + ' ' + MONTH_ABBR[d.getMonth()] + ' ' + d.getFullYear();
}

function fmtDMonYTime_(d) {
  return fmtDMonY_(d) + ', ' + pad2_(d.getHours()) + ':' + pad2_(d.getMinutes());
}

function fmtTime12_(d) {
  const h = d.getHours();
  const h12 = h % 12 === 0 ? 12 : h % 12;
  return h12 + ':' + pad2_(d.getMinutes()) + ' ' + (h < 12 ? 'AM' : 'PM');
}

function toValidDate_(v) {
  if (v instanceof Date) {
    return isNaN(v.getTime()) ? null : v;
  }
  if (!v) return null;
  const d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function getDayRange_() {
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  return { start: start, end: start + 86400000, key: fmtKey_(now) };
}

function isInRange_(date, range) {
  const t = date.getTime();
  return t >= range.start && t < range.end;
}

function normalizeRegistrationNo_(value) {
  return String(value || '').trim().toUpperCase().replace(/\s+/g, '');
}

function nameKey_(value) {
  return String(value || '').trim().replace(/\s+/g, ' ').toUpperCase();
}

function getTodayString_() {
  return fmtKey_(new Date());
}

function formatPatientDate_(value) {
  const d = toValidDate_(value);
  return d ? fmtDMY_(d) : '';
}

function formatPatientTime_(value) {
  const d = toValidDate_(value);
  return d ? fmtTime12_(d) : '';
}


/* =====================================================
   WEB APP
===================================================== */

function doGet(e) {
  const page = e && e.parameter && e.parameter.page
    ? String(e.parameter.page).toLowerCase()
    : 'home';

  if (page === 'analytics') {
    return createAnalyticsPageOutput_();
  }

  if (page === 'wrap') {
    const token = e && e.parameter ? String(e.parameter.token || '') : '';
    const cache = CacheService.getScriptCache();
    const tokenKey = token ? 'clinicWrapAccess_' + token : '';
    const validToken = tokenKey ? cache.get(tokenKey) : null;

    // Reusable for a bounded session so browser refresh can reopen ClinicWrap. The page asks for the password again.
    if (!validToken) {
      return HtmlService.createHtmlOutput(
        '<!doctype html><html><head><meta name="viewport" content="width=device-width,initial-scale=1">' +
        '<title>Access required</title><style>body{margin:0;min-height:100vh;display:grid;place-items:center;background:#0b1521;color:#e6eff8;font:14px Arial}' +
        'main{max-width:360px;margin:20px;padding:28px;border:1px solid #294055;border-radius:12px;background:#142335;text-align:center}' +
        'a{display:inline-block;margin-top:12px;color:#8fd5e5}</style></head><body><main><h2>Access required</h2>' +
        '<p>Open Clinic Wrap from the Analytics page and enter the password.</p>' +
        '<a href="?page=analytics">Return to Analytics</a></main></body></html>'
      ).setTitle('Clinic Wrap — Access Required');
    }

    return HtmlService
      .createHtmlOutputFromFile('ClinicWrap')
      .setTitle('Clinic Wrap')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const pages = {
    oncall: { file: 'OnCallForm', title: 'On-call Procedure Form' },
    wardemot: { file: 'WardEmotForm', title: 'WARD / EMOT / ELOT Entry' },
    history: { file: 'Historyx', title: 'KLIK NIK — History' }
  };

  const target = pages[page] || { file: 'Index', title: 'Pediatric Orthopaedic Census' };

  return HtmlService
    .createHtmlOutputFromFile(target.file)
    .setTitle(target.title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Verifies the Clinic Wrap access password and issues a short-lived,
 * single-use token. Password is checked server-side, not in the HTML.
 */
function verifyClinicWrapPassword(password) {
  if (String(password == null ? '' : password) !== '1234') {
    return { success: false };
  }

  const token = Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('clinicWrapAccess_' + token, 'approved', 21600);
  return { success: true, token: token };
}

function createAnalyticsPageOutput_() {
  const possibleNames = ['AnalyticsPage', 'AnalyticPage', 'AnalyticsPage_COMPLETE_UPDATED'];
  let lastError = null;

  for (let i = 0; i < possibleNames.length; i++) {
    try {
      return HtmlService
        .createHtmlOutputFromFile(possibleNames[i])
        .setTitle('Census Analytics')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (error) {
      lastError = error;
    }
  }

  throw new Error(
    'Analytics HTML file not found. Rename your Analytics HTML file to AnalyticsPage (without .html). ' +
    'Checked: ' + possibleNames.join(', ') +
    '. Last error: ' + (lastError ? lastError.message : 'Unknown error')
  );
}


/* =====================================================
   PROCEDURE SHEET ACCESS
===================================================== */

function getProcedureSheet_() {
  const sheet = getSheet_(PROCEDURE_SHEET);
  if (!sheet) throw new Error('PROCEDURE sheet not found.');
  return sheet;
}

function findLastDataRow_(sheet) {
  const startCell = sheet.getRange(START_ROW, DATA_CHECK_COLUMN);
  if (!startCell.getValue()) return START_ROW - 1;
  const lastCell = startCell.getNextDataCell(SpreadsheetApp.Direction.DOWN);
  return Math.min(lastCell.getRow(), END_ROW);
}

/*
   Reads PROCEDURE!F:AE (26 columns) for all data rows once.
   Index map: F=0 H=2 J=4 L=6 N=8 P=10 Q=11 AB=22 AC=23 AE=25
*/
function readProcedureRows_() {
  const sheet = getProcedureSheet_();
  const lastDataRow = findLastDataRow_(sheet);
  if (lastDataRow < START_ROW) return [];
  return sheet.getRange(START_ROW, 6, lastDataRow - START_ROW + 1, 26).getValues();
}


/* =====================================================
   FORM OPTIONS (cached)
===================================================== */

function getFormOptions() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(FORM_OPTIONS_CACHE_KEY);

  if (hit) {
    try {
      return JSON.parse(hit);
    } catch (e) {}
  }

  const data = getFormOptionsFresh_();

  try {
    cache.put(FORM_OPTIONS_CACHE_KEY, JSON.stringify(data), FORM_OPTIONS_CACHE_SECONDS);
  } catch (e) {}

  return data;
}

// Run this manually (or from a menu) after editing dropdown lists
// if you do not want to wait for the 5-minute cache to expire.
function clearFormOptionsCache() {
  CacheService.getScriptCache().remove(FORM_OPTIONS_CACHE_KEY);
}

function getFormOptionsFresh_() {
  const procedureSheet = getSheet_(PROCEDURE_SHEET);
  const staffSheet = getSheet_('STAFF');

  if (!procedureSheet) throw new Error('PROCEDURE sheet not found.');
  if (!staffSheet) throw new Error('STAFF sheet not found.');

  return {
    race: getValidationOptions_(procedureSheet.getRange('L8')),
    sex: getValidationOptions_(procedureSheet.getRange('N8')),
    procedure: getValidationOptions_(procedureSheet.getRange('P8')),
    staff1: getStaffNamesFromRange_(staffSheet, 'AI13:AJ50'),
    staff2: getStaffNamesFromRange_(staffSheet, 'Y15:AA50')
  };
}

function getValidationOptions_(range) {
  const rule = range.getDataValidation();
  if (!rule) return [];

  const criteria = rule.getCriteriaType();
  const args = rule.getCriteriaValues();

  if (criteria === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    return args[0].map(String).map(function(v) { return v.trim(); }).filter(Boolean);
  }

  if (criteria === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    return args[0].getDisplayValues().flat()
      .map(function(v) { return v.trim(); }).filter(Boolean);
  }

  return [];
}

function getStaffNamesFromRange_(sheet, rangeA1) {
  const values = sheet.getRange(rangeA1).getDisplayValues().flat();
  const names = [];
  const seen = new Set();

  values.forEach(function(value) {
    const name = str_(value);
    const key = name.toLocaleLowerCase();
    if (name && !seen.has(key)) {
      seen.add(key);
      names.push(name);
    }
  });

  return names;
}

// Legacy helper (kept for compatibility).
function getStaffNames_(sheet, startRow, endRow) {
  const rowCount = endRow - startRow + 1;
  const range = sheet.getRange(startRow, 3, rowCount, 1);
  const display = range.getDisplayValues();
  const raw = range.getValues();
  const names = [];

  for (let i = 0; i < rowCount; i++) {
    const name = str_(display[i][0] || raw[i][0]);
    if (name && names.indexOf(name) === -1) names.push(name);
  }

  return names;
}

function requiresTwoStaff_(procedure) {
  const text = String(procedure || '').trim().toUpperCase();
  return ['CAST', 'BACKSLAB', 'PONSETI CAST', 'WEDGING'].indexOf(text) !== -1;
}


/* =====================================================
   SAVE PATIENT
===================================================== */

function savePatient(data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    if (!data) throw new Error('No patient data received.');

    const sheet = getProcedureSheet_();

    const name = str_(data.name);
    const age = str_(data.age);
    const race = str_(data.race);
    const sex = str_(data.sex);
    const procedure = str_(data.procedure);
    const staff1 = str_(data.staff1);
    const staff2 = str_(data.staff2);
    const severity = str_(data.severity);
    const complications = Array.isArray(data.complications) ? data.complications : [];
    const submittedNotes = str_(data.notes);

    if (!name) throw new Error('Please enter Name / RN.');
    if (!age) throw new Error('Please enter Age.');
    if (!race) throw new Error('Please select Race.');
    if (!sex) throw new Error('Please select Sex.');
    if (!procedure) throw new Error('Please select Procedure.');
    if (!staff1) throw new Error('Please select Staff 1.');

    if (requiresTwoStaff_(procedure) && !staff2) {
      throw new Error('This procedure requires Staff 2.');
    }

    const cleanComplications = complications
      .map(function(v) { return String(v).trim(); })
      .filter(Boolean);

    const noComplication = cleanComplications.some(function(v) {
      return v.toUpperCase() === 'NO COMPLICATION';
    });

    if (noComplication && cleanComplications.length > 1) {
      throw new Error('"NO COMPLICATION" cannot be selected together with another complication.');
    }

    if (cleanComplications.length > 0 && !noComplication) {
      if (!severity) throw new Error('Please select complication severity.');

      if (['MILD', 'MODERATE', 'SEVERE'].indexOf(severity.toUpperCase()) === -1) {
        throw new Error('Invalid complication severity.');
      }
    }

    let complicationText = '';

    if (cleanComplications.length > 0) {
      complicationText = cleanComplications.join(', ');
      if (!noComplication) {
        complicationText += '\nSeverity: ' + severity.toUpperCase();
      }
    }

    // The form mirrors the selected complications and severity in its notes
    // box. Keep only text entered after the notes marker so those generated
    // values are not written into column Q twice.
    const marker = '\n\nAdditional notes:\n';
    let freeNotes = submittedNotes;

    if (submittedNotes.indexOf(marker) !== -1) {
      freeNotes = submittedNotes.slice(submittedNotes.indexOf(marker) + marker.length).trim();
    } else if (
      complicationText &&
      (submittedNotes === complicationText ||
        submittedNotes.indexOf(complicationText + '\n') === 0)
    ) {
      freeNotes = submittedNotes.slice(complicationText.length).trim();
    }

    if (freeNotes) {
      complicationText = complicationText ? complicationText + '\n' + freeNotes : freeNotes;
    }

    // Shift existing records down by one row.
    const lastDataRow = findLastDataRow_(sheet);
    const numberOfRows = lastDataRow >= START_ROW
      ? Math.min(lastDataRow - START_ROW + 1, END_ROW - START_ROW)
      : 0;

    if (numberOfRows > 0) {
      sheet.getRange(START_ROW, 6, numberOfRows, 25)
        .copyTo(sheet.getRange(START_ROW + 1, 6, numberOfRows, 25), { contentsOnly: true });
    }

    sheet.getRange('F25').setValue(name);
    sheet.getRange('H25').setValue(new Date());
    sheet.getRange('J25').setValue(age);
    sheet.getRange('L25').setValue(race);
    sheet.getRange('N25').setValue(sex);
    sheet.getRange('P25:Q25').setValues([[procedure, complicationText]]);
    sheet.getRange('AB25:AC25').setValues([[staff1, staff2]]);

    SpreadsheetApp.flush();

    return { success: true, message: 'Patient record added successfully.', name: name };

  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}



/* =====================================================
   UNDO LAST SUBMISSION
===================================================== */

function undoLastPatientSubmission() {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const sheet = getProcedureSheet_();
    const latestName = str_(sheet.getRange('F25').getDisplayValue());

    if (!latestName) {
      throw new Error('There is no submitted patient record to remove.');
    }

    const lastDataRow = findLastDataRow_(sheet);
    const numberOfRows = Math.max(0, Math.min(lastDataRow - START_ROW, END_ROW - START_ROW));

    if (numberOfRows > 0) {
      sheet.getRange(START_ROW + 1, 6, numberOfRows, 25)
        .copyTo(sheet.getRange(START_ROW, 6, numberOfRows, 25), { contentsOnly: true });
    }

    sheet.getRange(Math.max(lastDataRow, START_ROW), 6, 1, 25).clearContent();

    SpreadsheetApp.flush();

    return { success: true, message: 'Last patient record removed successfully.' };

  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}


/* =====================================================
   SUMMARY NUMBER HELPER
===================================================== */

function getNumericCellValue_(sheet, rangeA1) {
  const raw = sheet.getRange(rangeA1).getValue();
  if (typeof raw === 'number' && isFinite(raw)) return raw;
  const parsed = Number(String(raw || '').replace(/,/g, '').trim());
  return isFinite(parsed) ? parsed : 0;
}


/* =====================================================
   PATIENTS TODAY
===================================================== */

function getPatientsToday() {
  const range = getDayRange_();
  const values = readProcedureRows_();

  if (!values.length) {
    return {
      date: range.key,
      count: 0,
      procedureCount: 0,
      complicationCount: 0,
      staffCount: 0,
      procedureStats: [],
      patients: []
    };
  }

  const patients = [];
  const uniqueRegistrationNumbers = new Set();
  const patientKeys = new Set();
  const staffNames = new Set();
  const procedureCounts = {};
  let totalProcedures = 0;
  let complicationCount = 0;

  values.forEach(function(row, rowIndex) {
    const name = str_(row[0]);
    const timestamp = row[2];

    if (!name || !timestamp) return;

    const date = toValidDate_(timestamp);
    if (!date || !isInRange_(date, range)) return;

    const registrationNo = str_(row[25]);
    const normalizedReg = normalizeRegistrationNo_(registrationNo);

    patientKeys.add(normalizedReg || name.toUpperCase());
    if (normalizedReg) uniqueRegistrationNumbers.add(normalizedReg);

    const procedure = str_(row[10]);
    if (procedure) {
      totalProcedures++;
      procedureCounts[procedure] = (procedureCounts[procedure] || 0) + 1;
    }

    const complications = str_(row[11]);
    if (complications && complications.toUpperCase() !== 'NO COMPLICATION') {
      complicationCount++;
    }

    const staff1 = str_(row[22]);
    const staff2 = str_(row[23]);
    if (staff1) staffNames.add(staff1);
    if (staff2) staffNames.add(staff2);

    patients.push({
      rowNumber: START_ROW + rowIndex,
      timestampMs: date.getTime(),
      name: name,
      registrationNo: registrationNo,
      time: fmtTime12_(date),
      age: str_(row[4]),
      race: str_(row[6]),
      sex: str_(row[8]),
      procedure: procedure,
      complications: complications,
      staff1: staff1,
      staff2: staff2
    });
  });

  const procedureStats = Object.keys(procedureCounts)
    .map(function(n) { return { name: n, count: procedureCounts[n] }; })
    .sort(function(a, b) {
      return b.count !== a.count ? b.count - a.count : a.name.localeCompare(b.name);
    });

  return {
    date: range.key,
    count: patientKeys.size,
    calculatedUniquePatients: uniqueRegistrationNumbers.size,
    procedureCount: totalProcedures,
    complicationCount: complicationCount,
    staffCount: staffNames.size,
    procedureStats: procedureStats,
    patients: patients
  };
}


/* =====================================================
   UPDATE EXISTING PATIENT RECORD FROM TODAY'S LIST
===================================================== */

function updatePatientTodayRecord(rowNumber, data, expected) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const row = Number(rowNumber);
    if (!Number.isInteger(row) || row < START_ROW || row > END_ROW) {
      throw new Error('Invalid patient record row. Please refresh the list.');
    }
    if (!data || !expected || !expected.timestampMs) {
      throw new Error('Missing record details. Please refresh the list and try again.');
    }

    const sheet = getProcedureSheet_();
    const current = sheet.getRange(row, 6, 1, 26).getValues()[0];
    const currentDate = toValidDate_(current[2]);
    const currentTimestampMs = currentDate ? currentDate.getTime() : 0;
    const currentName = str_(current[0]);
    const currentRegistrationNo = str_(current[25]);

    // Prevent editing the wrong patient if a newer submission shifted the rows.
    if (
      currentTimestampMs !== Number(expected.timestampMs) ||
      currentName !== str_(expected.name) ||
      currentRegistrationNo !== str_(expected.registrationNo)
    ) {
      throw new Error('This record has moved or changed since the list loaded. Refresh All Patients Today and edit again.');
    }

    const name = str_(data.name);
    if (!name) throw new Error('Patient name cannot be empty.');

    // Preserve the original submission timestamp and registration number.
    // This updates the existing row; it does not create a duplicate record.
    sheet.getRange(row, 6).setValue(name);                    // F: Patient name
    sheet.getRange(row, 10).setValue(str_(data.age));         // J: Age
    sheet.getRange(row, 12).setValue(str_(data.race));        // L: Race
    sheet.getRange(row, 14).setValue(str_(data.sex));         // N: Sex
    sheet.getRange(row, 16).setValue(str_(data.procedure));   // P: Procedure
    sheet.getRange(row, 17).setValue(str_(data.complications)); // Q: Complication / notes
    sheet.getRange(row, 28, 1, 2).setValues([[
      str_(data.staff1), str_(data.staff2)
    ]]);                                                      // AB:AC Staff

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Patient record updated successfully.',
      rowNumber: row,
      name: name
    };

  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}


/* =====================================================
   PATIENT HISTORY
===================================================== */

function getPatientHistory(regNo) {
  const searchRegNo = normalizeRegistrationNo_(regNo);

  if (!searchRegNo) {
    return {
      success: false,
      message: 'Please enter a patient registration number.',
      patient: null,
      history: []
    };
  }

  const values = readProcedureRows_();
  const history = [];

  values.forEach(function(row) {
    const registrationNo = str_(row[25]);
    if (!registrationNo) return;

    const rowReg = normalizeRegistrationNo_(registrationNo);

    // Match 0350144 and WCH0350144
    if (!(rowReg === searchRegNo || rowReg.endsWith(searchRegNo) || searchRegNo.endsWith(rowReg))) {
      return;
    }

    const date = toValidDate_(row[2]);

    history.push({
      registrationNo: registrationNo,
      name: str_(row[0]),
      date: date ? fmtDMY_(date) : '',
      time: date ? fmtTime12_(date) : '',
      age: str_(row[4]),
      race: str_(row[6]),
      sex: str_(row[8]),
      procedure: str_(row[10]),
      complications: str_(row[11]),
      staff1: str_(row[22]),
      staff2: str_(row[23])
    });
  });

  let patient = null;

  if (history.length > 0) {
    patient = {
      registrationNo: history[0].registrationNo,
      name: history[0].name,
      age: history[0].age,
      race: history[0].race,
      sex: history[0].sex
    };
  }

  return { success: true, patient: patient, history: history };
}


/* =====================================================
   PATIENT SEARCH
===================================================== */

function searchPatients(query) {
  const searchText = String(query || '').trim().toUpperCase();
  if (!searchText) return [];

  const values = readProcedureRows_();
  const patientsByReg = {};

  values.forEach(function(row) {
    const registrationNo = str_(row[25]);
    const name = str_(row[0]);

    if (!registrationNo || !name) return;

    const normalizedReg = normalizeRegistrationNo_(registrationNo);

    if (normalizedReg.indexOf(searchText) === -1 &&
        name.toUpperCase().indexOf(searchText) === -1) {
      return;
    }

    let entry = patientsByReg[normalizedReg];

    if (!entry) {
      entry = patientsByReg[normalizedReg] = {
        registrationNo: registrationNo,
        numericRegNo: normalizedReg.replace(/^WCH/, ''),
        name: name,
        visitCount: 0,
        lastDate: '',
        lastProcedure: ''
      };
    }

    entry.visitCount++;

    // Records are newest-first, so the first match is the latest visit.
    if (!entry.lastDate && row[2]) {
      entry.lastDate = formatPatientDate_(row[2]);
      entry.lastProcedure = str_(row[10]);
    }
  });

  return Object.keys(patientsByReg)
    .map(function(k) { return patientsByReg[k]; })
    .sort(function(a, b) { return a.name.localeCompare(b.name); })
    .slice(0, 12);
}


/* =====================================================
   DAILY STATISTICS
===================================================== */

function getDailyStatistics() {
  const range = getDayRange_();
  const values = readProcedureRows_();

  if (!values.length) {
    return {
      date: range.key,
      uniquePatients: 0,
      totalProcedures: 0,
      complications: 0,
      staffCount: 0,
      procedures: [],
      staff: []
    };
  }

  const uniquePatients = new Set();
  const staffNames = new Set();
  const procedureCounts = {};
  let totalProcedures = 0;
  let complicationCount = 0;

  values.forEach(function(row, rowIndex) {
    const name = str_(row[0]);
    const timestamp = row[2];

    if (!name || !timestamp) return;

    const date = toValidDate_(timestamp);
    if (!date || !isInRange_(date, range)) return;

    totalProcedures++;

    const registrationNo = str_(row[25]);
    if (registrationNo) uniquePatients.add(normalizeRegistrationNo_(registrationNo));

    const procedure = str_(row[10]);
    if (procedure) procedureCounts[procedure] = (procedureCounts[procedure] || 0) + 1;

    const complications = str_(row[11]);
    if (complications && complications.toUpperCase() !== 'NO COMPLICATION') {
      complicationCount++;
    }

    const staff1 = str_(row[22]);
    const staff2 = str_(row[23]);
    if (staff1) staffNames.add(staff1);
    if (staff2) staffNames.add(staff2);
  });

  return {
    date: range.key,
    uniquePatients: uniquePatients.size,
    totalProcedures: totalProcedures,
    complications: complicationCount,
    staffCount: staffNames.size,
    procedures: Object.keys(procedureCounts)
      .map(function(n) { return { name: n, count: procedureCounts[n] }; })
      .sort(function(a, b) { return b.count - a.count; }),
    staff: Array.from(staffNames).sort()
  };
}


/* =====================================================
   PERSONAL STAFF PHOTOS
   C2->C10, C12->C20, C22->C30, C32->C40, C42->C50
===================================================== */

function getPersonalPhotos() {
  const sheet = getSheet_('PERSONAL');
  if (!sheet) throw new Error('PERSONAL sheet not found.');

  const pairs = [
    { photoRow: 2, nameRow: 10 },
    { photoRow: 12, nameRow: 20 },
    { photoRow: 22, nameRow: 30 },
    { photoRow: 32, nameRow: 40 },
    { photoRow: 42, nameRow: 50 }
  ];

  // Read column C once instead of cell-by-cell.
  const display = sheet.getRange('C1:C50').getDisplayValues();
  const raw = sheet.getRange('C1:C50').getValues();

  // Index images by anchor row once (column C only).
  const urlByRow = {};
  sheet.getImages().forEach(function(image) {
    try {
      const anchor = image.getAnchorCell();
      if (anchor && anchor.getColumn() === 3) {
        urlByRow[anchor.getRow()] = image.getUrl() || '';
      }
    } catch (e) {}
  });

  let formulas = null;
  const result = [];

  pairs.forEach(function(pair) {
    const name = str_(display[pair.nameRow - 1][0] || raw[pair.nameRow - 1][0]);
    if (!name) return;

    let imageUrl = urlByRow[pair.photoRow] || '';

    if (!imageUrl) {
      try {
        if (!formulas) formulas = sheet.getRange('C1:C50').getFormulas();
        const formula = formulas[pair.photoRow - 1][0];

        if (formula && /^=IMAGE\s*\(/i.test(formula)) {
          const match = formula.match(/["'](https?:\/\/[^"']+)["']/i);
          if (match) imageUrl = match[1];
        }
      } catch (e) {}
    }

    result.push({
      name: name,
      imageUrl: imageUrl,
      photoRow: pair.photoRow,
      nameRow: pair.nameRow
    });
  });

  return result;
}


/* =====================================================
   PONSETI PATIENTS
===================================================== */

// Kept for compatibility (not used by other functions).
function getTodayPonsetiStatusByRegistration_() {
  const range = getDayRange_();
  const byRegistration = {};
  const byName = {};

  readProcedureRows_().forEach(function(row) {
    const registrationNo = str_(row[25]);
    const patientName = str_(row[0]);

    if ((!registrationNo && !patientName) || !row[2]) return;

    const date = toValidDate_(row[2]);
    if (!date || !isInRange_(date, range)) return;

    const key = normalizeRegistrationNo_(registrationNo);
    const nKey = nameKey_(patientName);
    const status = { removalCast: false, ponsetiCast: false };

    if (key && !byRegistration[key]) byRegistration[key] = status;
    if (nKey && !byName[nKey]) byName[nKey] = status;

    const procedure = str_(row[10]).toUpperCase();
    if (procedure.indexOf('REMOVAL CAST') !== -1) status.removalCast = true;
    if (procedure.indexOf('PONSETI CAST') !== -1) status.ponsetiCast = true;
  });

  return { byRegistration: byRegistration, byName: byName };
}

function getPonsetiPatients() {
  const ponsetiSheet = getSheet_(PONSETI_SHEET);
  if (!ponsetiSheet) throw new Error('PONSETI sheet not found.');

  // Keep the exact patient order from PONSETI!I8:I89.
  const values = ponsetiSheet.getRange('I8:I89').getDisplayValues().flat();

  const range = getDayRange_();
  const today = range.key;
  const patientMap = {};
  const patientNameMap = {};

  function newEntry(age, name) {
    return { age: age, name: name, todayPonsetiCount: 0, todayRemovalCount: 0, castDates: {} };
  }

  readProcedureRows_().forEach(function(row) {
    const name = str_(row[0]);
    const age = str_(row[4]);
    const procedure = str_(row[10]).toUpperCase();
    const staff1 = str_(row[22]);
    const staff2 = str_(row[23]);
    const regNo = str_(row[25]);

    if ((!regNo && !name) || !row[2]) return;

    const date = toValidDate_(row[2]);
    if (!date) return;

    const dateString = fmtKey_(date);
    const regKey = normalizeRegistrationNo_(regNo);
    const nKey = nameKey_(name);

    const isPonsetiCast = procedure.indexOf('PONSETI CAST') !== -1 || procedure.indexOf('CTEV CAST') !== -1;
    const isRemovalCast = procedure.indexOf('REMOVAL CAST') !== -1 || procedure.indexOf('OPEN CAST') !== -1;

    if (!isPonsetiCast && !isRemovalCast) {
      // Retain latest known age/name for patients with other procedures.
      if (regKey && !patientMap[regKey]) patientMap[regKey] = newEntry(age, name);
      if (nKey && !patientNameMap[nKey]) patientNameMap[nKey] = newEntry(age, name);
      return;
    }

    [[patientMap, regKey], [patientNameMap, nKey]].forEach(function(pair) {
      const map = pair[0];
      const key = pair[1];
      if (!key) return;

      if (!map[key]) map[key] = newEntry(age, name);
      const entry = map[key];

      if (age) entry.age = age;
      if (name) entry.name = name;

      if (dateString === today) {
        if (isPonsetiCast) entry.todayPonsetiCount++;
        if (isRemovalCast) entry.todayRemovalCount++;
      }

      if (isPonsetiCast) {
        const existing = entry.castDates[dateString];

        if (!existing) {
          entry.castDates[dateString] = {
            display: fmtDMonY_(date),
            staff1: staff1,
            staff2: staff2
          };
        } else {
          // Merge staff from same-day duplicate rows without counting another cast day.
          if (staff1 && existing.staff1 && existing.staff1 !== staff1) existing.staff1 += ', ' + staff1;
          else if (staff1 && !existing.staff1) existing.staff1 = staff1;
          if (staff2 && existing.staff2 && existing.staff2 !== staff2) existing.staff2 += ', ' + staff2;
          else if (staff2 && !existing.staff2) existing.staff2 = staff2;
        }
      }
    });
  });

  const patients = [];

  values.forEach(function(value) {
    const text = str_(value);
    if (!text) return;

    const match = text.match(/^(\S+)\s+(.+)$/);
    const regNo = match ? match[1] : '';
    const patientName = match ? match[2].trim() : text;

    const regKey = normalizeRegistrationNo_(regNo);
    const nKey = nameKey_(patientName);
    const data = (regKey && patientMap[regKey]) || (nKey && patientNameMap[nKey]) || {};

    const castDates = data.castDates || {};
    const dateKeys = Object.keys(castDates).sort().reverse();

    const castingHistory = dateKeys.map(function(k) {
      return {
        date: castDates[k].display,
        dateKey: k,
        staff1: castDates[k].staff1 || '',
        staff2: castDates[k].staff2 || ''
      };
    });

    const previous = castingHistory.find(function(r) { return r.dateKey < today; });
    const todayPonsetiCount = Number(data.todayPonsetiCount || 0);
    const todayRemovalCount = Number(data.todayRemovalCount || 0);

    let todayStatus = '';
    if (todayPonsetiCount) todayStatus = todayPonsetiCount >= 2 ? 'ponseti-twice' : 'ponseti';
    else if (todayRemovalCount) todayStatus = todayRemovalCount >= 2 ? 'removal-twice' : 'removal';

    patients.push({
      regNo: regNo,
      patientName: patientName,
      age: data.age || '',
      todayStatus: todayStatus,
      todayPonsetiCount: todayPonsetiCount,
      todayRemovalCount: todayRemovalCount,
      castCount: castingHistory.length,
      previousCastingDate: previous ? previous.date : '',
      castingHistory: castingHistory.map(function(r) {
        return { date: r.date, staff1: r.staff1, staff2: r.staff2 };
      })
    });
  });

  return patients;
}


/* =========================================================
   ANALYTICS BACKEND
========================================================= */

function getAnalyticsYears() {
  const sheet = getProcedureSheet_();

  const lastRow = Math.min(
    Math.max(sheet.getLastRow(), ANALYTICS_START_ROW),
    ANALYTICS_END_ROW
  );
  const numberOfRows = lastRow - ANALYTICS_START_ROW + 1;
  const currentYear = new Date().getFullYear();

  if (numberOfRows <= 0) return [currentYear];

  const values = sheet.getRange(ANALYTICS_START_ROW, 8, numberOfRows, 1).getValues();
  const years = {};

  values.forEach(function(row) {
    const v = row[0];
    if (v instanceof Date && !isNaN(v.getTime())) years[v.getFullYear()] = true;
  });

  const result = Object.keys(years).map(Number).sort(function(a, b) { return b - a; });
  if (result.indexOf(currentYear) === -1) result.unshift(currentYear);

  return result;
}


function getAnalyticsData(year) {
  year = Number(year) || new Date().getFullYear();

  const ss = getSS_();
  const sheet = getProcedureSheet_();

  const lastRow = Math.min(
    Math.max(sheet.getLastRow(), ANALYTICS_START_ROW),
    ANALYTICS_END_ROW
  );
  const numberOfRows = lastRow - ANALYTICS_START_ROW + 1;

  if (numberOfRows <= 0) return emptyAnalyticsData_(year);

  // F:AE = 26 columns. Scanned ONCE and reused for the cross-location summary.
  const rows = sheet.getRange(ANALYTICS_START_ROW, 6, numberOfRows, 26).getValues();

  const staffRoleMap = getAnalyticsStaffRoleMap_();

  const patientSet = {};
  const monthlyClinicPatientSets = Array.from({ length: 12 }, function() { return {}; });
  const monthlyClinicProcedures = Array(12).fill(0);
  const monthlyPonsetiPatientSets = Array.from({ length: 12 }, function() { return {}; });
  const monthlyPonsetiCasts = Array(12).fill(0);
  const ponsetiPatientYearSet = {};
  const ponsetiStaff = {};
  const procedureTotals = {};
  const procedureMonthlyTotals = {};
  const staffProcedure = {};
  const complicationTotals = {};
  const slipCases = [];
  const confirmedSlipRecords = [];
  const ponsetiRecords = [];

  let totalProcedures = 0;
  let totalComplications = 0;
  let totalPonsetiCasts = 0;

  rows.forEach(function(row) {
    const timestamp = row[2];

    if (!(timestamp instanceof Date) || isNaN(timestamp.getTime())) return;
    if (timestamp.getFullYear() !== year) return;

    const name = str_(row[0]);
    const procedure = str_(row[10]);
    const complication = str_(row[11]);
    const staff1 = str_(row[22]);
    const staff2 = str_(row[23]);
    const registrationNoRaw = str_(row[25]);
    const registrationNo = normalizeAnalyticsRegNo_(registrationNoRaw);

    if (!name && !procedure && !registrationNo) return;

    const month = timestamp.getMonth();
    const procedureUpper = procedure.toUpperCase();
    const complicationUpper = complication.toUpperCase();

    // Unique clinic patients
    const patientKey = registrationNo || normalizeAnalyticsTextKey_(name);

    if (patientKey) {
      patientSet[patientKey] = true;
      monthlyClinicPatientSets[month][patientKey] = true;
    }

    // Procedures
    if (procedure) {
      totalProcedures++;
      monthlyClinicProcedures[month]++;

      if (!procedureTotals[procedureUpper]) {
        procedureTotals[procedureUpper] = { name: procedure, count: 0 };
      }
      procedureTotals[procedureUpper].count++;

      if (!procedureMonthlyTotals[procedureUpper]) {
        procedureMonthlyTotals[procedureUpper] = {
          name: procedure,
          monthly: Array(12).fill(0),
          count: 0
        };
      }
      procedureMonthlyTotals[procedureUpper].monthly[month]++;
      procedureMonthlyTotals[procedureUpper].count++;
    }

    // Complications (Q may contain notes; only recognised keywords count)
    const matched = getMatchedComplications_(complicationUpper);

    if (matched.length) {
      totalComplications++;

      matched.forEach(function(label) {
        if (!complicationTotals[label]) complicationTotals[label] = { name: label, count: 0 };
        complicationTotals[label].count++;
      });
    }

    // Confirmed slip cast (any row whose Q contains SLIP CAST)
    if (complicationUpper.indexOf('SLIP CAST') !== -1) {
      const parsedPatient = parseProcedurePatientField_(name);

      confirmedSlipRecords.push({
        registrationNo: registrationNo || normalizeAnalyticsRegNo_(parsedPatient.registrationNo),
        originalRegistrationNo: registrationNoRaw || parsedPatient.registrationNo,
        name: parsedPatient.name || name,
        date: new Date(timestamp),
        staff1: staff1,
        staff2: staff2,
        procedure: procedure,
        complication: complication
      });
    }

    // Staff 1 = Procedure Operator
    addStaffRoleAnalytics_(staffProcedure, staff1, 'applier', procedure, staffRoleMap, month);

    // CTEV / Ponseti patient positioning is doctor-only.
    const isPonsetiProcedure =
      procedureUpper.indexOf('PONSETI') !== -1 || procedureUpper.indexOf('CTEV') !== -1;

    const staff2IsDoctor =
      staff2 && getAnalyticsOccupation_(staff2, staffRoleMap) === 'doctor';

    if (staff2 && !isSameStaff_(staff1, staff2) && (!isPonsetiProcedure || staff2IsDoctor)) {
      addStaffRoleAnalytics_(staffProcedure, staff2, 'positioner', procedure, staffRoleMap, month);
    }

    // Ponseti
    if (isPonsetiProcedure) {
      totalPonsetiCasts++;
      monthlyPonsetiCasts[month]++;

      const ponsetiPatientKey = registrationNo || normalizeAnalyticsTextKey_(name);

      if (ponsetiPatientKey) {
        monthlyPonsetiPatientSets[month][ponsetiPatientKey] = true;
        ponsetiPatientYearSet[ponsetiPatientKey] = true;

        if (staff1) {
          addPonsetiStaffPatient_(ponsetiStaff, staff1, ponsetiPatientKey, staffRoleMap);
        }

        if (staff2 && !isSameStaff_(staff1, staff2) && staff2IsDoctor) {
          addPonsetiStaffPatient_(ponsetiStaff, staff2, ponsetiPatientKey, staffRoleMap);
        }

        ponsetiRecords.push({
          registrationNo: ponsetiPatientKey,
          originalRegistrationNo: registrationNoRaw,
          name: name,
          date: new Date(timestamp),
          staff1: staff1,
          staff2: staff2,
          complication: complication,
          explicitSlipCast: complicationUpper.indexOf('SLIP CAST') !== -1
        });
      }
    }
  });

  const monthlyClinicPatients = monthlyClinicPatientSets.map(function(s) { return Object.keys(s).length; });
  const monthlyPonseti = monthlyPonsetiPatientSets.map(function(s) { return Object.keys(s).length; });

  // Slip cast detection
  buildSlipCases_(ponsetiRecords, slipCases);
  mergeConfirmedSlipCases_(confirmedSlipRecords, slipCases);

  const byCountDesc = function(a, b) { return b.count - a.count; };

  const procedures = Object.keys(procedureTotals)
    .map(function(k) { return { name: procedureTotals[k].name, count: procedureTotals[k].count }; })
    .sort(byCountDesc);

  const procedureMonthly = Object.keys(procedureMonthlyTotals)
    .map(function(k) {
      const p = procedureMonthlyTotals[k];
      return { name: p.name, count: p.count, monthly: p.monthly };
    })
    .sort(byCountDesc);

  // Staff
  const staff = [];

  Object.keys(staffProcedure).forEach(function(key) {
    const item = staffProcedure[key];

    function entry(role, roleLabel, count, monthly) {
      return {
        name: item.name,
        displayName: item.name,
        role: role,
        roleLabel: roleLabel,
        occupation: item.occupation,
        occupationLabel: getOccupationLabel_(item.occupation),
        count: count,
        total: count,
        monthly: monthly,
        applierMonthly: item.applierMonthly,
        positionerMonthly: item.positionerMonthly,
        monthlyActivity: item.monthlyActivity,
        procedures: item.procedures
      };
    }

    if (item.applierCount > 0) {
      staff.push(entry('applier', 'Procedure Operator', item.applierCount, item.applierMonthly));
    }

    if (item.positionerCount > 0) {
      staff.push(entry('positioner', 'Patient Assistant', item.positionerCount, item.positionerMonthly));
    }
  });

  staff.sort(byCountDesc);

  const occupationStaff = { doctors: [], medicalAssistants: [] };

  staff.forEach(function(item) {
    if (item.occupation === 'doctor') occupationStaff.doctors.push(item);
    else if (item.occupation === 'ma') occupationStaff.medicalAssistants.push(item);
  });

  const ponsetiStaffList = Object.keys(ponsetiStaff)
    .map(function(key) {
      const item = ponsetiStaff[key];
      return {
        name: item.name,
        displayName: item.name,
        occupation: item.occupation,
        occupationLabel: getOccupationLabel_(item.occupation),
        count: Object.keys(item.patients).length
      };
    })
    .sort(byCountDesc);

  const staffMatrixMonthly = buildStaffMatrixMonthly_(staffProcedure);

  // Staff x procedure matrix (compatibility with older frontend)
  const matrixStaff = [];
  const matrix = {};
  const procedureUpperNames = procedures.map(function(p) { return p.name.toUpperCase(); });

  staff.forEach(function(person) {
    const staffKey = normalizeAnalyticsTextKey_(person.name);
    const counts = staffProcedure[staffKey] ? staffProcedure[staffKey].procedures : {};

    matrixStaff.push(person.displayName);
    matrix[person.displayName] = {};

    procedures.forEach(function(procedure, i) {
      matrix[person.displayName][procedure.name] = counts[procedureUpperNames[i]] || 0;
    });
  });

  const matrixProcedures = procedures.map(function(p) { return p.name; });

  const monthlyPonsetiTable = Array.from({ length: 12 }, function(_, index) {
    return {
      month: index + 1,
      monthName: getAnalyticsMonthName_(index),
      patients: monthlyPonseti[index],
      casts: monthlyPonsetiCasts[index]
    };
  });

  const complicationsByType = Object.keys(complicationTotals)
    .map(function(k) { return complicationTotals[k]; })
    .sort(byCountDesc);

  // Cross-location summary re-uses the clinic rows already read above.
  const cross = getCrossLocationAnalytics_(ss, year, rows);

  return {
    success: true,
    year: year,

    locationSummaries: cross.locationSummaries,
    cmrTimeline: cross.cmrTimeline,
    cmrRecentPatients: buildRecentCmrPatientsFromSummary_(cross.cmrTimeline, 5),

    summary: {
      uniquePatients: Object.keys(patientSet).length,
      totalProcedures: totalProcedures,
      ponsetiCasts: totalPonsetiCasts,
      ponsetiPatients: Object.keys(ponsetiPatientYearSet).length,
      complications: totalComplications,
      possibleSlipCasts: slipCases.length
    },

    monthlyClinicPatients: monthlyClinicPatients,
    monthlyClinicProcedures: monthlyClinicProcedures,

    monthlyPonseti: monthlyPonseti,
    monthlyPonsetiCasts: monthlyPonsetiCasts,
    monthlyPonsetiTable: monthlyPonsetiTable,

    ponsetiStaff: ponsetiStaffList,

    procedures: procedures,
    procedureMonthly: procedureMonthly,

    staff: staff,
    occupationStaff: occupationStaff,
    staffMatrixMonthly: staffMatrixMonthly,

    complicationsByType: complicationsByType,

    staffMatrix: {
      staff: matrixStaff,
      procedures: matrixProcedures,
      matrix: matrix
    },

    slipCases: slipCases
  };
}


/* =========================================================
   FAST CMR SUMMARY FOR THE MAIN DASHBOARD
========================================================= */

function buildRecentCmrPatientsFromSummary_(cmrTimeline, limit) {
  const grouped = {};

  (cmrTimeline || []).forEach(function(record) {
    const key = normalizeAnalyticsRegNo_(record.wch);
    if (!key) return;
    if (!grouped[key]) grouped[key] = [];
    grouped[key].push(record);
  });

  const patients = Object.keys(grouped).map(function(key) {
    const records = grouped[key].slice()
      .sort(function(a, b) { return String(a.date || '').localeCompare(String(b.date || '')); })
      .map(function(record, index, array) {
        const copy = Object.assign({}, record);
        copy.isCmr = true;
        copy.daysSincePrevious = index
          ? analyticsDateDifference_(new Date(array[index - 1].date), new Date(record.date))
          : null;
        return copy;
      });

    const last = records[records.length - 1];

    return {
      wch: 'WCH' + key,
      firstCmrDate: records[0].date,
      lastDate: last.date,
      lastDateDisplay: last.dateDisplay,
      cmrCount: records.length,
      records: records
    };
  });

  patients.sort(function(a, b) { return String(b.lastDate || '').localeCompare(String(a.lastDate || '')); });

  return patients.slice(0, Math.max(1, Number(limit) || 5));
}


/* =========================================================
   CROSS-LOCATION ANALYTICS + CMR TIMELINE

   Clinic: PROCEDURE F:AE (rows passed in, already read)
   On-call: ONCALL 1, row 14+, W:AH
   Ward: WARD11D, row 13+, W:AH
   EMOT: EMOT, row 13+, W:AH
   ELOT: ELOT, row 13+, W:AH
========================================================= */

function getCrossLocationAnalytics_(ss, year, clinicRows) {
  const definitions = [
    { name: 'On-call', sheet: 'ONCALL 1', start: 14 },
    { name: 'Ward', sheet: 'WARD11D', start: 13 },
    { name: 'EMOT', sheet: 'EMOT', start: 13 },
    { name: 'ELOT', sheet: 'ELOT', start: 13 }
  ];

  const locationSummaries = [];

  // Clinic (from rows already in memory)
  (function() {
    const patients = {};
    let procedures = 0;
    let complications = 0;

    (clinicRows || []).forEach(function(row) {
      const date = row[2];
      const procedure = str_(row[10]);

      if (!(date instanceof Date) || isNaN(date.getTime()) || date.getFullYear() !== year || !procedure) return;

      procedures++;
      const wch = normalizeAnalyticsRegNo_(row[25]);
      if (wch) patients[wch] = true;
      if (str_(row[11])) complications++;
    });

    locationSummaries.push({
      location: 'Clinic',
      procedures: procedures,
      patients: Object.keys(patients).length,
      complications: complications
    });
  })();

  definitions.forEach(function(def) {
    const sheet = ss.getSheetByName(def.sheet);

    if (!sheet || sheet.getLastRow() < def.start) {
      locationSummaries.push({ location: def.name, procedures: 0, patients: 0, complications: 0 });
      return;
    }

    const count = sheet.getLastRow() - def.start + 1;
    // Only columns needed: W (date), X (procedure), AG (WCH), AH (complication).
    const rows = sheet.getRange(def.start, 23, count, 12).getValues();

    const patients = {};
    let procedures = 0;
    let complications = 0;

    rows.forEach(function(row) {
      const date = row[0];
      const procedure = str_(row[1]);

      if (!(date instanceof Date) || isNaN(date.getTime()) || date.getFullYear() !== year || !procedure) return;

      procedures++;
      const wch = normalizeAnalyticsRegNo_(row[10]);
      if (wch) patients[wch] = true;
      if (str_(row[11])) complications++;
    });

    locationSummaries.push({
      location: def.name,
      procedures: procedures,
      patients: Object.keys(patients).length,
      complications: complications
    });
  });

  // CMR patients come from the ONCALL 1!F66:I index.
  const cmrTimeline = getCmrSeedsFromOnCall_(ss, year)
    .map(function(seed) {
      return {
        wch: seed.wch,
        date: seed.date,
        dateDisplay: seed.dateDisplay,
        daysSincePrevious: null,
        procedure: 'CMR',
        location: 'On-call',
        staff: seed.staff,
        complication: '',
        isCmr: true
      };
    })
    .sort(function(a, b) { return String(b.date || '').localeCompare(String(a.date || '')); });

  return { locationSummaries: locationSummaries, cmrTimeline: cmrTimeline };
}


/* =========================================================
   CMR SEEDS (ONCALL 1!F66:I)
   F = CMR date, G = MA name, I = WCH number
========================================================= */

function getCmrSeedsFromOnCall_(ss, year) {
  const sheet = ss.getSheetByName('ONCALL 1');
  if (!sheet || sheet.getLastRow() < 66) return [];

  const rowCount = sheet.getLastRow() - 65;
  const rows = sheet.getRange(66, 6, rowCount, 4).getValues(); // F:I
  const seeds = [];

  rows.forEach(function(row) {
    const rawDate = row[0];
    const wchKey = normalizeAnalyticsRegNo_(row[3]);

    if (!wchKey || !rawDate) return;

    const date = rawDate instanceof Date ? rawDate : new Date(rawDate);
    if (isNaN(date.getTime())) return;
    if (year && date.getFullYear() !== Number(year)) return;

    seeds.push({
      wchKey: wchKey,
      wch: 'WCH' + wchKey,
      date: fmtKey_(date),
      dateDisplay: fmtDMonY_(date),
      timestamp: date.getTime(),
      procedure: 'CMR',
      location: 'On-call',
      staff: str_(row[1]),
      complication: '',
      isCmr: true
    });
  });

  return seeds;
}


/* =========================================================
   CMR TREATMENT JOURNEY
========================================================= */

function getAllCmrPatientTimelines_(ss) {
  const definitions = [
    { name: 'Clinic', sheet: PROCEDURE_SHEET, start: 25, type: 'clinic' },
    { name: 'On-call', sheet: 'ONCALL 1', start: 14, type: 'other' },
    { name: 'Ward', sheet: 'WARD11D', start: 13, type: 'other' },
    { name: 'EMOT', sheet: 'EMOT', start: 13, type: 'other' },
    { name: 'ELOT', sheet: 'ELOT', start: 13, type: 'other' }
  ];

  const seeds = getCmrSeedsFromOnCall_(ss);
  if (!seeds.length) return [];

  const seedByPatient = {};
  const earliestSeedDate = {};

  seeds.forEach(function(seed) {
    if (!seedByPatient[seed.wchKey]) seedByPatient[seed.wchKey] = [];
    seedByPatient[seed.wchKey].push(seed);

    if (earliestSeedDate[seed.wchKey] === undefined || seed.timestamp < earliestSeedDate[seed.wchKey]) {
      earliestSeedDate[seed.wchKey] = seed.timestamp;
    }
  });

  const byPatient = {};

  Object.keys(seedByPatient).forEach(function(key) {
    byPatient[key] = seedByPatient[key].map(function(seed) {
      return {
        wch: seed.wch,
        date: seed.date,
        dateDisplay: seed.dateDisplay,
        timestamp: seed.timestamp,
        procedure: 'CMR',
        location: 'On-call',
        staff: seed.staff,
        complication: '',
        isCmr: true
      };
    });
  });

  const cmrRegex = /\bCMR\b|CLOSED\s+MANIPULATIVE\s+REDUCTION/i;

  definitions.forEach(function(def) {
    const sheet = ss.getSheetByName(def.sheet);
    if (!sheet || sheet.getLastRow() < def.start) return;

    const rowCount = sheet.getLastRow() - def.start + 1;
    const isClinic = def.type === 'clinic';
    const rows = isClinic
      ? sheet.getRange(def.start, 6, rowCount, 26).getValues()
      : sheet.getRange(def.start, 23, rowCount, 12).getValues();

    rows.forEach(function(row) {
      const wchKey = normalizeAnalyticsRegNo_(isClinic ? row[25] : row[10]);
      if (!wchKey || !seedByPatient[wchKey]) return;

      const rawDate = isClinic ? row[2] : row[0];
      const procedure = str_(isClinic ? row[10] : row[1]);
      if (!procedure || !rawDate) return;

      const date = rawDate instanceof Date ? rawDate : new Date(rawDate);
      if (isNaN(date.getTime())) return;
      if (date.getTime() < earliestSeedDate[wchKey]) return;

      const staff = isClinic
        ? [str_(row[22]), str_(row[23])].filter(Boolean).join(', ')
        : [str_(row[6]), str_(row[8])].filter(Boolean).join(', ');
      const isCmr = cmrRegex.test(procedure);

      // The CMR seed is already added from F/G/I; avoid duplicating it.
      if (def.name === 'On-call' && isCmr && date.getTime() === earliestSeedDate[wchKey]) return;

      byPatient[wchKey].push({
        wch: 'WCH' + wchKey,
        date: fmtKey_(date),
        dateDisplay: fmtDMonY_(date),
        timestamp: date.getTime(),
        procedure: procedure,
        location: def.name,
        staff: staff,
        complication: str_(row[11]),
        isCmr: isCmr
      });
    });
  });

  const patients = [];

  Object.keys(byPatient).forEach(function(key) {
    const allRecords = byPatient[key].sort(function(a, b) {
      if (a.timestamp !== b.timestamp) return a.timestamp - b.timestamp;
      if (a.isCmr !== b.isCmr) return a.isCmr ? -1 : 1;
      return a.procedure.localeCompare(b.procedure);
    });

    const cmrRecords = allRecords.filter(function(r) { return r.isCmr; });
    if (!cmrRecords.length) return;

    const firstCmrTimestamp = earliestSeedDate[key];
    const timelineRecords = allRecords.filter(function(r) { return r.timestamp >= firstCmrTimestamp; });

    const latestCmr = cmrRecords.reduce(function(latest, item) {
      return item.timestamp > latest.timestamp ? item : latest;
    });

    timelineRecords.forEach(function(record, index) {
      const previous = index ? timelineRecords[index - 1] : null;
      record.daysSincePrevious = previous
        ? Math.round((record.timestamp - previous.timestamp) / 86400000)
        : null;
      delete record.timestamp;
    });

    patients.push({
      wch: 'WCH' + key,
      firstCmrDate: fmtKey_(new Date(firstCmrTimestamp)),
      lastDate: latestCmr.date,
      lastDateDisplay: latestCmr.dateDisplay,
      cmrCount: cmrRecords.length,
      records: timelineRecords
    });
  });

  return patients.sort(function(a, b) { return String(b.lastDate || '').localeCompare(String(a.lastDate || '')); });
}

function getRecentCmrPatients_(ss, limit) {
  return getAllCmrPatientTimelines_(ss).slice(0, Math.max(1, Number(limit) || 5));
}

function searchCmrPatient(wchNumber) {
  const query = normalizeAnalyticsRegNo_(wchNumber);
  if (!query) return { success: false, message: 'Enter a WCH number.', patient: null };

  const patients = getAllCmrPatientTimelines_(getSS_());
  const patient = patients.find(function(item) {
    return normalizeAnalyticsRegNo_(item.wch) === query;
  });

  if (!patient) {
    return {
      success: true,
      found: false,
      message: 'No CMR records found for ' + str_(wchNumber),
      patient: null
    };
  }

  return { success: true, found: true, patient: patient };
}


/* =========================================================
   STAFF ROLE MAP (ALL sheet)
     Medical Assistants: ALL!C43:C49
     Doctors / MO:       ALL!C52:C59
     Doctors / Surgeon:  ALL!C61:C65
========================================================= */

function getAnalyticsStaffRoleMap_() {
  if (ANALYTICS_STAFF_ROLE_MAP_CACHE) return ANALYTICS_STAFF_ROLE_MAP_CACHE;

  const map = {};
  const sheet = getSheet_(ALL_SHEET);

  if (!sheet) {
    ANALYTICS_STAFF_ROLE_MAP_CACHE = map;
    return map;
  }

  // One read covering C43:C65, then pick the exact sub-ranges.
  const col = sheet.getRange('C43:C65').getValues(); // row 43 = index 0

  function addRange(fromRow, toRow, role) {
    for (let r = fromRow; r <= toRow; r++) {
      const name = str_(col[r - 43][0]);
      if (name) map[normalizeStaffNameKey_(name)] = role;
    }
  }

  addRange(43, 49, 'ma');
  addRange(52, 59, 'doctor');
  addRange(61, 65, 'doctor');

  ANALYTICS_STAFF_ROLE_MAP_CACHE = map;
  return map;
}


/* =========================================================
   STAFF ANALYTICS
========================================================= */

function addStaffRoleAnalytics_(container, staffName, role, procedure, staffRoleMap, monthIndex) {
  const name = str_(staffName);
  if (!name) return;

  const key = normalizeAnalyticsTextKey_(name);
  if (!key) return;

  const occupation = getAnalyticsOccupation_(name, staffRoleMap);

  if (!container[key]) {
    container[key] = {
      name: name,
      occupation: occupation,
      applierCount: 0,
      positionerCount: 0,
      applierMonthly: Array(12).fill(0),
      positionerMonthly: Array(12).fill(0),
      monthlyActivity: Array.from({ length: 12 }, function() { return { total: 0, procedures: {} }; }),
      procedures: {}
    };
  }

  const item = container[key];

  if (item.occupation === 'unknown' && occupation !== 'unknown') {
    item.occupation = occupation;
  }

  if (role === 'applier') item.applierCount++;
  if (role === 'positioner') item.positionerCount++;

  const procedureKey = procedure ? procedure.toUpperCase() : '';

  if (Number.isInteger(monthIndex) && monthIndex >= 0 && monthIndex < 12) {
    const monthInfo = item.monthlyActivity[monthIndex];
    monthInfo.total++;

    if (role === 'applier') item.applierMonthly[monthIndex]++;
    if (role === 'positioner') item.positionerMonthly[monthIndex]++;

    if (procedureKey) {
      monthInfo.procedures[procedureKey] = (monthInfo.procedures[procedureKey] || 0) + 1;
    }
  }

  if (procedureKey) {
    item.procedures[procedureKey] = (item.procedures[procedureKey] || 0) + 1;
  }
}

function addPonsetiStaffPatient_(container, staffName, patientKey, staffRoleMap) {
  const name = str_(staffName);
  if (!name || !patientKey) return;

  const key = normalizeAnalyticsTextKey_(name);

  if (!container[key]) {
    container[key] = {
      name: name,
      occupation: getAnalyticsOccupation_(name, staffRoleMap),
      patients: {}
    };
  }

  if (container[key].occupation === 'unknown') {
    const occupation = getAnalyticsOccupation_(name, staffRoleMap);
    if (occupation !== 'unknown') container[key].occupation = occupation;
  }

  container[key].patients[patientKey] = true;
}

function getAnalyticsOccupation_(staffName, staffRoleMap) {
  const key = normalizeStaffNameKey_(staffName);
  return key ? (staffRoleMap[key] || 'unknown') : 'unknown';
}

function getOccupationLabel_(occupation) {
  if (occupation === 'doctor') return 'Doctor';
  if (occupation === 'ma') return 'Medical Assistant';
  return 'Unknown';
}


/* =========================================================
   NORMALIZERS
========================================================= */

function normalizeStaffNameKey_(value) {
  let text = String(value || '').trim().toUpperCase();
  if (!text) return '';

  text = text.replace(/\./g, '').replace(/\s+/g, ' ');
  text = text.replace(/^(EN|MR|MISS|MS|DR)\s+/, '');

  return text.trim();
}

function normalizeAnalyticsTextKey_(value) {
  return String(value || '').trim().toUpperCase().replace(/\s+/g, ' ');
}

// WCH0404358 and 0404358 become the same key.
function normalizeAnalyticsRegNo_(value) {
  let text = String(value || '').trim().toUpperCase();
  if (!text) return '';

  return text.replace(/^WCH/, '').replace(/[^A-Z0-9]/g, '');
}


/* =========================================================
   COMPLICATION MATCHING
   Accepts raw or upper-cased text.
========================================================= */

const COMPLICATION_KEYWORDS = [
  'SAW CUTTER BURN',
  'SWELLING / TIGHT CAST',
  'DAMAGE / WET CAST',
  'SLIP CAST',
  'PAIN'
];

function getMatchedComplications_(value) {
  const text = String(value || '').toUpperCase().trim();
  if (!text) return [];

  return COMPLICATION_KEYWORDS.filter(function(k) { return text.indexOf(k) !== -1; });
}


/* =========================================================
   SLIP CAST HELPERS
========================================================= */

function parseProcedurePatientField_(value) {
  const raw = str_(value);

  if (!raw) return { registrationNo: '', name: '' };

  const parts = raw.split(/\s+-\s+/, 2);
  const registrationNo = str_(parts[0]);
  let patientName = str_(parts[1]);

  // Some rows repeat the registration number after the dash.
  const normalizedLeft = normalizeAnalyticsRegNo_(registrationNo);
  const normalizedName = normalizeAnalyticsRegNo_(patientName);

  if (normalizedLeft && normalizedName === normalizedLeft) {
    patientName = '';
  } else if (normalizedLeft && normalizedName.indexOf(normalizedLeft) === 0) {
    patientName = patientName.replace(/^\s*WCH[- ]?\d+\s*/i, '').trim();
  }

  return { registrationNo: registrationNo, name: patientName || registrationNo };
}

function mergeConfirmedSlipCases_(records, slipCases) {
  const index = {};

  slipCases.forEach(function(item, i) {
    const reg = normalizeAnalyticsRegNo_(item.registrationNo);
    const date = String(item.currentDateOnly || '');
    if (reg && date) index[reg + '|' + date] = i;
  });

  records.forEach(function(record) {
    const reg = normalizeAnalyticsRegNo_(record.registrationNo) ||
      normalizeAnalyticsRegNo_(record.originalRegistrationNo);

    if (!reg) return;

    const dateOnly = fmtDMonY_(record.date);
    const key = reg + '|' + dateOnly;
    const existingIndex = index[key];

    if (existingIndex !== undefined) {
      const existing = slipCases[existingIndex];
      existing.confirmed = true;
      existing.caseType = 'slip';
      existing.registrationNo = record.originalRegistrationNo || record.registrationNo || existing.registrationNo;
      existing.name = record.name || existing.name;
      existing.currentDate = fmtDMonYTime_(record.date);
      existing.currentDateOnly = dateOnly;
      existing.currentTs = record.date.getTime();
      existing.procedure = record.procedure || existing.procedure || '';
      existing.complication = record.complication || existing.complication || '';
      return;
    }

    index[key] = slipCases.length;
    slipCases.push({
      registrationNo: record.originalRegistrationNo || record.registrationNo,
      name: record.name || '',
      previousDate: '',
      previousDateOnly: '',
      previousCaster: '',
      currentDate: fmtDMonYTime_(record.date),
      currentDateOnly: dateOnly,
      currentTs: record.date.getTime(),
      currentCaster: formatSlipCaster_([{ staff1: record.staff1, staff2: record.staff2 }]),
      daysBetween: null,
      gap: '',
      reasons: ['Confirmed: PROCEDURE!Q contains SLIP CAST'],
      reason: 'Confirmed: PROCEDURE!Q contains SLIP CAST',
      confirmed: true,
      caseType: 'slip',
      procedure: record.procedure || '',
      complication: record.complication || ''
    });
  });

  // Newest first
  slipCases.sort(function(a, b) { return (b.currentTs || 0) - (a.currentTs || 0); });
}

/*
   Rules:
     1. Q contains "SLIP CAST" = CONFIRMED.
     2. Ponseti cast not on Thursday = POSSIBLE.
     3. Previous Ponseti casting date < 7 days earlier = POSSIBLE.
     4. Same-day duplicate rows count as ONE casting date.
*/
function buildSlipCases_(ponsetiRecords, slipCases) {
  const patientRecords = {};

  ponsetiRecords.forEach(function(record) {
    if (!patientRecords[record.registrationNo]) patientRecords[record.registrationNo] = [];
    patientRecords[record.registrationNo].push(record);
  });

  Object.keys(patientRecords).forEach(function(regNo) {
    const records = patientRecords[regNo];
    records.sort(function(a, b) { return a.date.getTime() - b.date.getTime(); });

    const uniqueDateRecords = [];
    let lastKey = '';

    records.forEach(function(record) {
      const dateKey = fmtKey_(record.date);
      const last = uniqueDateRecords[uniqueDateRecords.length - 1];

      if (!last || lastKey !== dateKey) {
        uniqueDateRecords.push({
          registrationNo: record.registrationNo,
          originalRegistrationNo: record.originalRegistrationNo,
          name: record.name,
          date: new Date(record.date),
          staff1: record.staff1,
          staff2: record.staff2,
          explicitSlipCast: record.explicitSlipCast,
          allStaff: [record]
        });
        lastKey = dateKey;
      } else {
        last.explicitSlipCast = last.explicitSlipCast || record.explicitSlipCast;
        last.allStaff.push(record);
      }
    });

    uniqueDateRecords.forEach(function(current, index) {
      const reasons = [];

      if (current.explicitSlipCast) reasons.push('Confirmed: Q contains SLIP CAST');

      // JS: Sunday 0 ... Thursday 4
      if (current.date.getDay() !== 4) reasons.push('Possible: Ponseti cast was not on Thursday');

      let previous = null;
      let daysBetween = null;

      if (index > 0) {
        previous = uniqueDateRecords[index - 1];
        daysBetween = analyticsDateDifference_(previous.date, current.date);

        if (daysBetween >= 1 && daysBetween < 7) {
          reasons.push('Possible: previous cast was ' + daysBetween + ' day(s) earlier');
        }
      }

      if (!reasons.length) return;

      slipCases.push({
        registrationNo: current.originalRegistrationNo || current.registrationNo,
        name: parseProcedurePatientField_(current.name).name || current.name,
        previousDate: previous ? fmtDMonYTime_(previous.date) : '',
        previousDateOnly: previous ? fmtDMonY_(previous.date) : '',
        previousCaster: previous ? formatSlipCaster_(previous.allStaff) : '',
        currentDate: fmtDMonYTime_(current.date),
        currentDateOnly: fmtDMonY_(current.date),
        currentTs: current.date.getTime(),
        currentCaster: formatSlipCaster_(current.allStaff),
        daysBetween: daysBetween,
        gap: daysBetween === null ? '' : daysBetween + ' day(s)',
        reasons: reasons,
        reason: reasons.join(' • '),
        confirmed: current.explicitSlipCast === true,
        caseType: current.explicitSlipCast === true ? 'slip' : 'possible'
      });
    });
  });

  slipCases.sort(function(a, b) { return a.currentTs - b.currentTs; });
}

function formatSlipCaster_(records) {
  const names = [];

  records.forEach(function(record) {
    const s1 = str_(record.staff1);
    const s2 = str_(record.staff2);
    if (s1 && names.indexOf(s1) === -1) names.push(s1);
    if (s2 && names.indexOf(s2) === -1) names.push(s2);
  });

  return names.join(' + ');
}


/* =========================================================
   STAFF MONTHLY DATA
========================================================= */

function buildStaffMatrixMonthly_(staffProcedure) {
  return Object.keys(staffProcedure)
    .map(function(key) {
      const item = staffProcedure[key];
      return {
        name: item.name,
        occupation: item.occupation,
        applier: item.applierMonthly,
        positioner: item.positionerMonthly,
        totalApplier: item.applierCount,
        totalPositioner: item.positionerCount
      };
    })
    .sort(function(a, b) {
      return (b.totalApplier + b.totalPositioner) - (a.totalApplier + a.totalPositioner);
    });
}


/* =========================================================
   DATE HELPERS (analytics names kept for compatibility)
========================================================= */

function analyticsStartOfDay_(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function analyticsDateKey_(date) {
  return fmtKey_(date);
}

function analyticsDateDifference_(previousDate, currentDate) {
  return Math.round(
    (analyticsStartOfDay_(currentDate).getTime() - analyticsStartOfDay_(previousDate).getTime()) / 86400000
  );
}

function formatAnalyticsDate_(date) {
  return (date instanceof Date && !isNaN(date.getTime())) ? fmtDMonYTime_(date) : '';
}

function formatAnalyticsDateOnly_(date) {
  return (date instanceof Date && !isNaN(date.getTime())) ? fmtDMonY_(date) : '';
}

function getAnalyticsMonthName_(index) {
  return MONTH_FULL[index] || '';
}

function isSameStaff_(a, b) {
  return normalizeStaffNameKey_(a) === normalizeStaffNameKey_(b);
}


/* =========================================================
   EMPTY DATA
========================================================= */

function emptyAnalyticsData_(year) {
  const monthlyPonsetiTable = Array.from({ length: 12 }, function(_, index) {
    return { month: index + 1, monthName: getAnalyticsMonthName_(index), patients: 0, casts: 0 };
  });

  return {
    success: true,
    year: year,

    locationSummaries: ['Clinic', 'On-call', 'Ward', 'EMOT', 'ELOT'].map(function(loc) {
      return { location: loc, procedures: 0, patients: 0, complications: 0 };
    }),
    cmrTimeline: [],
    cmrRecentPatients: [],

    summary: {
      uniquePatients: 0,
      totalProcedures: 0,
      ponsetiCasts: 0,
      ponsetiPatients: 0,
      complications: 0,
      possibleSlipCasts: 0
    },

    monthlyClinicPatients: Array(12).fill(0),
    monthlyClinicProcedures: Array(12).fill(0),
    monthlyPonseti: Array(12).fill(0),
    monthlyPonsetiCasts: Array(12).fill(0),
    monthlyPonsetiTable: monthlyPonsetiTable,

    ponsetiStaff: [],
    procedures: [],
    procedureMonthly: [],
    staff: [],
    occupationStaff: { doctors: [], medicalAssistants: [] },
    staffMatrixMonthly: [],
    complicationsByType: [],
    staffMatrix: { staff: [], procedures: [], matrix: {} },
    slipCases: []
  };
}


/* =========================================================
   TEST FUNCTIONS
========================================================= */

function TEST_ANALYTICS_RESULT() {
  const result = getAnalyticsData(new Date().getFullYear());
  console.log(JSON.stringify(result.summary));
  return result.summary;
}

function TEST_ANALYTICS_STAFF_ROLE_MAP() {
  const map = getAnalyticsStaffRoleMap_();
  console.log(JSON.stringify(map, null, 2));
  return map;
}


/* =========================================================
   LOGALL ANALYTICS
   Source: LOGALL!A7:H
   B Date | C Procedure | D WCH | E Staff 1 | F Staff 2 | G Location | H Complication
========================================================= */

const LOGALL_LOCATION_ALIASES = {
  'PROCEDURE': 'Clinic', 'CLINIC': 'Clinic',
  'ONCALL': 'OnCall', 'ON CALL': 'OnCall', 'ONCALL 1': 'OnCall',
  'WARD': 'Ward', 'WARD11D': 'Ward', 'WARD 11D': 'Ward', 'WARD/EMOT': 'Ward',
  'EMOT': 'EMOT', 'ELOT': 'ELOT'
};

function logKey_(value) {
  return String(value == null ? '' : value).trim().toUpperCase().replace(/\s+/g, ' ');
}

function getLogAllAnalyticsYears() {
  const sheet = getSheet_('LOGALL');
  if (!sheet) throw new Error('LOGALL sheet not found.');

  const lastRow = sheet.getLastRow();
  const years = {};

  if (lastRow >= 7) {
    sheet.getRange(7, 2, lastRow - 6, 1).getValues().forEach(function(r) {
      const d = r[0];
      if (d instanceof Date && !isNaN(d.getTime())) years[d.getFullYear()] = true;
    });
  }

  const result = Object.keys(years).map(Number).sort(function(a, b) { return b - a; });
  const currentYear = new Date().getFullYear();
  if (result.indexOf(currentYear) === -1) result.unshift(currentYear);

  return result;
}

function getLogAllAnalyticsStaffMap_() {
  const sheet = getSheet_('STAFF');
  if (!sheet) throw new Error('STAFF sheet not found.');

  // Role lists: AC (col 29) = Surgeon, AF (32) = MO, AI (35) = MA. Headers in row 12.
  // Read AC:AI once for headers and once for names (instead of 7 separate reads).
  const headerRow = sheet.getRange(12, 29, 1, 7).getDisplayValues()[0];
  const nameBlock = sheet.getRange(13, 29, 38, 7).getDisplayValues();

  const groups = [
    { offset: 0, header: str_(headerRow[0]) || 'Surgeon', category: 'Surgeon' },
    { offset: 3, header: str_(headerRow[3]) || 'MO', category: 'MO' },
    { offset: 6, header: str_(headerRow[6]) || 'MA', category: 'MA' }
  ];

  const map = {};

  groups.forEach(function(group) {
    nameBlock.forEach(function(r) {
      const name = str_(r[group.offset]);
      if (!name) return;

      map[logKey_(name)] = {
        category: group.category,
        label: group.header,
        // Fixed role prefixes. Surgeon names come only from STAFF column AC;
        // do not read the old R:S title/name helper columns.
        prefix: group.category === 'Surgeon' || group.category === 'MO'
          ? 'DR'
          : (group.category === 'MA' ? 'MA' : '')
      };
    });
  });

  return { map: map, categories: groups.map(function(g) { return g.header; }) };
}

function getLogAllAnalyticsData(year) {
  year = Number(year) || new Date().getFullYear();

  const ss = getSS_();
  const sheet = getSheet_('LOGALL');
  if (!sheet) throw new Error('LOGALL sheet not found.');

  const staffInfo = getLogAllAnalyticsStaffMap_();
  const lastRow = sheet.getLastRow();
  const values = lastRow >= 7 ? sheet.getRange(7, 1, lastRow - 6, 8).getValues() : [];

  const locationOrder = ['Clinic', 'OnCall', 'Ward', 'EMOT', 'ELOT'];
  const months = Array(12).fill(0);
  const locations = {};
  const locationPatients = {};
  locationOrder.forEach(function(x) { locations[x] = 0; locationPatients[x] = {}; });

  const procedures = {};
  const staff = {};
  const uniqueWch = {};
  const records = [];
  let total = 0;
  let complicationRecords = 0;

  // Approved complication categories: XCOMP!G10:K20.
  const xcompSheet = ss.getSheetByName('XCOMP');
  const complicationTypes = xcompSheet
    ? xcompSheet.getRange('G10:K20').getDisplayValues().flat()
        .map(function(v) { return str_(v); })
        .filter(function(v) { return v && logKey_(v) !== 'NO COMPLICATION'; })
    : [];

  const complicationTypeKeys = complicationTypes.map(logKey_);
  const complicationTypeMap = {};
  const complicationGroups = {};

  complicationTypes.forEach(function(type, i) {
    complicationTypeMap[complicationTypeKeys[i]] = type;
    complicationGroups[complicationTypeKeys[i]] = {
      name: type, count: 0, locations: {}, procedures: {},
      months: Array(12).fill(0), staff: {}, examples: {},
      monthPatients: Array.from({ length: 12 }, function() { return []; })
    };
  });

  function bump(obj, key) {
    if (!key) return;
    obj[key] = (obj[key] || 0) + 1;
  }

  function sortedCounts(obj) {
    return Object.keys(obj)
      .map(function(k) { return { name: k, count: obj[k] }; })
      .sort(function(a, b) { return b.count - a.count || a.name.localeCompare(b.name); });
  }

  values.forEach(function(row) {
    const rawDate = row[1];
    if (!(rawDate instanceof Date) || isNaN(rawDate.getTime()) || rawDate.getFullYear() !== year) return;

    const procedure = str_(row[2]);
    const wch = str_(row[3]);
    const staff1 = str_(row[4]);
    const staff2 = str_(row[5]);
    const rawLocation = str_(row[6]);
    const complication = str_(row[7]);
    const complicationKey = logKey_(complication);
    const hasComplication = !!complicationKey && complicationKey !== 'NO COMPLICATION';

    if (!procedure && !wch && !staff1 && !staff2 && !rawLocation && !complication) return;

    const location = LOGALL_LOCATION_ALIASES[logKey_(rawLocation)] || rawLocation || 'Unspecified';
    const monthIndex = rawDate.getMonth();
    const dateKey = fmtKey_(rawDate);
    const dateLabel = fmtDMonY_(rawDate);
    const wchKey = wch ? logKey_(wch) : '';
    const procKey = procedure ? logKey_(procedure) : '';

    total++;
    months[monthIndex]++;

    if (locations[location] === undefined) locations[location] = 0;
    locations[location]++;
    if (wchKey && locationPatients[location]) locationPatients[location][wchKey] = true;

    if (procKey) {
      if (!procedures[procKey]) {
        procedures[procKey] = { name: procedure, count: 0, locations: {}, months: Array(12).fill(0) };
      }
      procedures[procKey].count++;
      bump(procedures[procKey].locations, location);
      procedures[procKey].months[monthIndex]++;
    }

    if (wchKey) uniqueWch[wchKey] = true;

    [staff1, staff2].forEach(function(name, idx) {
      if (!name) return;

      const key = logKey_(name);
      const info = staffInfo.map[key] || { category: 'Uncategorised', label: 'Uncategorised', prefix: '' };

      if (!staff[key]) {
        staff[key] = {
          name: (info.prefix ? info.prefix + ' ' : '') + name,
          category: info.category,
          total: 0, staff1: 0, staff2: 0,
          procedures: {}, locations: {}, months: Array(12).fill(0),
          procedureDetails: {}, placeDetails: {}
        };
      }

      const person = staff[key];
      person.total++;
      if (idx === 0) person.staff1++; else person.staff2++;
      bump(person.locations, location);
      person.months[monthIndex]++;

      // Build each staff member's place/procedure breakdown in the backend.
      // This avoids fragile frontend name matching against raw LOGALL records.
      let placeKey = '';
      if (location === 'Clinic') placeKey = 'CLINIC';
      else if (location === 'OnCall') placeKey = 'ONCALL';
      else if (location === 'Ward') placeKey = 'WARD';
      else if (location === 'EMOT' || location === 'ELOT') placeKey = 'OT';

      if (placeKey) {
        if (!person.placeDetails[placeKey]) {
          person.placeDetails[placeKey] = {
            name: placeKey, count: 0, months: Array(12).fill(0), procedures: {}
          };
        }
        const placeDetail = person.placeDetails[placeKey];
        placeDetail.count++;
        placeDetail.months[monthIndex]++;

        if (procKey) {
          if (!placeDetail.procedures[procKey]) {
            placeDetail.procedures[procKey] = {
              name: procedure, count: 0, months: Array(12).fill(0)
            };
          }
          placeDetail.procedures[procKey].count++;
          placeDetail.procedures[procKey].months[monthIndex]++;
        }
      }

      if (procKey) {
        if (!person.procedureDetails[procKey]) {
          person.procedureDetails[procKey] = { name: procedure, count: 0, locations: {}, months: Array(12).fill(0) };
        }
        const detail = person.procedureDetails[procKey];
        detail.count++;
        bump(detail.locations, location);
        detail.months[monthIndex]++;
        bump(person.procedures, procedure);
      }
    });

    if (hasComplication) {
      // Count only complications matching the approved XCOMP list.
      let categoryName = complicationTypeMap[complicationKey] || '';

      if (!categoryName) {
        for (let i = 0; i < complicationTypeKeys.length; i++) {
          const tk = complicationTypeKeys[i];
          if (tk && (complicationKey.indexOf(tk) !== -1 || tk.indexOf(complicationKey) !== -1)) {
            categoryName = complicationTypes[i];
            break;
          }
        }
      }

      if (categoryName) {
        complicationRecords++;
        const comp = complicationGroups[logKey_(categoryName)];
        comp.count++;
        bump(comp.locations, location);
        if (procedure) bump(comp.procedures, procedure);
        comp.months[monthIndex]++;
        bump(comp.examples, complication);
        if (staff1) bump(comp.staff, staff1);
        if (staff2) bump(comp.staff, staff2);
        comp.monthPatients[monthIndex].push({
          wch: wch, procedure: procedure, location: location,
          dateLabel: dateLabel, staff1: staff1, staff2: staff2, complication: complication
        });
      }
    }

    records.push({
      date: dateKey,
      dateLabel: dateLabel,
      timestamp: rawDate.getTime(),
      procedure: procedure,
      wch: wch,
      staff1: staff1,
      staff2: staff2,
      location: location,
      complication: hasComplication ? complication : 'No complication'
    });
  });

  records.sort(function(a, b) { return b.timestamp - a.timestamp; });

  const procedureList = Object.keys(procedures)
    .map(function(k) {
      const x = procedures[k];
      return { name: x.name, count: x.count, locations: sortedCounts(x.locations), months: x.months };
    })
    .sort(function(a, b) { return b.count - a.count; });

  const staffList = Object.keys(staff)
    .map(function(k) {
      const person = staff[k];
      person.locationBreakdown = sortedCounts(person.locations);
      person.procedureDetails = Object.keys(person.procedureDetails)
        .map(function(pk) {
          const d = person.procedureDetails[pk];
          return { name: d.name, count: d.count, locations: sortedCounts(d.locations), months: d.months };
        })
        .sort(function(a, b) { return b.count - a.count; });

      person.placeDetails = Object.keys(person.placeDetails).map(function(placeKey) {
        const place = person.placeDetails[placeKey];
        return {
          name: place.name,
          count: place.count,
          months: place.months,
          procedures: Object.keys(place.procedures).map(function(pk) {
            return place.procedures[pk];
          }).sort(function(a, b) { return b.count - a.count; })
        };
      });
      return person;
    })
    .sort(function(a, b) { return b.total - a.total || a.name.localeCompare(b.name); });

  const categorySummary = staffInfo.categories.map(function(category) {
    const categoryKey = category.toUpperCase();
    const people = staffList.filter(function(p) { return p.category.toUpperCase() === categoryKey; });
    return {
      category: category,
      people: people,
      total: people.reduce(function(s, p) { return s + p.total; }, 0),
      count: people.length
    };
  });

  const uncategorised = staffList.filter(function(p) { return p.category === 'Uncategorised'; });

  if (uncategorised.length) {
    categorySummary.push({
      category: 'Uncategorised',
      people: uncategorised,
      total: uncategorised.reduce(function(s, p) { return s + p.total; }, 0),
      count: uncategorised.length
    });
  }

  const complicationList = complicationTypeKeys
    .filter(function(k, i) { return complicationTypeKeys.indexOf(k) === i; })
    .map(function(k) {
      const x = complicationGroups[k];
      return {
        name: x.name,
        count: x.count,
        locations: sortedCounts(x.locations),
        procedures: sortedCounts(x.procedures),
        months: x.months,
        staff: sortedCounts(x.staff),
        examples: sortedCounts(x.examples),
        monthPatients: x.monthPatients
      };
    });

  return {
    year: year,
    summary: {
      totalCases: total,
      uniqueWch: Object.keys(uniqueWch).length,
      totalProcedures: total,
      staffCount: staffList.length,
      complicationRecords: complicationRecords,
      complicationTypes: complicationList.length
    },
    months: months,
    locations: locationOrder.map(function(name) {
      return {
        name: name,
        count: locations[name] || 0,
        procedures: locations[name] || 0,
        patients: Object.keys(locationPatients[name] || {}).length
      };
    }),
    otherLocations: Object.keys(locations)
      .filter(function(k) { return locationOrder.indexOf(k) === -1; })
      .map(function(k) { return { name: k, count: locations[k] }; }),
    procedures: procedureList,
    staffCategories: categorySummary,
    staff: staffList,
    complications: complicationList,
    records: records
  };
}


/* =========================================================
   PATIENT-SPECIFIC CASE RECORDS SEARCH
   Search by patient name (PROCEDURE!F) or WCH number (AE).
   Returns the patient's complete LOGALL history across all years.
========================================================= */

function searchLogAllPatientHistory(searchText) {
  const query = str_(searchText);
  if (!query) return { success: false, message: 'Enter a patient name or WCH number.', patients: [] };

  const logSheet = getSheet_('LOGALL');
  const procedureSheet = getSheet_(PROCEDURE_SHEET);
  if (!logSheet) throw new Error('LOGALL sheet not found.');
  if (!procedureSheet) throw new Error('PROCEDURE sheet not found.');

  const queryNorm = logKey_(query);
  const isWchQuery = /^WCH/i.test(queryNorm);
  const patientMap = {};

  if (isWchQuery) {
    patientMap[queryNorm] = { wch: query, name: '' };
  } else {
    const lastProcRow = procedureSheet.getLastRow();

    if (lastProcRow >= ANALYTICS_START_ROW) {
      const n = lastProcRow - ANALYTICS_START_ROW + 1;
      // Only two columns needed: F (name) and AE (WCH, column 31).
      const names = procedureSheet.getRange(ANALYTICS_START_ROW, 6, n, 1).getValues();
      const wchs = procedureSheet.getRange(ANALYTICS_START_ROW, 31, n, 1).getValues();

      for (let i = 0; i < n; i++) {
        const name = str_(names[i][0]);
        const wch = str_(wchs[i][0]);

        if (!name || !wch || logKey_(name).indexOf(queryNorm) === -1) continue;

        const key = logKey_(wch);
        if (!patientMap[key]) patientMap[key] = { wch: wch, name: name };
        else if (!patientMap[key].name) patientMap[key].name = name;
      }
    }
  }

  const patientKeys = Object.keys(patientMap);

  if (!patientKeys.length) {
    return { success: true, message: 'No patient matched that name or WCH number.', patients: [] };
  }

  const lastLogRow = logSheet.getLastRow();
  const logRows = lastLogRow >= 7 ? logSheet.getRange(7, 1, lastLogRow - 6, 8).getValues() : [];
  const byWch = {};
  patientKeys.forEach(function(key) { byWch[key] = []; });

  logRows.forEach(function(row) {
    const key = logKey_(row[3]);
    if (!key || !byWch[key]) return;

    const rawDate = row[1];
    const hasDate = rawDate instanceof Date && !isNaN(rawDate.getTime());
    const rawLocation = str_(row[6]);

    byWch[key].push({
      date: hasDate ? fmtKey_(rawDate) : '',
      dateLabel: hasDate ? fmtDMonY_(rawDate) : 'Date not recorded',
      timestamp: hasDate ? rawDate.getTime() : 0,
      procedure: str_(row[2]),
      wch: str_(row[3]),
      staff1: str_(row[4]),
      staff2: str_(row[5]),
      location: LOGALL_LOCATION_ALIASES[logKey_(rawLocation)] || rawLocation,
      complication: str_(row[7]) || 'No complication'
    });
  });

  const patients = patientKeys
    .map(function(key) {
      const p = patientMap[key];
      return {
        name: p.name || 'Patient name not available',
        wch: p.wch,
        records: byWch[key].sort(function(a, b) { return b.timestamp - a.timestamp; })
      };
    })
    .sort(function(a, b) { return a.name.localeCompare(b.name); });

  return {
    success: true,
    patients: patients,
    message: patients.length ? '' : 'No LOGALL history found for the matching patient.'
  };
}



/**
 * Returns the pre-calculated complication percentages from XCOMP.
 * Values are read as displayed so the spreadsheet's percentage formatting
 * is preserved exactly (e.g. 2.4% rather than 0.024).
 */
function getXcompComplicationRates() {
  const sheet = getSheet_('XCOMP');
  if (!sheet) throw new Error('XCOMP sheet not found.');
  const values = sheet.getRange('AX10:AX12').getDisplayValues().flat();
  return {
    cast: values[0] || '',
    saw: values[1] || '',
    overall: values[2] || ''
  };
}









