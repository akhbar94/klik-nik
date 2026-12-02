/* =====================================================
   KLIK NIK — PAGE 3: ON-CALL FORM BACKEND (optimised)
   Uses SPREADSHEET_ID defined in Code.gs.

   Sheet layout (ONCALL 1):
   W = shift date, X = procedure (merged X:Z), AC = MA, AE = MO,
   AG = WCH, AH = complication. Data starts at row 14.
   MA roster calendar: rows 13-43, MO roster calendar: rows 50-80,
   two columns per month starting at BB (date, name).
===================================================== */

const OC_FIRST_ROW = 14;
const OC_FIRST_COL = 22;   // V
const OC_WIDTH = 13;       // V:AH
const OC_OPT_CACHE_KEY = 'oncall_opts_v1';
const OC_OPT_CACHE_SECONDS = 120;
const OC_ROSTER = {
  MA: { startRow: 13, list: 'ma', field: 'maName', label: 'MA', range: 'STAFF!AI13:AJ50' },
  MO: { startRow: 50, list: 'mo', field: 'moName', label: 'MO', range: 'STAFF!AF13:AG50' }
};

/* ---------- shared helpers ---------- */

let ocSS_ = null;
function getSS_() { return ocSS_ || (ocSS_ = SpreadsheetApp.openById(SPREADSHEET_ID)); }
function getTz_() { return getSS_().getSpreadsheetTimeZone() || Session.getScriptTimeZone(); }
function getOnCallSheet_() {
  const sheet = getSS_().getSheetByName('ONCALL 1');
  if (!sheet) throw new Error('Sheet "ONCALL 1" was not found.');
  return sheet;
}

/** Run fn under the script lock; fail with a readable message instead of hanging. */
function withLock_(waitMs, fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(waitMs)) {
    throw new Error('The sheet is busy with another save. Please try again in a few seconds.');
  }
  try { return fn(); } finally { lock.releaseLock(); }
}

function uniqueClean_(values) {
  const seen = new Set();
  const out = [];
  values.forEach(v => {
    const text = String(v || '').trim();
    if (!text) return;
    const key = text.toLocaleLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    out.push(text);
  });
  return out;
}

/** Dropdown lists: procedures, MA, MO, complications. Cached briefly unless fresh=true. */
function getOnCallOptionLists_(fresh) {
  const cache = CacheService.getScriptCache();
  if (!fresh) {
    try {
      const hit = cache.get(OC_OPT_CACHE_KEY);
      if (hit) return JSON.parse(hit);
    } catch (e) { /* ignore cache problems */ }
  }
  const ss = getSS_();
  const staff = ss.getSheetByName('STAFF');
  if (!staff) throw new Error('Sheet "STAFF" was not found.');
  const comp = ss.getSheetByName('XCOMP');
  if (!comp) throw new Error('Sheet "XCOMP" was not found.');
  const sheet = getOnCallSheet_();

  // One read covers MO (AF:AG) and MA (AI:AJ); AH is skipped.
  const staffVals = staff.getRange('AF13:AJ50').getDisplayValues();
  const lists = {
    procedure: uniqueClean_(sheet.getRange('F15:G30').getDisplayValues().flat()),
    mo: uniqueClean_(staffVals.map(r => [r[0], r[1]]).flat()),
    ma: uniqueClean_(staffVals.map(r => [r[3], r[4]]).flat()),
    complication: uniqueClean_(comp.getRange('G10:K18').getDisplayValues().flat())
  };
  try { cache.put(OC_OPT_CACHE_KEY, JSON.stringify(lists), OC_OPT_CACHE_SECONDS); } catch (e) { /* ignore */ }
  return lists;
}

/** Kept for compatibility with other code that may call it. */
function getOnCallOptions_(sheet, rangeA1) {
  return uniqueClean_(sheet.getRange(rangeA1).getDisplayValues().flat());
}

/** Convert common displayed date formats to yyyy-MM-dd. */
function normalizeOnCallDate_(value) {
  const text = String(value || '').trim();
  let match = text.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (match) return match[3] + '-' + String(match[2]).padStart(2, '0') + '-' + String(match[1]).padStart(2, '0');
  match = text.match(/^(\d{4})[\/.-](\d{1,2})[\/.-](\d{1,2})$/);
  if (match) return match[1] + '-' + String(match[2]).padStart(2, '0') + '-' + String(match[3]).padStart(2, '0');
  return '';
}

/** Accept digits only (or an existing WCH prefix), pad to seven digits, store WCHxxxxxxx. */
function normalizeOnCallWch_(value) {
  let text = String(value || '').trim().toUpperCase();
  if (!text) return '';
  text = text.replace(/^WCH/, '').replace(/\D/g, '').slice(0, 7);
  if (!text) return '';
  return 'WCH' + text.padStart(7, '0');
}

function validateOnCallForm_(formData) {
  if (!formData) throw new Error('No form data was received.');
  const data = {
    date: String(formData.date || '').trim(),
    procedure: String(formData.procedure || '').trim(),
    maName: String(formData.maName || '').trim(),
    moName: String(formData.moName || '').trim(),
    wch: normalizeOnCallWch_(formData.wch),
    complication: String(formData.complication || '').trim()
  };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(data.date)) throw new Error('Please choose a valid shift date.');
  if (!data.procedure) throw new Error('Please select a procedure.');
  if (!data.maName) throw new Error('Please select the MA on-call.');
  // MO, WCH and complication are optional.
  return data;
}

function toNoonDate_(dateText) {
  const p = String(dateText).split('-').map(Number);
  const d = new Date(p[0], p[1] - 1, p[2], 12, 0, 0);
  if (isNaN(d.getTime())) throw new Error('Please enter a valid shift date.');
  return d;
}

/* ---------- page data ---------- */

function readOnCallEntries_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  if (lastRow < OC_FIRST_ROW) return [];
  const n = lastRow - OC_FIRST_ROW + 1;
  const dates = sheet.getRange(OC_FIRST_ROW, 23, n, 1).getValues();        // W (real dates)
  const disp = sheet.getRange(OC_FIRST_ROW, 23, n, 12).getDisplayValues(); // W:AH
  const memo = new Map();
  const out = [];

  for (let i = 0; i < n; i++) {
    const d = disp[i];
    if (!(String(d[0]).trim() || String(d[1]).trim() || String(d[6]).trim() ||
          String(d[8]).trim() || String(d[10]).trim() || String(d[11]).trim())) continue;

    const v = dates[i][0];
    let dateKey = '';
    if (v instanceof Date && !isNaN(v.getTime())) {
      const t = v.getTime();
      dateKey = memo.get(t);
      if (!dateKey) { dateKey = Utilities.formatDate(v, tz, 'yyyy-MM-dd'); memo.set(t, dateKey); }
    } else if (String(d[0]).trim()) {
      dateKey = normalizeOnCallDate_(d[0]);
    }

    out.push({
      rowNumber: i + OC_FIRST_ROW,
      date: dateKey,
      dateDisplay: d[0] || '',
      procedure: d[1] || '',
      maName: d[6] || '',
      moName: d[8] || '',
      wch: d[10] || '',
      complication: d[11] || ''
    });
  }
  return out;
}

/** Load dropdown options and today's/yesterday's on-call entries. */
function getOnCallPageData() {
  const sheet = getOnCallSheet_();
  const tz = getTz_();
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const yesterday = Utilities.formatDate(new Date(now.getTime() - 86400000), tz, 'yyyy-MM-dd');
  const lists = getOnCallOptionLists_(false);
  const entries = readOnCallEntries_(sheet, tz);

  const todayEntries = [];
  const yesterdayEntries = [];
  entries.forEach(e => {
    if (e.date === today) todayEntries.push(e);
    else if (e.date === yesterday) yesterdayEntries.push(e);
  });

  return {
    today: today,
    yesterday: yesterday,
    procedureOptions: lists.procedure,
    maOptions: lists.ma,
    moOptions: lists.mo,
    complicationOptions: lists.complication,
    todayEntries: todayEntries,
    yesterdayEntries: yesterdayEntries,
    allEntries: entries,
    todayCount: todayEntries.length,
    yesterdayCount: yesterdayEntries.length,
    currentMonth: today.slice(0, 7),
    currentYear: Number(today.slice(0, 4)),
    
  };
}

function safePageData_() {
  try { return getOnCallPageData(); } catch (e) { return null; }
}

/* ---------- writing entries ---------- */

/** Batched write of W:X, AC, AE, AG:AH for consecutive rows (4 API calls total). */
function writeOnCallRows_(sheet, startRow, entries) {
  const k = entries.length;
  sheet.getRange(startRow, 23, k, 2).setValues(entries.map(e => [toNoonDate_(e.date), e.procedure]));
  sheet.getRange(startRow, 23, k, 1).setNumberFormat('dd/MM/yyyy');
  sheet.getRange(startRow, 29, k, 1).setValues(entries.map(e => [e.maName]));
  sheet.getRange(startRow, 31, k, 1).setValues(entries.map(e => [e.moName]));
  sheet.getRange(startRow, 33, k, 2).setValues(entries.map(e => [e.wch, e.complication]));
}

/** Kept for compatibility. */
function writeOnCallEntry_(sheet, row, data) {
  writeOnCallRows_(sheet, row, [data]);
}

/**
 * Insert entries at row 14. Existing V:AH rows are shifted down with ONE copy
 * (not one copy per row), so columns outside V:AH are never touched.
 */
function insertOnCallEntries_(sheet, entries) {
  const k = entries.length;
  const lastRow = sheet.getLastRow();
  let lastData = OC_FIRST_ROW - 1;
  let needShift = false;

  if (lastRow >= OC_FIRST_ROW) {
    const scan = sheet.getRange(OC_FIRST_ROW, OC_FIRST_COL, lastRow - OC_FIRST_ROW + 1, OC_WIDTH).getDisplayValues();
    const filled = row => row.some(v => String(v || '').trim() !== '');
    for (let i = scan.length - 1; i >= 0; i--) {
      if (filled(scan[i])) { lastData = OC_FIRST_ROW + i; break; }
    }
    for (let i = 0; i < Math.min(k, scan.length); i++) {
      if (filled(scan[i])) { needShift = true; break; }
    }
  }

  const lastNeeded = Math.max(lastData, OC_FIRST_ROW - 1) + (needShift ? k : 0);
  const maxRows = sheet.getMaxRows();
  if (lastNeeded > maxRows) sheet.insertRowsAfter(maxRows, lastNeeded - maxRows);

  if (needShift) {
    const height = lastData - OC_FIRST_ROW + 1;
    sheet.getRange(OC_FIRST_ROW, OC_FIRST_COL, height, OC_WIDTH).copyTo(
      sheet.getRange(OC_FIRST_ROW + k, OC_FIRST_COL, height, OC_WIDTH),
      SpreadsheetApp.CopyPasteType.PASTE_NORMAL,
      false
    );
  }

  sheet.getRange(OC_FIRST_ROW, OC_FIRST_COL, k, OC_WIDTH).clearContent();
  sheet.getRange(OC_FIRST_ROW, 24, k, 3).mergeAcross(); // X:Z per row
  writeOnCallRows_(sheet, OC_FIRST_ROW, entries);
}

/** Save several new entries in one operation. Returns fresh page data too. */
function submitOnCallForms(formDataList) {
  if (!Array.isArray(formDataList) || formDataList.length === 0) throw new Error('There are no procedures to submit.');
  if (formDataList.length > 50) throw new Error('Please submit no more than 50 procedures at a time.');

  // Validate everything first. If one item is invalid, nothing is written.
  const entries = formDataList.map((item, index) => {
    try { return validateOnCallForm_(item); }
    catch (error) { throw new Error('Procedure ' + (index + 1) + ': ' + error.message); }
  });

  withLock_(30000, () => {
    insertOnCallEntries_(getOnCallSheet_(), entries);
    SpreadsheetApp.flush();
  });

  return {
    success: true,
    count: entries.length,
    message: entries.length + ' on-call entr' + (entries.length === 1 ? 'y' : 'ies') + ' saved successfully.',
    pageData: safePageData_()
  };
}

/** Single-entry save (kept for compatibility). */
function submitOnCallForm(formData) {
  const result = submitOnCallForms([formData]);
  result.message = 'On-call entry saved successfully.';
  return result;
}

/**
 * Update an existing entry without moving other rows.
 * `expected` (optional) is what the page loaded; if the row has since changed
 * (e.g. someone else submitted and rows shifted) the update is refused.
 */
function updateOnCallForm(rowNumber, formData, expected) {
  const row = Number(rowNumber);
  if (!Number.isInteger(row) || row < OC_FIRST_ROW) throw new Error('Invalid history row. Please refresh and try again.');
  const data = validateOnCallForm_(formData);

  withLock_(15000, () => {
    const sheet = getOnCallSheet_();
    if (row > sheet.getLastRow()) throw new Error('This entry no longer exists. Please refresh the history.');

    const range = sheet.getRange(row, 23, 1, 12);
    const d = range.getDisplayValues()[0];
    if (![d[0], d[1], d[6], d[8], d[10], d[11]].some(v => String(v || '').trim() !== '')) {
      throw new Error('This entry appears to have moved or been deleted. Please refresh the history.');
    }

    if (expected) {
      const v = range.getValues()[0][0];
      const dateKey = (v instanceof Date && !isNaN(v.getTime()))
        ? Utilities.formatDate(v, getTz_(), 'yyyy-MM-dd')
        : normalizeOnCallDate_(d[0]);
      const same = (a, b) => String(a || '').trim() === String(b || '').trim();
      if (!(same(dateKey, expected.date) && same(d[1], expected.procedure) && same(d[6], expected.maName) &&
            same(d[8], expected.moName) && same(d[10], expected.wch) && same(d[11], expected.complication))) {
        throw new Error('This entry was changed or moved by someone else. Please refresh the history and try again.');
      }
    }

    writeOnCallRows_(sheet, row, [data]);
    SpreadsheetApp.flush();
  });

  return { success: true, message: 'On-call entry updated successfully.', pageData: safePageData_() };
}

/* ---------- rosters ---------- */

function validMonth_(monthNumber) {
  const month = Number(monthNumber);
  if (!Number.isInteger(month) || month < 1 || month > 12) throw new Error('Please select a valid month.');
  return month;
}

/**
 * One call returns BOTH rosters (MA + MO) for a month, 31 rows each, plus the
 * staff lists. The page caches this per month, so date changes are instant.
 */
function getOnCallRosterBundle(monthNumber, yearHint) {
  const month = validMonth_(monthNumber);
  const sheet = getOnCallSheet_();
  const year = Number(yearHint) || Number(Utilities.formatDate(new Date(), getTz_(), 'yyyy'));
  const col = 54 + (month - 1) * 2; // BB, BD, BF ... (date), next column = name
  const ma = sheet.getRange(OC_ROSTER.MA.startRow, col, 31, 2).getDisplayValues();
  const mo = sheet.getRange(OC_ROSTER.MO.startRow, col, 31, 2).getDisplayValues();
  const lists = getOnCallOptionLists_(false);
  const map = r => ({ l: String(r[0] || '').trim(), n: String(r[1] || '').trim() });
  return { month: month, year: year, ma: ma.map(map), mo: mo.map(map), maOptions: lists.ma, moOptions: lists.mo };
}

/** Save only changed assignments, writing consecutive days in single calls. */
function saveRoster_(type, monthNumber, assignments) {
  const cfg = OC_ROSTER[type];
  const month = validMonth_(monthNumber);
  if (!Array.isArray(assignments)) throw new Error('No roster changes were received.');

  return withLock_(15000, () => {
    const sheet = getOnCallSheet_();
    const year = Number(Utilities.formatDate(new Date(), getTz_(), 'yyyy'));
    const daysInMonth = new Date(year, month, 0).getDate();
    const allowed = new Set(getOnCallOptionLists_(true)[cfg.list].map(n => n.toLocaleLowerCase()));
    const col = 55 + (month - 1) * 2; // BC, BE, BG ...
    const seen = new Set();

    const items = assignments.map(item => {
      const day = Number(item && item.day);
      const name = String(item && item[cfg.field] || '').trim();
      if (!Number.isInteger(day) || day < 1 || day > daysInMonth) throw new Error('Invalid day in ' + cfg.label + ' roster update.');
      if (seen.has(day)) throw new Error('Duplicate day in ' + cfg.label + ' roster update.');
      seen.add(day);
      if (name && !allowed.has(name.toLocaleLowerCase())) {
        throw new Error('The selected ' + cfg.label + ' "' + name + '" is not in ' + cfg.range + '. Refresh and try again.');
      }
      return { day: day, name: name };
    }).sort((a, b) => a.day - b.day);

    // Group consecutive days into runs -> one setValues per run.
    const runs = [];
    items.forEach(item => {
      const run = runs[runs.length - 1];
      if (run && run[run.length - 1].day === item.day - 1) run.push(item); else runs.push([item]);
    });
    runs.forEach(run => {
      sheet.getRange(cfg.startRow + run[0].day - 1, col, run.length, 1).setValues(run.map(r => [r.name]));
    });

    SpreadsheetApp.flush();
    return {
      success: true,
      message: items.length
        ? cfg.label + ' roster updated successfully (' + items.length + ' assignment' + (items.length === 1 ? '' : 's') + ').'
        : 'No changes to save.'
    };
  });
}

function saveOnCallRosterMonth(monthNumber, assignments) {
  const r = saveRoster_('MA', monthNumber, assignments);
  r.message = r.message.replace(/^MA roster/, 'Roster');
  return r;
}
function saveOnCallMORosterMonth(monthNumber, assignments) { return saveRoster_('MO', monthNumber, assignments); }

/* ---------- compatibility wrappers (old function names) ---------- */

function rosterMonthLegacy_(type, monthNumber) {
  const b = getOnCallRosterBundle(monthNumber);
  const cfg = OC_ROSTER[type];
  const rows = b[cfg.list];
  const n = new Date(b.year, b.month, 0).getDate();
  const out = {
    month: b.month,
    monthName: Utilities.formatDate(new Date(b.year, b.month - 1, 1), getTz_(), 'MMMM'),
    year: b.year,
    days: Array.from({ length: n }, (_, i) => {
      const d = { day: i + 1, label: rows[i].l || String(i + 1) };
      d[cfg.field] = rows[i].n;
      return d;
    })
  };
  out[cfg.list + 'Options'] = b[cfg.list + 'Options'];
  return out;
}
function getOnCallRosterMonth(monthNumber) { return rosterMonthLegacy_('MA', monthNumber); }
function getOnCallMORosterMonth(monthNumber) { return rosterMonthLegacy_('MO', monthNumber); }

function rosterForDateLegacy_(type, dateValue) {
  const m = String(dateValue || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Please select a valid shift date.');
  const year = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
  if (month < 1 || month > 12 || day < 1 || day > new Date(year, month, 0).getDate()) {
    throw new Error('The selected shift date is invalid.');
  }
  const cfg = OC_ROSTER[type];
  const b = getOnCallRosterBundle(month, year);
  const name = b[cfg.list][day - 1].n;
  const matched = b[cfg.list + 'Options'].find(n => n.toLocaleLowerCase() === name.toLocaleLowerCase());
  const out = {
    date: String(dateValue),
    assigned: Boolean(name),
    message: name ? cfg.label + ' assigned from the on-call roster.' : 'No ' + cfg.label + ' is assigned in the roster for this date.'
  };
  out[cfg.field] = matched || name;
  return out;
}
function getOnCallRosterMAForDate(dateValue) { return rosterForDateLegacy_('MA', dateValue); }
function getOnCallRosterMOForDate(dateValue) { return rosterForDateLegacy_('MO', dateValue); }
