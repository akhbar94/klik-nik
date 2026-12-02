/* =====================================================
   KLIK NIK — PAGE 4: WARD / EMOT / ELOT ENTRY
   Adds records from row 13. Writes only to V:AH.
   W=Date, X:Z=Procedure, AC=combined MA names,
   AE=MO, AG=WCH, AH=Complication.
===================================================== */

const WARD_EMOT_DESTINATIONS_ = {
  WARD: 'WARD11D',
  EMOT: 'EMOT',
  ELOT: 'ELOT'
};

function getWardEmotFormOptions() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const staff = ss.getSheetByName('STAFF');
  const procedureSheet = ss.getSheetByName('ONCALL 1');
  const complicationSheet = ss.getSheetByName('XCOMP');
  if (!staff) throw new Error('Sheet "STAFF" was not found.');
  if (!procedureSheet) throw new Error('Sheet "ONCALL 1" was not found.');
  if (!complicationSheet) throw new Error('Sheet "XCOMP" was not found.');
  return {
    procedures: getWardEmotOptions_(procedureSheet, 'F15:G30'),
    maNames: getWardEmotOptions_(staff, 'I15:K40'),
    moNames: getWardEmotOptions_(staff, 'N15:P40'),
    complications: getWardEmotOptions_(complicationSheet, 'G10:K18')
  };
}

function getWardEmotOptions_(sheet, rangeA1) {
  const seen = new Set();
  return sheet.getRange(rangeA1).getDisplayValues().flat()
    .map(v => String(v || '').trim())
    .filter(v => {
      if (!v) return false;
      const key = v.toLocaleLowerCase();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
}

function submitWardEmotEntry(formData) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!formData) throw new Error('No form data was received.');
    const destination = String(formData.destination || '').toUpperCase().trim();
    const sheetName = WARD_EMOT_DESTINATIONS_[destination];
    if (!sheetName) throw new Error('Please select WARD, EMOT or ELOT.');

    const dateText = String(formData.date || '').trim();
    const procedure = String(formData.procedure || '').trim();
    const maNames = [formData.ma1, formData.ma2, formData.ma3]
      .map(v => String(v || '').trim()).filter(Boolean);
    const uniqueMaNames = maNames.filter((name, index) =>
      maNames.findIndex(other => other.toLocaleLowerCase() === name.toLocaleLowerCase()) === index
    );
    const maValue = uniqueMaNames.join(', ');
    const mo = String(formData.mo || '').trim();
    const complication = String(formData.complication || '').trim();
    const wch = normalizeWardEmotWch_(formData.wch);

    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateText)) throw new Error('Please select a valid date.');
    if (!procedure) throw new Error('Please select a procedure.');
    if (!uniqueMaNames.length) throw new Error('Please select at least MA-1.');

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error('Destination sheet "' + sheetName + '" was not found.');

    const startRow = 13;
    const firstCol = 22; // V
    const colCount = 13; // V:AH
    const target = sheet.getRange(startRow, firstCol, 1, colCount).getDisplayValues()[0];
    if (target.some(v => String(v || '').trim() !== '')) {
      shiftWardEmotBlockDown_(sheet, 1);
    }

    const procedureRange = sheet.getRange(startRow, 24, 1, 3); // X:Z
    if (!procedureRange.isPartOfMerge()) procedureRange.merge();

    const dateParts = dateText.split('-').map(Number);
    const dateValue = new Date(dateParts[0], dateParts[1] - 1, dateParts[2], 12, 0, 0);
    if (isNaN(dateValue.getTime())) throw new Error('Please enter a valid date.');

    sheet.getRange(startRow, 23).setValue(dateValue).setNumberFormat('dd/MM/yyyy'); // W
    sheet.getRange(startRow, 24).setValue(procedure); // X, merged X:Z
    sheet.getRange(startRow, 29).setValue(maValue); // AC
    sheet.getRange(startRow, 31).setValue(mo); // AE
    sheet.getRange(startRow, 33).setValue(wch); // AG
    sheet.getRange(startRow, 34).setValue(complication); // AH
    SpreadsheetApp.flush();

    return { success: true, destination: destination, sheetName: sheetName,
      message: 'Saved successfully to ' + sheetName + ' (row ' + startRow + ').' };
  } finally {
    lock.releaseLock();
  }
}

/** Shift only V:AH down one row; other columns are not moved. */
function shiftWardEmotBlockDown_(sheet, count) {
  const firstRow = 13;
  const firstCol = 22; // V
  const width = 13; // V:AH
  const lastSheetRow = Math.max(sheet.getLastRow(), firstRow);
  const values = sheet.getRange(firstRow, firstCol, lastSheetRow - firstRow + 1, width).getDisplayValues();
  let lastDataRow = firstRow - 1;
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i].some(v => String(v || '').trim() !== '')) {
      lastDataRow = firstRow + i;
      break;
    }
  }
  if (lastDataRow < firstRow) return;
  const needed = lastDataRow + count;
  if (needed > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), needed - sheet.getMaxRows());
  for (let row = lastDataRow; row >= firstRow; row--) {
    sheet.getRange(row, firstCol, 1, width).copyTo(
      sheet.getRange(row + count, firstCol, 1, width),
      SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false
    );
  }
  sheet.getRange(firstRow, firstCol, count, width).clearContent();
}

function normalizeWardEmotWch_(value) {
  let text = String(value || '').trim().toUpperCase();
  if (!text) return '';
  text = text.replace(/^WCH/, '').replace(/\D/g, '').slice(0, 7);
  return text ? 'WCH' + text.padStart(7, '0') : '';
}
