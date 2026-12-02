


/* =========================================================
   CLINIC WRAPPED - ON-CALL RECAP BACKEND
   Separate file: ClinicWrapped.gs
   Reads PROCEDURE (Clinic), ONCALL 1, EMOT, ELOT and WARD11D.
========================================================= */

function cwGetOptions() {
  // Only staff with the ACTIVE checkbox checked in the official STAFF register.
  var directory = cwGetStaffMasterData(new Date().getFullYear());
  var activePeople = (directory.active || []).slice();
  var roleOrder = { 'SURGEON': 0, 'MO': 1, 'MA': 2 };
  activePeople.sort(function(a,b) {
    var ra = Object.prototype.hasOwnProperty.call(roleOrder, a.category) ? roleOrder[a.category] : 9;
    var rb = Object.prototype.hasOwnProperty.call(roleOrder, b.category) ? roleOrder[b.category] : 9;
    return ra - rb || a.name.localeCompare(b.name);
  });
  var names = activePeople.map(function(person) { return person.name; });
  var titles = {};
  activePeople.forEach(function(person) {
    titles[person.name] = person.category === 'MO' ? 'DR' : person.category;
  });
  return {staff:names, staffTitles:titles, defaultYear:new Date().getFullYear()};
}

/**
 * Cached public entry point. Same staff/year requests reuse the recap for
 * three minutes. Oversized payloads skip caching to respect CacheService limits.
 */
function cwGetWrappedData(staffName, year) {
  staffName = String(staffName || '').trim();
  year = Number(year);
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, staffName + '|' + year);
  var cacheKey = 'cwRecap_v2_' + Utilities.base64EncodeWebSafe(digest).slice(0, 40);
  var cache = CacheService.getScriptCache();
  try {
    var cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (cacheReadError) {}
  var result = cwGetWrappedDataFresh_(staffName, year);
  try {
    var serialized = JSON.stringify(result);
    if (serialized && serialized.length <= 95000) cache.put(cacheKey, serialized, 180);
  } catch (cacheWriteError) {}
  return result;
}

function cwGetWrappedDataFresh_(staffName, year) {
  staffName = String(staffName || '').trim();
  year = Number(year);
  var clinicOnly = staffName === '__CLINIC__';
  if (!staffName) throw new Error('Please select a recap type or staff member.');
  if (!year || year < 2000 || year > 2100) throw new Error('Please select a valid year.');

  var targetKey = clinicOnly ? null : cwNameKey_(staffName);
  var staffService = clinicOnly ? null : cwGetStaffService_(staffName, year);
  var allRecords = [];
  var ss = getSS_();

  // Clinic records are stored in PROCEDURE!F:AE from row 25 onward.
  // Mapping from the main census: H=date, P=procedure, Q=complication,
  // AB/AC=staff 1/staff 2, AE=WCH number.
  var clinicSheet = ss.getSheetByName('PROCEDURE');
  if (clinicSheet && clinicSheet.getLastRow() >= 25) {
    var clinicLast = clinicSheet.getLastRow();
    var clinicRows = clinicSheet.getRange(25, 6, clinicLast - 24, 26).getValues();
    clinicRows.forEach(function(row, index) {
      var date = cwParseDate_(row[2]);       // H
      var procedure = String(row[10] == null ? '' : row[10]).trim(); // P
      var complication = String(row[11] == null ? '' : row[11]).trim(); // Q
      var staff1 = String(row[22] == null ? '' : row[22]).trim(); // AB
      var staff2 = String(row[23] == null ? '' : row[23]).trim(); // AC
      var wch = String(row[25] == null ? '' : row[25]).trim(); // AE
      if (!date || date.getFullYear() !== year || !procedure) return;
      allRecords.push({
        dateKey:cwDateKey_(date), dateLabel:cwDateLabel_(date),
        month:date.getMonth(), monthLabel:cwMonthNames_()[date.getMonth()],
        weekday:['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'][date.getDay()],
        procedure:procedure, staff1:staff1, staff2:staff2, wch:wch,
        complication:complication, location:'Clinic', sourceRow:25+index
      });
    });
  }

  // The same qualifying records feed both clinic-wide and personal recaps.
  cwSheetConfig_().forEach(function(cfg) {
    var sh = ss.getSheetByName(cfg.name);
    if (!sh) return;
    var last = sh.getLastRow();
    if (last < cfg.startRow) return;

    // W:AH = 12 columns: W date, X procedure, AC staff 1, AE staff 2,
    // AG WCH number, AH complication.
    var rows = sh.getRange(cfg.startRow, 23, last - cfg.startRow + 1, 12).getValues();
    rows.forEach(function(row, index) {
      var date = cwParseDate_(row[0]);
      var procedure = String(row[1] == null ? '' : row[1]).trim();
      var staff1 = String(row[6] == null ? '' : row[6]).trim();
      var staff2 = String(row[8] == null ? '' : row[8]).trim();
      var wch = String(row[10] == null ? '' : row[10]).trim();
      var complication = String(row[11] == null ? '' : row[11]).trim();
      if (!date || date.getFullYear() !== year || !procedure) return;

      allRecords.push({
        dateKey: cwDateKey_(date), dateLabel: cwDateLabel_(date),
        month: date.getMonth(), monthLabel: cwMonthNames_()[date.getMonth()],
        weekday: ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'][date.getDay()],
        procedure: procedure, staff1: staff1, staff2: staff2,
        wch: wch, complication: complication, location: cfg.name,
        sourceRow: cfg.startRow + index
      });
    });
  });

  allRecords.sort(function(a,b) { return a.dateKey.localeCompare(b.dateKey); });
  var personalRecords = clinicOnly ? [] : allRecords.filter(function(r) {
    return cwNameKey_(r.staff1) === targetKey || cwNameKey_(r.staff2) === targetKey;
  });

  return {
    staff: clinicOnly ? 'Orthopaedic Paediatric' : staffName,
    staffTitle: clinicOnly ? 'WHOLE DEPARTMENT' : (cwGetStaffTitleMap_([staffName])[staffName] || 'TEAM MEMBER'),
    isClinic: clinicOnly,
    year: year,
    clinic: (function() {
      var summary = cwBuildSummary_(allRecords, null, year);
      summary.staffChanges = cwGetStaffChanges_(year);
      return summary;
    })(),
    personal: clinicOnly ? null : (function() {
      var summary = cwApplyOnCallSummary_(cwBuildSummary_(personalRecords, targetKey, year), allRecords, targetKey);
      // Slide 4 CMR total is sourced from LOGALL, not the individual work-area tabs.
      summary.cmrProcedures = cwCountCmrProcedures_(staffName, year);
      return summary;
    })(),
    staffService: staffService
  };
}


/**
 * Count CMR procedures for one staff member from LOGALL.
 * LOGALL mapping: B = date, C = procedure/category, E = Staff 1, F = Staff 2.
 * Each qualifying row is counted once, even if the staff name appears in both E and F.
 */
function cwCountCmrProcedures_(staffName, year) {
  var targetKey = cwNameKey_(staffName);
  if (!targetKey) return 0;

  var ss = getSS_();
  var sh = ss.getSheetByName('LOGALL');
  if (!sh) return 0;

  var startRow = 7; // LOGALL data begins at row 7.
  var lastRow = sh.getLastRow();
  if (lastRow < startRow) return 0;

  // Read B:F so indexes map to B=date, C=procedure, E=Staff 1, F=Staff 2.
  var rows = sh.getRange(startRow, 2, lastRow - startRow + 1, 5).getValues();
  var count = 0;

  rows.forEach(function(row) {
    var date = cwParseDate_(row[0]);
    var procedure = String(row[1] == null ? '' : row[1]).trim();
    var staff1 = cwNameKey_(row[3]);
    var staff2 = cwNameKey_(row[4]);

    if (!date || date.getFullYear() !== Number(year)) return;
    if (procedure.toUpperCase().indexOf('CMR') === -1) return;
    if (staff1 === targetKey || staff2 === targetKey) count++;
  });

  return count;
}

function cwBuildSummary_(records, targetKey, year) {
  var dutySet = {};
  var patientSet = {};
  var monthCases = Array(12).fill(0);
  var monthDuties = Array(12).fill(0);
  var procedureCounts = {};
  var buddyCases = {};
  var complicationCounts = {};
  var dayCases = {};
  var weekdayDuties = {};
  var locationCases = {};
  var staffSet = {};

  records.forEach(function(r) {
    if (!dutySet[r.dateKey]) {
      dutySet[r.dateKey] = true;
      monthDuties[r.month]++;
      weekdayDuties[r.weekday] = (weekdayDuties[r.weekday] || 0) + 1;
    }
    monthCases[r.month]++;
    procedureCounts[r.procedure] = (procedureCounts[r.procedure] || 0) + 1;
    dayCases[r.dateKey] = (dayCases[r.dateKey] || 0) + 1;
    locationCases[r.location] = (locationCases[r.location] || 0) + 1;
    if (r.wch) patientSet[r.wch.toUpperCase()] = true;
    if (r.staff1) staffSet[cwNameKey_(r.staff1)] = r.staff1;
    if (r.staff2) staffSet[cwNameKey_(r.staff2)] = r.staff2;
    if (r.complication) complicationCounts[r.complication] = (complicationCounts[r.complication] || 0) + 1;

    if (targetKey) {
      var buddy = cwNameKey_(r.staff1) === targetKey ? r.staff2 : r.staff1;
      if (buddy && cwNameKey_(buddy) !== targetKey) {
        var bk = cwNameKey_(buddy);
        if (!buddyCases[bk]) buddyCases[bk] = { name:buddy, cases:0, dates:{} };
        buddyCases[bk].cases++;
        buddyCases[bk].dates[r.dateKey] = true;
      }
    }
  });

  var buddies = Object.keys(buddyCases).map(function(k) {
    return { name:buddyCases[k].name, proceduresTogether:buddyCases[k].cases,
      sharedOnCallDates:Object.keys(buddyCases[k].dates).length };
  }).sort(function(a,b) { return b.proceduresTogether-a.proceduresTogether || b.sharedOnCallDates-a.sharedOnCallDates; }).slice(0,5);

  // ONCALL 1 collaboration summary. Pair frequency is unique on-call dates;
  // proceduresTogether is the number of ONCALL 1 procedure records shared.
  var shiftPairCounts = {};
  var onCallDateSet = {};
  var onCallProcedureCount = 0;
  if (targetKey) {
    records.forEach(function(r) {
      if (r.location !== 'ONCALL 1') return;
      onCallDateSet[r.dateKey] = true;
      onCallProcedureCount++;
      var selectedIsMA = cwNameKey_(r.staff1) === targetKey;
      var selectedIsMO = cwNameKey_(r.staff2) === targetKey;
      if (!selectedIsMA && !selectedIsMO) return;
      var partner = selectedIsMA ? r.staff2 : r.staff1;
      if (!partner || cwNameKey_(partner) === targetKey) return;
      var partnerTitle = selectedIsMA ? 'MO' : 'MA';
      var partnerKey = cwNameKey_(partner);
      if (!shiftPairCounts[partnerKey]) {
        shiftPairCounts[partnerKey] = {name:partner, title:partnerTitle, dates:{}, proceduresTogether:0};
      }
      shiftPairCounts[partnerKey].dates[r.dateKey] = true;
      shiftPairCounts[partnerKey].proceduresTogether++;
    });
  }
  var allShiftPartners = Object.keys(shiftPairCounts).map(function(k) {
    var item = shiftPairCounts[k];
    return {name:item.name, title:item.title,
      frequency:Object.keys(item.dates).length,
      sharedOnCallDates:Object.keys(item.dates).length,
      proceduresTogether:item.proceduresTogether};
  }).sort(function(a,b) {
    return b.frequency-a.frequency || b.proceduresTogether-a.proceduresTogether || a.name.localeCompare(b.name);
  });
  var shiftPartners = allShiftPartners.slice(0,5);
  var leastShiftPartner = allShiftPartners.length ? allShiftPartners[allShiftPartners.length-1] : null;

  var procedures = Object.keys(procedureCounts).map(function(k) { return {name:k,count:procedureCounts[k]}; })
    .sort(function(a,b) { return b.count-a.count || a.name.localeCompare(b.name); }).slice(0,8);
  var complications = Object.keys(complicationCounts).map(function(k) { return {name:k,count:complicationCounts[k]}; })
    .sort(function(a,b) { return b.count-a.count || a.name.localeCompare(b.name); }).slice(0,8);
  var locationLabels = {
    'ONCALL 1':'On-call', 'EMOT':'Emergency OT', 'ELOT':'Elective OT',
    'WARD11D':'Ward', 'Clinic':'Clinic'
  };
  var locations = Object.keys(locationCases).map(function(k) { return {name:locationLabels[k] || k,count:locationCases[k]}; })
    .sort(function(a,b) { return b.count-a.count || a.name.localeCompare(b.name); });
  var otTotal = (locationCases.EMOT || 0) + (locationCases.ELOT || 0);
  var complicationReview = cwBuildComplicationReview_(records, year);

  var bestDay = {date:'—',count:0};
  Object.keys(dayCases).forEach(function(k) { if (dayCases[k] > bestDay.count) bestDay = {date:k,count:dayCases[k]}; });
  var bestMonthIndex = -1;
  monthCases.forEach(function(n,i) { if (bestMonthIndex < 0 || n > monthCases[bestMonthIndex]) bestMonthIndex = i; });
  var activeWeekday = '—', weekdayMax = 0;
  Object.keys(weekdayDuties).forEach(function(k) { if (weekdayDuties[k] > weekdayMax) { weekdayMax=weekdayDuties[k]; activeWeekday=k; } });
  var monthNames = cwMonthNames_();

  return {
    totalCases:records.length,
    totalDuties:Object.keys(dutySet).length,
    uniquePatients:Object.keys(patientSet).length,
    staffInvolved:Object.keys(staffSet).length,
    staffNames:Object.keys(staffSet).map(function(key) { return staffSet[key]; }).sort(function(a,b) { return a.localeCompare(b); }),
    months:monthNames.map(function(name,i) { return {month:name,cases:monthCases[i],duties:monthDuties[i]}; }),
    busiestMonth:bestMonthIndex >= 0 && records.length ? {month:monthNames[bestMonthIndex],cases:monthCases[bestMonthIndex],duties:monthDuties[bestMonthIndex]} : null,
    recordDay:bestDay,
    busiestWeekday:activeWeekday,
    procedures:procedures,
    buddies:buddies,
    shiftPartners:shiftPartners,
    shiftPartnerCount:allShiftPartners.length,
    leastShiftPartner:leastShiftPartner,
    onCallDuties:Object.keys(onCallDateSet).length,
    onCallProcedures:onCallProcedureCount,
    complications:complications,
    complicationReview:complicationReview,
    locations:locations,
    otTotal:otTotal
  };
}


/**
 * Rebuild Slide 9 directly from the complete qualifying ONCALL 1 dataset.
 * This deliberately does not depend on the personalRecords subset or the
 * generic summary loop, preventing the on-call figures from being lost when
 * personal records are filtered or their field names are changed.
 */
function cwApplyOnCallSummary_(summary, allRecords, targetKey) {
  var dateSet = {};
  var procedureCount = 0;
  var pairMap = {};

  (allRecords || []).forEach(function(r) {
    if (String(r.location || '').trim().toUpperCase() !== 'ONCALL 1') return;

    var staff1Key = cwNameKey_(r.staff1);
    var staff2Key = cwNameKey_(r.staff2);
    var isStaff1 = !!targetKey && staff1Key === targetKey;
    var isStaff2 = !!targetKey && staff2Key === targetKey;
    if (!isStaff1 && !isStaff2) return;

    // Count only records actually associated with the selected staff member.
    if (r.dateKey) dateSet[r.dateKey] = true;
    procedureCount++;

    var partner = isStaff1 ? r.staff2 : r.staff1;
    var partnerKey = cwNameKey_(partner);
    if (!partnerKey || partnerKey === targetKey) return;

    if (!pairMap[partnerKey]) {
      pairMap[partnerKey] = {
        name: partner,
        title: isStaff1 ? 'MO' : 'MA',
        dates: {},
        proceduresTogether: 0
      };
    }
    if (r.dateKey) pairMap[partnerKey].dates[r.dateKey] = true;
    pairMap[partnerKey].proceduresTogether++;
  });

  var allPartners = Object.keys(pairMap).map(function(key) {
    var item = pairMap[key];
    var frequency = Object.keys(item.dates).length;
    return {
      name: item.name,
      title: item.title,
      frequency: frequency,
      sharedOnCallDates: frequency,
      proceduresTogether: item.proceduresTogether
    };
  }).sort(function(a, b) {
    return b.frequency - a.frequency ||
      b.proceduresTogether - a.proceduresTogether ||
      a.name.localeCompare(b.name);
  });

  summary.onCallDuties = Object.keys(dateSet).length;
  summary.onCallProcedures = procedureCount;
  summary.shiftPartners = allPartners.slice(0, 5);
  summary.shiftPartnerCount = allPartners.length;
  summary.leastShiftPartner = allPartners.length ? allPartners[allPartners.length - 1] : null;
  return summary;
}


var CW_STAFF_MASTER_CACHE_ = {};

function cwGetStaffMasterData(year) {
  year = Number(year || new Date().getFullYear());
  if (CW_STAFF_MASTER_CACHE_[year]) return CW_STAFF_MASTER_CACHE_[year];
  var ss = getSS_();
  var sh = ss.getSheetByName('STAFF');
  var result = { staff:[], active:[], activeRoster:[], joined:[], departed:[], milestones:[], validation:[], counts:{MA:0,MO:0,SURGEON:0} };
  if (!sh || sh.getLastRow() < 15) return result;

  // STAFF register source:
  // MA: H=start date, I=name, J=end date, L=active checkbox.
  // MO: M=start date, N=name, O=end date, Q=active checkbox.
  // Surgeon: R=start date, S=name, T=end date, V=active checkbox.
  // All three blocks are read from row 15 through the last used STAFF row.
  var groups = [
    {category:'MA', startCol:8, width:5, activeOffset:4},
    {category:'MO', startCol:13, width:5, activeOffset:4},
    {category:'SURGEON', startCol:18, width:5, activeOffset:4}
  ];
  var rowCount = sh.getLastRow() - 14;
  var yearStart = new Date(year,0,1);
  var yearEnd = new Date(year,11,31,23,59,59,999);
  var seen = {};

  function anniversaryInYear(firstDate, targetYear) {
    // Preserve Feb 29 anniversaries in non-leap years as Feb 28.
    var month = firstDate.getMonth();
    var day = firstDate.getDate();
    var lastDay = new Date(targetYear, month + 1, 0).getDate();
    return new Date(targetYear, month, Math.min(day, lastDay));
  }

  groups.forEach(function(g) {
    var values = sh.getRange(15,g.startCol,rowCount,g.width).getValues();
    values.forEach(function(row,i) {
      var first = cwParseDate_(row[0]);
      var name = String(row[1] == null ? '' : row[1]).trim();
      var last = cwParseDate_(row[2]);
      var active = row[g.activeOffset] === true;
      if (!name) {
        if (first || last || row[g.activeOffset] === true) result.validation.push({row:i+15,category:g.category,name:'',issue:'Date or active checkbox exists without a staff name'});
        return;
      }
      var key = cwNameKey_(name);
      var person = {name:name,category:g.category,firstDate:first,lastDate:last,active:active,row:i+15};
      result.staff.push(person);
      if (active) {
        result.active.push(person);
        result.counts[g.category]++;
        var serviceMonths = 0;
        if (first && first <= yearEnd) {
          serviceMonths = (yearEnd.getFullYear()-first.getFullYear())*12 + yearEnd.getMonth()-first.getMonth();
          if (yearEnd.getDate() < first.getDate()) serviceMonths--;
          serviceMonths = Math.max(0, serviceMonths);
        }
        var serviceYears = Math.floor(serviceMonths/12), remainingMonths = serviceMonths%12;
        var serviceLabel = first ? (serviceYears ? serviceYears+' year'+(serviceYears===1?'':'s') : '') : 'Duration unavailable';
        if (first && remainingMonths) serviceLabel += (serviceLabel ? ' ' : '')+remainingMonths+' month'+(remainingMonths===1?'':'s');
        if (first && !serviceLabel) serviceLabel = 'Less than 1 month';
        result.activeRoster.push({
          name:name, title:g.category, firstDay:first?cwDateLabel_(first):null,
          durationLabel:serviceLabel, serviceMonths:serviceMonths, active:true, row:i+15
        });
      }
      if (seen[key]) {
        result.validation.push({row:i+15,category:g.category,name:name,issue:'Duplicate staff name also listed in '+seen[key]+' registry'});
      } else seen[key] = g.category;
      if (first && first >= yearStart && first <= yearEnd) result.joined.push({name:name,title:g.category,date:cwDateLabel_(first)});
      if (last && last >= yearStart && last <= yearEnd) {
        var completedMonths = 0;
        if (first && last >= first) {
          completedMonths = (last.getFullYear()-first.getFullYear())*12 + last.getMonth()-first.getMonth();
          if (last.getDate() < first.getDate()) completedMonths--;
          completedMonths = Math.max(0, completedMonths);
        }
        var completedYears = Math.floor(completedMonths/12), remainingMonths = completedMonths%12;
        var departedDuration = first ? (completedYears ? completedYears+' year'+(completedYears===1?'':'s') : '') : 'Duration unavailable';
        if (first && remainingMonths) departedDuration += (departedDuration ? ' ' : '')+remainingMonths+' month'+(remainingMonths===1?'':'s');
        if (first && !departedDuration) departedDuration = 'Less than 1 month';
        result.departed.push({name:name,title:g.category,date:cwDateLabel_(last),firstDay:first?cwDateLabel_(first):null,
          durationLabel:first?departedDuration:'Duration unavailable',serviceMonths:completedMonths});
      }
      if (first && last && last < first) result.validation.push({row:i+15,category:g.category,name:name,issue:'End date is earlier than start date'});
      if (active && last) result.validation.push({row:i+15,category:g.category,name:name,issue:'Active checkbox is TRUE but an end date is recorded'});
      if (!active && !last) result.validation.push({row:i+15,category:g.category,name:name,issue:'Active checkbox is FALSE but no end date is recorded'});
      if (!first) result.validation.push({row:i+15,category:g.category,name:name,issue:'Missing or invalid start date'});

      // Show every ACTIVE staff member whose joining anniversary falls in the
      // selected recap year. The active checkbox remains mandatory; there is
      // no longer a restricted list of anniversary years.
      if (active && first && first < yearStart && first <= yearEnd) {
        var years = year - first.getFullYear();
        var anniversary = anniversaryInYear(first, year);
        if (years >= 1 && anniversary >= yearStart && anniversary <= yearEnd) {
          result.milestones.push({
            name:name,
            title:g.category,
            years:years,
            firstDay:cwDateLabel_(first),
            anniversaryDate:cwDateLabel_(anniversary),
            date:cwDateLabel_(anniversary),
            active:active,
            row:i+15
          });
        }
      }
    });
  });
  result.joined.sort(function(a,b){return a.name.localeCompare(b.name);});
  result.departed.sort(function(a,b){return a.name.localeCompare(b.name);});
  result.milestones.sort(function(a,b){return b.years-a.years || a.name.localeCompare(b.name);});
  result.activeRoster.sort(function(a,b){return b.serviceMonths-a.serviceMonths || a.name.localeCompare(b.name);});
  CW_STAFF_MASTER_CACHE_[year] = result;
  return result;
}

/**
 * Whole-department complication review. Counts qualifying complication
 * records once per procedure record. Rates are QI signals, not staff scores.
 */
function cwBuildComplicationReview_(records, year) {
  var sawBurns = 0, sawCutterEligibleProcedures = 0;
  var castEvents = 0, castBackslabProcedures = 0;
  var ss = getSS_();

  // CAST-related numerator: add all values in XCOMP!F11:F18.
  var xcompSheet = ss.getSheetByName('XCOMP');
  if (xcompSheet) {
    var numeratorValues = xcompSheet.getRange('F11:F18').getValues();
    numeratorValues.forEach(function(row) {
      var value = row[0];
      var number = Number(value);
      if (value !== '' && value !== null && isFinite(number)) {
        castEvents += number;
      }
    });
  }

  // CAST-related denominator: use the pre-calculated value in LOGALL!O28.
  var logSheet = ss.getSheetByName('LOGALL');
  if (logSheet) {
    var denominatorValue = logSheet.getRange('O28').getValue();
    var denominatorNumber = Number(denominatorValue);
    castBackslabProcedures = denominatorValue !== '' && denominatorValue !== null && isFinite(denominatorNumber)
      ? denominatorNumber
      : 0;
  }

  // SAW CUTTER denominator: REMOVAL CAST + BIVALVE + SPLIT CAST.
  // Numerator: SAW CUTTER BURN complications within those eligible procedures.
  (records || []).forEach(function(r) {
    var procedure = String(r.procedure || '').toUpperCase();
    var complication = String(r.complication || '').toUpperCase()
      .replace(/[^A-Z0-9]/g, '');
    var isSawCutterEligibleProcedure =
      /\bREMOVAL\s+CAST\b|\bCAST\s+REMOVAL\b|\bBIVALVE\b|\bSPLIT\s+CAST\b/.test(procedure);

    if (isSawCutterEligibleProcedure) {
      sawCutterEligibleProcedures++;
      if (complication.indexOf('SAWCUTTERBURN') !== -1) sawBurns++;
    }
  });

  function rateAndGrade(events, denominator) {
    var rate = denominator ? events / denominator * 100 : null;
    var grade;
    if (denominator < 30) grade = 'Insufficient data';
    else if (events === 0) grade = 'Excellent';
    else if (rate < 1) grade = 'Excellent';
    else if (rate < 3) grade = 'Good';
    else grade = 'Review needed';
    return {events:events, denominator:denominator, rate:rate, grade:grade, minimumDenominator:30};
  }

  return {
    sawCutter:rateAndGrade(sawBurns, sawCutterEligibleProcedures),
    castRelated:rateAndGrade(castEvents, castBackslabProcedures),
    castComplicationCategories:[],
    gradingNote:'SAW CUTTER-related rate = SAW CUTTER BURN / (REMOVAL CAST + BIVALVE + SPLIT CAST). CAST-related numerator is the sum of XCOMP!F11:F18; denominator uses the value in LOGALL!O28. Provisional internal review bands are for quality-improvement discussion only. At least 30 eligible procedures are required before assigning a grade. These are not externally validated clinical benchmarks.'
  };
}

function cwGetStaffChanges_(year) {
  var data = cwGetStaffMasterData(year);
  return {joined:data.joined,departed:data.departed,active:data.active.map(function(p){return {name:p.name,title:p.category};}),
    counts:data.counts,milestones:data.milestones,activeRoster:data.activeRoster,validation:data.validation};
}

function cwGetStaffService_(staffName, year) {
  var data = cwGetStaffMasterData(year);
  var key = cwNameKey_(staffName), match = null;
  data.staff.some(function(p){ if (cwNameKey_(p.name) === key) { match=p; return true; } return false; });
  if (!match) return {found:false,firstDay:null,lastDay:null,activeInYear:false,durationLabel:'Service dates not found'};
  var first=match.firstDate, last=match.lastDate;
  var yearStart=new Date(year,0,1), yearEnd=new Date(year,11,31,23,59,59,999);
  var activeInYear=!!first && first<=yearEnd && (!last || last>=yearStart);
  var serviceEnd=last && last<yearEnd ? last : yearEnd;
  var months=0;
  if (first && serviceEnd>=first) {
    months=(serviceEnd.getFullYear()-first.getFullYear())*12+serviceEnd.getMonth()-first.getMonth();
    if(serviceEnd.getDate()<first.getDate()) months--;
    months=Math.max(0,months);
  }
  var years=Math.floor(months/12), rem=months%12;
  var duration=years?years+' year'+(years===1?'':'s'):'';
  if(rem) duration+=(duration?' ':'')+rem+' month'+(rem===1?'':'s');
  if(!duration && first) duration='Less than 1 month';
  return {found:true,category:match.category,active:match.active,firstDay:first?cwDateLabel_(first):null,lastDay:last?cwDateLabel_(last):null,
    activeInYear:activeInYear,joinedInYear:!!first&&first.getFullYear()===year,leftInYear:!!last&&last.getFullYear()===year,
    durationLabel:first?duration+' by '+year+' year-end':'Service duration unavailable'};
}

function cwSheetConfig_() {
  return [
    {name:'ONCALL 1',startRow:14},
    {name:'EMOT',startRow:13},
    {name:'ELOT',startRow:13},
    {name:'WARD11D',startRow:13}
  ];
}

function cwGetDirectoryNames_() {
  var ss = getSS_(), sh = ss.getSheetByName('STAFF'), names = [];
  if (!sh) return names;
  ['I15:I','N15:N','S15:S'].forEach(function(a1) {
    sh.getRange(a1).getDisplayValues().forEach(function(row) {
      var n = String(row[0] || '').trim(); if (n) names.push(n);
    });
  });
  return names;
}

// Staff title source: MA roster = STAFF!AI13:AJ50; MO roster = STAFF!AF13:AG50.
function cwGetStaffTitleMap_(names) {
  var wanted={},result={},ss=getSS_(),sh=ss.getSheetByName('STAFF');
  (names||[]).forEach(function(n){wanted[cwNameKey_(n)]=n;});
  if(!sh || sh.getLastRow()<15) return result;
  [{category:'MA',col:8},{category:'MO',col:13},{category:'SURGEON',col:18}].forEach(function(g){
    sh.getRange(15,g.col,sh.getLastRow()-14,2).getDisplayValues().forEach(function(row){
      var key=cwNameKey_(row[1]); if(key && wanted[key]) result[wanted[key]]=g.category === 'MO' ? 'DR' : g.category;
    });
  });
  return result;
}

function cwAddName_(arr, seen, value) {
  var name = String(value == null ? '' : value).trim();
  var key = cwNameKey_(name);
  if (name && !seen[key]) { seen[key]=true; arr.push(name); }
}
function cwNameKey_(value) { return String(value || '').trim().replace(/\s+/g,' ').toLocaleLowerCase(); }
function cwParseDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  if (typeof value === 'number' && value > 0) return new Date(Math.round((value - 25569) * 86400000));
  if (!value) return null;
  var s = String(value).trim(), m;
  if ((m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/))) return new Date(Number(m[3]),Number(m[2])-1,Number(m[1]));
  var d = new Date(value);
  return isNaN(d.getTime()) ? null : d;
}
function cwDateKey_(d) { return d.getFullYear()+'-'+('0'+(d.getMonth()+1)).slice(-2)+'-'+('0'+d.getDate()).slice(-2); }
function cwDateLabel_(d) { return ('0'+d.getDate()).slice(-2)+' '+cwMonthNames_()[d.getMonth()]+' '+d.getFullYear(); }
function cwMonthNames_() { return ['January','February','March','April','May','June','July','August','September','October','November','December']; }








