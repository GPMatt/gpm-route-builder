// ─── SheetsConnector.gs ───────────────────────────────────────────────────
// Single source of truth for sheet layout + all read/write access.
// All other .gs files reference WO_COL / getSheet_ / getConfig_ from here —
// Apps Script concatenates every .gs file into one global scope, no imports.

const SPREADSHEET_ID = '1XMpFrb9Qj8p0JACGsov-JGFKadwsH8exu2Ug16INdLA';

// ── WorkOrders tab column map (1-indexed) ──────────────────────────────────
// Columns 1-10 mirror the daily AppFolio CSV export exactly (see WOImporter.gs).
// Columns 11-13 are GPM-only fields, set by a tech flagging a WO as Scheduled
// from the Open Work Orders panel — never touched by the importer.
const WO_COL = {
  WO_NUMBER:          1,
  PROPERTY_ADDRESS:   2,
  UNIT:                3,
  JOB_DESC:            4,
  STATUS_NOTES:        5,
  MAINTENANCE_LIMIT:   6,
  ASSIGNED_USER:       7,
  STATUS:              8,
  APPFOLIO_SCHED_TEXT: 9,  // raw AppFolio text, e.g. "07/06/2026 at 11:00 AM"
  CREATED_AT:         10,
  GPM_SCHED_DATE:     11,  // yyyy-MM-dd — the date this WO is scheduled for TODAY's route
  GPM_SCHED_START:    12,  // HH:mm
  GPM_SCHED_END:      13,  // HH:mm
};

const DAYPLAN_COL = { DATE: 1, TECH: 2, PLAN_JSON: 3, UPDATED_AT: 4 };
const TECHPROP_COL = { TECH: 1, PROPERTY_PREFIX: 2 };

const TERMINAL_STATUSES = ['Completed', 'Cancelled', 'Closed'];

// ─── Sheet access ───────────────────────────────────────────────────────────

// Opened once per execution: openById and the timezone lookup are slow service calls.
let ss_ = null;
let tz_ = null;
function spreadsheet_() { return ss_ || (ss_ = SpreadsheetApp.openById(SPREADSHEET_ID)); }
function timeZone_() { return tz_ || (tz_ = Session.getScriptTimeZone()); }

function getSheet_(name) {
  const sheet = spreadsheet_().getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name + ' — run setupSheets() first.');
  return sheet;
}

// Every read-change-write on the Sheet runs through here. Without it two quick taps
// (or two techs at once) both read the old plan and the second save erases the first.
let lockHeld_ = false;
function withLock_(fn) {
  if (lockHeld_) return fn();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('The route sheet is busy. Please try that again.');
  lockHeld_ = true;
  try {
    const out = fn();
    SpreadsheetApp.flush(); // written before the next person's turn
    return out;
  } finally {
    lockHeld_ = false;
    lock.releaseLock();
  }
}

// Root-cause fix for the bare-integer-WO-Number-becomes-a-Date bug (see
// parseWoNumber_ above): a General-format cell lets Sheets silently
// reinterpret a plain number as a year on write. Forcing the column to
// plain-text format stops that at the source. Called both from
// setupSheets() (whole column, once) and inline before every importer
// write (covers a sheet that predates this fix without needing a manual
// setupSheets() re-run first).
function setWoNumberColumnAsText_(sheet, startRow, numRows) {
  if (numRows <= 0) return;
  sheet.getRange(startRow, WO_COL.WO_NUMBER, numRows, 1).setNumberFormat('@');
}

function getConfig_(key) {
  const sheet = getSheet_('Config');
  const data = sheet.getDataRange().getValues();
  for (const row of data) {
    if (row[0] === key) return row[1];
  }
  return '';
}

// ─── Work order reads ───────────────────────────────────────────────────────

// Parses AppFolio's free-text Scheduled Start ("MM/DD/YYYY at HH:MM AM/PM" or
// bare "MM/DD/YYYY") into a Date, or null if blank/unparseable.
function parseAppFolioSchedText_(text) {
  if (!text) return null;
  const m = String(text).match(/(\d{2})\/(\d{2})\/(\d{4})(?:\s+at\s+(\d{1,2}):(\d{2})\s*(AM|PM))?/i);
  if (!m) return null;
  const [, mm, dd, yyyy, hh, min, ampm] = m;
  let hour = hh ? parseInt(hh, 10) : 0;
  if (ampm) {
    if (/PM/i.test(ampm) && hour !== 12) hour += 12;
    if (/AM/i.test(ampm) && hour === 12) hour = 0;
  }
  return new Date(parseInt(yyyy, 10), parseInt(mm, 10) - 1, parseInt(dd, 10), hour, min ? parseInt(min, 10) : 0);
}

function isDateTodayOrFuture_(date) {
  if (!date) return false;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  return d.getTime() >= today.getTime();
}

function todayStr_() {
  return Utilities.formatDate(new Date(), timeZone_(), 'yyyy-MM-dd');
}

// A "yyyy-MM-dd" string written to a cell comes back as a real Date object
// once Sheets auto-detects it looks like a date — so a plain === against the
// original string silently never matches on any read after the first write.
function sameDateStr_(cellValue, dateStr) {
  const cellStr = (cellValue instanceof Date)
    ? Utilities.formatDate(cellValue, timeZone_(), 'yyyy-MM-dd')
    : String(cellValue);
  return cellStr === dateStr;
}

// Sheets auto-converts date/time-looking cell text (e.g. "09/01/2026") into
// a real Date object on read-back — google.script.run's RPC serializer can
// silently fail on a Date nested inside a returned array of objects (no
// thrown error, client just gets null back). Strip it to an ISO string
// before anything from a raw sheet cell crosses that boundary.
function toPlain_(v) {
  return (v instanceof Date) ? v.toISOString() : v;
}

// "09:00" in a General cell comes back as a Date in 1899; give the page "09:00" again.
function toHHmm_(v) {
  return (v instanceof Date) ? Utilities.formatDate(v, timeZone_(), 'HH:mm') : String(v || '');
}

// A bare-integer WO Number with no letter/dash suffix (e.g. "9273") reads
// back from Sheets as a Date, not a string — Sheets' own autocomplete
// silently reinterprets a plain 4-digit-ish number as a year and stores
// "Jan 1, <that number>" instead of text, the moment it's written by
// setValues() to a General-format cell. import now force-formats this
// column as plain text (see setWoNumberColumnAsText_) so this shouldn't
// recur, but every *read* of a WO Number still has to tolerate a Date
// already sitting in an existing row from before that fix landed — the
// original integer is exactly the year component, so it's fully
// recoverable rather than showing a raw Date.toString() garbage string.
function parseWoNumber_(raw) {
  if (raw instanceof Date) return String(raw.getFullYear());
  return String(raw).trim();
}

// today = todayStr_(), passed in: looking it up per row cost thousands of service calls per load.
function rowToWO_(row, today) {
  const apptDate = parseAppFolioSchedText_(row[WO_COL.APPFOLIO_SCHED_TEXT - 1]);
  // Stale AppFolio appointment dates (before today) are disregarded entirely —
  // they're old records AppFolio never got marked complete for, not today's signal.
  const apptIsLive = isDateTodayOrFuture_(apptDate);

  const gpmSchedDate = row[WO_COL.GPM_SCHED_DATE - 1];
  const gpmWindowIsToday = !!gpmSchedDate && sameDateStr_(gpmSchedDate, today);

  return {
    woNumber:         parseWoNumber_(row[WO_COL.WO_NUMBER - 1]),
    address:          toPlain_(row[WO_COL.PROPERTY_ADDRESS - 1]),
    unit:             toPlain_(row[WO_COL.UNIT - 1]),
    jobDesc:          toPlain_(row[WO_COL.JOB_DESC - 1]),
    statusNotes:      toPlain_(row[WO_COL.STATUS_NOTES - 1]),
    maintenanceLimit: toPlain_(row[WO_COL.MAINTENANCE_LIMIT - 1]),
    assignedUser:     toPlain_(row[WO_COL.ASSIGNED_USER - 1]),
    status:           toPlain_(row[WO_COL.STATUS - 1]),
    createdAt:        toPlain_(row[WO_COL.CREATED_AT - 1]),
    appFolioApptText: apptIsLive ? toPlain_(row[WO_COL.APPFOLIO_SCHED_TEXT - 1]) : '',
    appFolioApptTime: apptIsLive && apptDate ? Utilities.formatDate(apptDate, timeZone_(), 'HH:mm') : '',
    isScheduledToday: gpmWindowIsToday,
    scheduledStart:   gpmWindowIsToday ? toHHmm_(row[WO_COL.GPM_SCHED_START - 1]) : '',
    scheduledEnd:     gpmWindowIsToday ? toHHmm_(row[WO_COL.GPM_SCHED_END - 1]) : '',
  };
}

// Returns every open (non-terminal) work order — the full pool, not filtered
// to one tech. Client applies My Properties / Scheduled / Assigned to Me on top.
// woNumbers (optional array): only those work orders, for the calls that need a handful.
function getOpenWorkOrders(woNumbers) {
  const rows = getSheet_('WorkOrders').getDataRange().getValues();
  const today = todayStr_();
  const wanted = woNumbers ? new Set(woNumbers.map(String)) : null;
  const byNumber = new Map(); // one entry per work order, even if the tab holds duplicates
  rows.slice(1)
    .filter(row => row[WO_COL.WO_NUMBER - 1] && !TERMINAL_STATUSES.includes(row[WO_COL.STATUS - 1]) &&
      (!wanted || wanted.has(parseWoNumber_(row[WO_COL.WO_NUMBER - 1]))))
    .map(row => rowToWO_(row, today))
    .forEach(wo => {
      if (!byNumber.has(wo.woNumber) || wo.isScheduledToday) byNumber.set(wo.woNumber, wo);
    });
  return Array.from(byNumber.values());
}

function getTechList() {
  const sheet = getSheet_('TechList');
  return sheet.getDataRange().getValues().slice(1)
    .map(r => (r[0] || '').toString().trim())
    .filter(Boolean);
}

// Property-prefix match: a tech's "My Properties" list is a set of address
// prefixes (e.g. "2700 Clyde Park Ave"); a WO matches if its address starts
// with any of the tech's prefixes. No TechProperties rows for a tech = filter
// has nothing to show (flagged in the UI, not silently ignored).
function getTechPropertyPrefixes(techName) {
  const sheet = getSheet_('TechProperties');
  return sheet.getDataRange().getValues().slice(1)
    .filter(r => String(r[TECHPROP_COL.TECH - 1]).trim() === techName)
    .map(r => String(r[TECHPROP_COL.PROPERTY_PREFIX - 1]).trim())
    .filter(Boolean);
}

// ─── Scheduled-flag write (Open WO pool only) ──────────────────────────────

function flagWorkOrderScheduled(woNumber, windowStart, windowEnd) {
  return withLock_(() => {
    const sheet = getSheet_('WorkOrders');
    const last = sheet.getLastRow();
    const numbers = last > 1 ? sheet.getRange(2, WO_COL.WO_NUMBER, last - 1, 1).getValues() : [];
    const i = numbers.findIndex(r => parseWoNumber_(r[0]) === String(woNumber));
    if (i < 0) throw new Error('WO not found: ' + woNumber);
    // Text format first, or Sheets turns "09:00" into a time value. No window = not scheduled today.
    sheet.getRange(i + 2, WO_COL.GPM_SCHED_DATE, 1, 3)
      .setNumberFormat('@')
      .setValues([[windowStart ? todayStr_() : '', windowStart, windowEnd]]);
    return { success: true };
  });
}

function unflagWorkOrderScheduled(woNumber) {
  return flagWorkOrderScheduled(woNumber, '', '');
}

// ─── DayPlan read/write (the live, editable working document for the day) ─

function loadDayPlan(techName, dateStr) {
  const sheet = getSheet_('DayPlan');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (sameDateStr_(rows[i][DAYPLAN_COL.DATE - 1], dateStr) && rows[i][DAYPLAN_COL.TECH - 1] === techName) {
      const json = rows[i][DAYPLAN_COL.PLAN_JSON - 1];
      return json ? JSON.parse(json) : null;
    }
  }
  return null;
}

function saveDayPlan(techName, dateStr, planObject) {
  return withLock_(() => {
    const sheet = getSheet_('DayPlan');
    const rows = sheet.getDataRange().getValues();
    const now = Utilities.formatDate(new Date(), timeZone_(), 'yyyy-MM-dd HH:mm:ss');
    const json = JSON.stringify(planObject);

    let i = rows.findIndex((r, n) => n > 0 && sameDateStr_(r[DAYPLAN_COL.DATE - 1], dateStr) && r[DAYPLAN_COL.TECH - 1] === techName);
    if (i > 0) {
      sheet.getRange(i + 1, DAYPLAN_COL.PLAN_JSON, 1, 2).setValues([[json, now]]);
      rows[i][DAYPLAN_COL.PLAN_JSON - 1] = json;
    } else {
      sheet.appendRow([dateStr, techName, json, now]);
      rows.push([dateStr, techName, json, now]);
    }
    // The plan is saved by now: a problem drawing the manager tab must not look like a failed save.
    try { refreshManagerView(rows); } catch (e) { console.error('ManagerView not refreshed: ' + e.message); }
    return planObject;
  });
}

// Load, change and save one plan as a single step. change(plan) edits it in place.
function updateDayPlan_(techName, dateStr, change) {
  return withLock_(() => {
    const plan = loadDayPlan(techName, dateStr);
    if (!plan) throw new Error('No route found for ' + techName + ' on ' + dateStr);
    change(plan);
    return saveDayPlan(techName, dateStr, plan);
  });
}

// ─── Manager view ───────────────────────────────────────────────────────────

// planRows: the DayPlan rows (with header) when the caller already has them.
function refreshManagerView(planRows) {
  const viewSheet = getSheet_('ManagerView');
  const today = todayStr_();
  const out = [['Tech', 'Stops', 'Completed', 'Status']];

  (planRows || getSheet_('DayPlan').getDataRange().getValues()).slice(1).forEach(row => {
    if (!row[DAYPLAN_COL.PLAN_JSON - 1] || !sameDateStr_(row[DAYPLAN_COL.DATE - 1], today)) return;
    let plan;
    try { plan = JSON.parse(row[DAYPLAN_COL.PLAN_JSON - 1]); } catch (e) { return; }
    const route = plan.route || [];
    out.push([row[DAYPLAN_COL.TECH - 1], route.length, route.filter(s => s.complete).length, plan.status || 'building']);
  });

  viewSheet.clearContents();
  viewSheet.getRange(1, 1, out.length, 4).setValues(out);
  viewSheet.getRange(1, 1, 1, 4).setFontWeight('bold');
}

// ─── One-time setup ─────────────────────────────────────────────────────────
// Run once from the Apps Script editor after clasp push. Safe to re-run —
// only adds missing tabs/headers, never clears existing data.

function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  const tabs = {
    WorkOrders: [
      'Work Order Number', 'Property Address', 'Unit', 'Job Description',
      'Status Notes', 'Maintenance Limit', 'Assigned User', 'Status',
      'AppFolio Scheduled Start', 'Created At',
      'GPM Scheduled Date', 'GPM Scheduled Window Start', 'GPM Scheduled Window End',
    ],
    TechList:       ['Tech Name'],
    TechProperties: ['Tech Name', 'Property Address Prefix'],
    DayPlan:        ['Date', 'Tech', 'Plan JSON', 'Updated At'],
    Config:         ['Key', 'Value'],
    ManagerView:    [],
    ImportLog:      ['Timestamp', 'Subjects Found', 'Subjects Missing', 'Header Errors', 'New Rows', 'Updated Rows', 'Stale Removed'],
  };

  for (const [name, headers] of Object.entries(tabs)) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (headers.length > 0 && sheet.getRange(1, 1).getValue() === '') {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    }
  }

  const woSheet = ss.getSheetByName('WorkOrders');
  setWoNumberColumnAsText_(woSheet, 2, woSheet.getMaxRows() - 1);

  const configSheet = ss.getSheetByName('Config');
  if (configSheet.getDataRange().getNumRows() < 2) {
    configSheet.getRange(2, 1, 4, 2).setValues([
      ['DepotAddress', ''],
      ['DefaultStartTime', '08:00'],
      ['GcpProjectId', ''],
      ['RouteOptimizationEnabled', 'N'],
    ]);
  }

  Logger.log('Setup complete. Fill in DepotAddress and GcpProjectId in the Config tab, add techs to TechList, then run seedSampleData() to load test data.');
}
