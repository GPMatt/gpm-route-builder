// Runs the .gs server files against a fake Sheet. node test/server.test.js [folder with the .gs files]
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const dir = process.argv[2] || path.join(__dirname, '..');

function load(tabs, csv) {
  let writes = 0, locked = false;
  const sheet = name => { const d = tabs[name]; return {
    getDataRange: () => ({ getValues: () => d.map(r => r.slice()), getNumRows: () => d.length }),
    getLastRow: () => { for (let i = d.length; i > 0; i--) if (d[i - 1].some(v => v !== '' && v != null)) return i; return 0; },
    getMaxRows: () => 5000,
    appendRow: r => { writes++; d.push(r.slice()); },
    deleteRow: n => { writes++; d.splice(n - 1, 1); },
    clearContents: () => { writes++; d.length = 0; },
    getRange: (r, c, nr = 1, nc = 1) => { const R = {
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => (d[r - 1 + i] || [])[c - 1 + j] ?? '')),
      setValues: v => { writes++; assert(v.length === nr && v.every(x => x.length === nc), 'setValues size');
        v.forEach((row, i) => { const t = d[r - 1 + i] = d[r - 1 + i] || []; row.forEach((x, j) => { t[c - 1 + j] = x; }); }); return R; },
      setValue: v => R.setValues([[v]]), clearContent: () => R.setValues(Array.from({ length: nr }, () => Array(nc).fill(''))),
      setNumberFormat: () => R, setFontWeight: () => R }; return R; } }; };
  const ctx = { console, Logger: { log() {} }, Session: { getScriptTimeZone: () => 'America/Detroit' },
    SpreadsheetApp: { openById: () => ({ getSheetByName: n => tabs[n] ? sheet(n) : null }), flush() {} },
    Utilities: { formatDate: (d, tz, f) => { const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' }).formatToParts(d).map(x => [x.type, x.value]));
      return f.replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour).replace('mm', p.minute).replace('ss', p.second); }, parseCsv: () => csv },
    LockService: { getScriptLock: () => ({ tryLock: () => !locked && (locked = true), releaseLock: () => { locked = false; } }) },
    CacheService: { getScriptCache: () => ({ get: () => '5', put() {} }) }, ScriptApp: {}, HtmlService: {}, Maps: {}, UrlFetchApp: {},
    GmailApp: { search: q => /App11/.test(q) ? [{ getMessages: () => [{ getAttachments: () => [{ getName: () => 'work_order.csv', getDataAsString: () => '' }] }] }] : [] } };
  vm.createContext(ctx);
  for (const f of ['Code', 'SheetsConnector', 'RouteBuilder', 'RouteOptimizer', 'WOImporter']) vm.runInContext(fs.readFileSync(path.join(dir, f + '.gs'), 'utf8'), ctx, { filename: f });
  return { ctx, tabs, writes: () => writes };
}
module.exports = { load };
if (require.main !== module) return;
const HEAD = Array(13).fill('h');
const wo = (n, extra = ['', '', '']) => [n, n + ' Main St', '', 'job ' + n, '', '', '', 'Assigned', '', '12/01/2026', ...extra];
const tabs = rows => ({ WorkOrders: [HEAD, ...rows], DayPlan: [['Date', 'Tech', 'Plan', 'At']], ManagerView: [], Config: [['DepotAddress', 'Depot']], TechList: [['T'], ['Ann']], TechProperties: [['T', 'P'], ['Ann', 'A1 Main']], ImportLog: [['h']] });
const CSVH = ['Property Address', 'Unit', 'Created At', 'Work Order Number', 'Job Description', 'Status Notes', 'Maintenance Limit', 'Assigned User', 'Status', 'Scheduled Start'];
const csvRow = n => [n + ' Main St', '', '12/01/2026', n, 'job ' + n, '', '', '', 'Assigned', ''];
let failed = 0;
const test = (name, fn) => { try { fn(); console.log('PASS', name); } catch (e) { failed++; console.log('FAIL', name, '-', e.message.split('\n')[0]); } };
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b));

test('import: closing orders leaves exactly one row per open order', () => {
  const t = tabs(['A1', 'A2', 'A3', 'A4', 'A5'].map(n => wo(n)));
  load(t, [CSVH, ...['A2', 'A4', 'A5', 'A6'].map(csvRow)]).ctx.importWOsFromEmail();
  same(t.WorkOrders.slice(1).map(r => r[0]).filter(Boolean).sort(), ['A2', 'A4', 'A5', 'A6']);
});
test('import: cleans up duplicates and keeps today\'s scheduled window', () => {
  const x = load(tabs([]), null), today = x.ctx.todayStr_();
  const t = tabs([wo('A1'), wo('A1', [today, '09:00', '09:30']), wo('A1'), wo('A2', ['2020-01-01', '08:00', '08:30'])]);
  load(t, [CSVH, csvRow('A1'), csvRow('A2')]).ctx.importWOsFromEmail();
  const rows = t.WorkOrders.slice(1).filter(r => r[0]);
  same(rows.map(r => r[0]), ['A1', 'A2']);
  same(rows[0].slice(10), [today, '09:00', '09:30']);
});
test('pool: one entry per order even with duplicate rows', () => {
  same(load(tabs([wo('A1'), wo('A1'), wo('A2')])).ctx.getOpenWorkOrders().map(w => w.woNumber), ['A1', 'A2']);
});
const built = { urgent: ['A1'], scheduled: [], buckets: [['A2']] };
test('plan: build, check off, reorder, remove all persist', () => {
  const { ctx, tabs: t } = load(tabs([wo('A1'), wo('A2'), wo('A3')]));
  const d = ctx.todayStr_();
  ctx.buildRoute('Ann', d, built.urgent, built.scheduled, built.buckets);
  ctx.markStopComplete('Ann', d, 'A1', true);
  ctx.reorderRoute('Ann', d, ['A2', 'A1']);
  same(ctx.loadDayPlan('Ann', d).route.map(s => [s.woNumber, s.complete]), [['A2', false], ['A1', true]]);
  same(t.ManagerView[1], ['Ann', 2, 1, 'built']);
  ctx.removeStopFromRoute('Ann', d, 'A2');
  same(ctx.loadDayPlan('Ann', d).route.map(s => s.woNumber), ['A1']);
});
test('plan: a late draft save cannot undo a built route', () => {
  const { ctx } = load(tabs([wo('A1'), wo('A2')])), d = ctx.todayStr_();
  ctx.buildRoute('Ann', d, built.urgent, built.scheduled, built.buckets);
  ctx.saveDraftPlan('Ann', d, { urgent: ['A1'], scheduled: [], buckets: [[]] });
  assert.strictEqual(ctx.loadDayPlan('Ann', d).status, 'built');
  ctx.backToBuildMyDay('Ann', d);
  ctx.saveDraftPlan('Ann', d, { urgent: ['A2'], scheduled: [], buckets: [[]] });
  same(ctx.loadDayPlan('Ann', d).urgent, ['A2']);
});
test('build: an order closed since it was picked gives a clear message', () => {
  const { ctx } = load(tabs([wo('A1')]));
  assert.throws(() => ctx.buildRoute('Ann', ctx.todayStr_(), built.urgent, built.scheduled, built.buckets), /No longer open.*A2/);
});
test('schedule flag: set, then removed means not scheduled today', () => {
  const { ctx } = load(tabs([wo('A1')]));
  ctx.flagAsScheduled('A1', '09:00', '09:30');
  same([ctx.getOpenWorkOrders()[0].isScheduledToday, ctx.getOpenWorkOrders()[0].scheduledStart], [true, '09:00']);
  ctx.unflagAsScheduled('A1');
  assert.strictEqual(ctx.getOpenWorkOrders()[0].isScheduledToday, false);
});
process.exit(failed ? 1 : 0);
