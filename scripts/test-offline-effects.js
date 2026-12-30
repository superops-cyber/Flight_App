const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');

const root = path.join(__dirname, '..');
const clone = value => structuredClone(value);
const missionId = 'TEST26-901';
const A = missionId + '-1', B = missionId + '-2';
const creation = 'fixture-immutable-creation';
const at = '2026-12-20T14:00:00.000Z';

function fixture() {
  let tables = {}, metadata = [], fail, locked = false, activeAllowed = false;
  const notifications = [], opened = [];
  const properties = { OFFLINE_SYNC_DEV_SPREADSHEET_ID: 'development-only', ENABLE_OFFLINE_FLIGHT_SYNC: '1' };
  const noop = () => {};
  function sheet(name) {
    if (!tables[name]) return null;
    return {
      getSheetId: () => tables[name].id,
      getMaxRows: () => tables[name].maxRows,
      getMaxColumns: () => tables[name].maxColumns,
      getLastRow: () => tables[name].rows.length,
      getLastColumn: () => Math.max(0, ...tables[name].rows.map(row => row.length)),
      setFrozenRows: noop,
      getDataRange: () => ({ getValues: () => clone(tables[name].rows) }),
      appendRow: row => tables[name].rows.push(clone(row)),
      getRange(r, c, h = 1, w = 1) {
        const put = (row, col, value) => {
          while (tables[name].rows.length < row) tables[name].rows.push([]);
          while (tables[name].rows[row - 1].length < col) tables[name].rows[row - 1].push('');
          tables[name].rows[row - 1][col - 1] = clone(value);
        };
        const range = {
          getValue: () => tables[name].rows[r - 1]?.[c - 1] ?? '',
          getValues: () => Array.from({ length: h }, (_, i) =>
            Array.from({ length: w }, (_, j) => tables[name].rows[r + i - 1]?.[c + j - 1] ?? '')),
          setValue: value => put(r, c, value),
          setValues: rows => rows.forEach((row, i) => row.forEach((value, j) => put(r + i, c + j, value)))
        };
        for (const key of ['setFontWeight', 'setBackground', 'setFontColor']) range[key] = () => range;
        return range;
      }
    };
  }
  const ss = { getId: () => 'development-only', getSpreadsheetTimeZone: () => 'UTC',
    getSheetByName: sheet, insertSheet: name => { add(name, []); return sheet(name); } };
  const context = vm.createContext({
    Date, console: { warn: noop, log: noop },
    SpreadsheetApp: {
      getActiveSpreadsheet() { assert.ok(activeAllowed, 'Unexpected active/production spreadsheet access'); return ss; },
      openById(id) { opened.push(id); assert.equal(id, 'development-only'); return ss; }
    },
    Session: { getActiveUser: () => ({ getEmail: () => 'pilot@example.test' }), getScriptTimeZone: () => 'UTC' },
    LockService: { getScriptLock: () => ({
      tryLock() { assert.equal(locked, false, 'Nested script lock'); locked = true; return true; },
      waitLock() { assert.equal(locked, false, 'Nested script lock'); locked = true; },
      releaseLock() { locked = false; }
    }) },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: key => properties[key], setProperty: (key, value) => { properties[key] = value; }
    }) },
    MailApp: { sendEmail: (...args) => notifications.push(args) },
    Utilities: { DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      getUuid: () => crypto.randomUUID(),
      computeDigest: (algorithm, value) => crypto.createHash('sha256').update(value).digest(),
      base64EncodeWebSafe: bytes => Buffer.from(bytes).toString('base64url'),
      formatDate: (date, zone, pattern) => date.toISOString().slice(0,
        pattern === 'yyyy-MM-dd' ? 10 : pattern.endsWith('SSS') ? 23 : 19)
    },
    Sheets: { Spreadsheets: { batchUpdate({ requests }, id) {
      assert.equal(id, 'development-only');
      if (fail === 'before') { fail = null; throw Error('Interrupted before commit'); }
      const saved = clone(tables), ids = metadata.slice();
      const value = cell => {
        const v = cell.userEnteredValue;
        if (cell.userEnteredFormat) return new Date(Math.round(v.numberValue * 86400000) + Date.UTC(1899, 11, 30));
        return v?.stringValue ?? v?.numberValue ?? v?.boolValue ?? '';
      };
      const byId = id => Object.keys(tables).find(name => tables[name].id === id);
      try {
        for (const request of requests) {
          if (request.createDeveloperMetadata) {
            const id = request.createDeveloperMetadata.developerMetadata.metadataId;
            if (metadata.includes(id)) throw Error('Duplicate metadata');
            metadata.push(id);
          } else if (request.addSheet) {
            const p = request.addSheet.properties;
            add(p.title, [], p.sheetId);
          } else if (request.appendDimension) {
            const { sheetId, dimension, length } = request.appendDimension;
            tables[byId(sheetId)][dimension === 'ROWS' ? 'maxRows' : 'maxColumns'] += length;
          } else if (request.updateCells) {
            const { start, rows } = request.updateCells;
            const table = tables[byId(start.sheetId)];
            assert.ok(start.rowIndex + rows.length <= table.maxRows, 'Write exceeds physical row capacity');
            assert.ok(start.columnIndex + rows[0].values.length <= table.maxColumns, 'Write exceeds physical column capacity');
            sheet(byId(start.sheetId)).getRange(start.rowIndex + 1, start.columnIndex + 1)
              .setValues(rows.map(row => row.values.map(value)));
          } else if (request.appendCells) {
            const { sheetId, rows } = request.appendCells;
            rows.forEach(row => sheet(byId(sheetId)).appendRow(row.values.map(value)));
          } else throw Error('Unexpected request: ' + JSON.stringify(request));
        }
      } catch (error) { tables = saved; metadata = ids; throw error; }
      if (fail === 'after') { fail = null; throw Error('Lost acknowledgement after commit'); }
    } } }
  });
  for (const file of ['AppUtils.js', 'Backend_Utils.js', 'Backend_Dispatch.js', 'Backend_Flight.js',
    'Backend_Pilot.js', 'Backend_Other.js', 'Backend_Sync.js', 'Backend_OfflinePackage.js',
    'Backend_OfflineSync.js', 'Backend_OfflineSyncAPI.js']) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), context, { filename: file });
  }
  context.invalidateScheduledMissionsCache_ = noop;
  context._sendPostFlightReportToStudent_ = () => { notifications.push('post-flight'); return { sent: true }; };
  const app = vm.runInContext('({APP_SHEETS, LOG_FLIGHT_COL, DISPATCH_COL, FUEL_CACHE_COL})', context);
  function add(name, rows, id = Object.keys(tables).length + 1) { tables[name] = { id, rows: clone(rows), maxRows: 1000, maxColumns: 26 }; }
  const header = Object.keys(app.LOG_FLIGHT_COL);
  const aliases = { ACFT: 'AIRCRAFT', DIST: 'DISTANCE_NM', OIL: 'OIL_ADDED', VOLTS: 'BATTERY_VOLTS',
    NUM_LDGS: 'NUMBER_LDGS', NUM_TOUCH_AND_GOS: 'NUMBER_TOUCH_AND_GOS', ON_BLOCKS: 'BRAKES_APPLIED' };
  const logHeaders = new Array(Math.max(...Object.values(app.LOG_FLIGHT_COL)) + 1).fill('');
  header.forEach(key => { logHeaders[app.LOG_FLIGHT_COL[key]] = aliases[key] || key; });
  add('LOG_Flights', [logHeaders]);
  add('DB_Dispatch', [['FLIGHT_ID', 'MISSION_ID', 'DATE', 'AIRCRAFT', 'PILOT', 'COPILOT', 'ROUTE',
    'FLIGHT_TIME', 'TYPE', 'RAW_DATA', 'NOTES', 'STATUS'],
  ...[A, B].map(id => [id, missionId, '2026-12-20', 'PT-TEST', 'Test Pilot', '', '', '', '',
    JSON.stringify({ missionCreationId: creation }), '', 'APPROVED'])]);
  add('DB_Pilots', [['PILOT_NAME', 'PILOT_EMAIL', 'ACTIVE', 'PERSON_TYPE'],
    ['Test Pilot', 'pilot@example.test', true, 'PILOT'], ['Test Student', 'student@example.test', true, 'STUDENT']]);
  add('OFFLINE_SYNC_REVIEW', [vm.runInContext('OFFLINE_SYNC_HEADERS', context)]);
  add('DB_Aircraft', [['REGISTRATION', 'CURRENT_TACH', 'NEXT_DUE_TACH', 'HOURS_TO_INSPECTION', 'OPEN_SQUAWKS'],
    ['PT-TEST', 410, 500, 90, '[]']]);
  add('LOG_Audit', [['Timestamp', 'Actor', 'Aircraft', 'Action', 'Old', 'New', 'Note']]);
  add('LOG_Duty', [['DATE', 'PILOT', 'TITLE', 'TIME', 'DESC', 'JSON', 'NOTES']]);
  add('RUNWAY_WALKTHROUGH_LOG', [['STAGING_ID', 'ICAO', 'RWY_IDENT', 'PILOT_NAME', 'PILOT_EMAIL', 'WALK_DATE',
    'NOTES', 'FEATURES_JSON', 'STATUS', 'SUPERVISOR_NAME', 'SUPERVISOR_NOTES', 'APPROVED_AT', 'PUBLISHED_AT',
    'ENTRY_KIND', 'SURVEY_JSON', 'OFFICIAL_JSON', 'CAPTURE_SUMMARY_JSON', 'DEVICE_INFO_JSON']]);
  const fuelRow = new Array(Math.max(...Object.values(app.FUEL_CACHE_COL)) + 1).fill('');
  Object.entries({ ICAO: 'SBTEST', LOCATION_NAME: 'Fixture cache', FUEL_TYPE: 'AVGAS', CURRENT_QTY: 1000 })
    .forEach(([key, value]) => { fuelRow[app.FUEL_CACHE_COL[key]] = value; });
  add('DB_Fuel_Caches', [fuelRow.map((_, i) => Object.keys(app.FUEL_CACHE_COL).find(key => app.FUEL_CACHE_COL[key] === i) || ''), fuelRow]);
  add('DB_Fuel_Logs', [['TIMESTAMP', 'ICAO', 'AIRPORT_NAME', 'AIRCRAFT', 'PILOT', 'CHANGE_QTY', 'TYPE', 'VERIFIED', 'FLIGHT_ID']]);
  const actor = { email: 'pilot@example.test', staffName: 'Test Pilot' };
  const brief = id => ({ flightLegId: id, date: '2026-12-20', pilot: 'Test Pilot', acft: 'PT-TEST',
    from: 'SBTEST', to: 'SBEND', startTach: 410, fuelTotal: 118,
    actualLoadJSON: JSON.stringify({ seats: { seat2: { passenger: { name: 'Test Student' } } } }) });
  const debrief = (id = A) => ({ flightLegId: id, missionId, endTach: '411', fuelEnd: 78, fuelUsed: 40,
    brakesRelease: '12:00', airborne: '12:05', landed: '12:55', brakesApplied: '13:00', numLdgs: 1,
    squawks: 'Latch stiff', trainingDebrief: { traineeName: 'Test Student', instructorName: 'Test Pilot',
      trainingCode: 'LESSON1', flightResult: 'PASS', runwayChecks: [{ icao: 'SBEND', successful: true, landings: 1 }] } });
  function operation(method, args, id = A, queuedAt = at) {
    return { id: 'outbox_' + crypto.randomUUID(), method, args, flightLegId: id, queuedAt,
      missionCreationId: id ? creation : '',
      actorKey: context._offlineSyncDigest_([ss.getId(), actor.email]),
      revision: id ? context._offlineSyncBaseline_(ss, actor, id).revision : '' };
  }
  function apply(op) { return context.pwaOfflineSyncAPI('applyFlightSyncOperation', [op]); }
  function activate(id = A) {
    const result = apply(operation('saveMissionToLog', [brief(id)], id));
    assert.equal(result.status, 'persisted', result.error);
  }
  function reconcile(id, authorized = true) {
    const verified = context._offlineSyncReconcileEffects_(ss, actor, { operationId: id });
    if (!authorized || verified.status !== 'verified') return verified;
    return context._offlineSyncReconcileEffects_(ss, actor, { operationId: id, authorized: true, evidence: verified.evidence });
  }
  return { context, ss, actor, app, notifications, opened, properties, brief, debrief, operation, apply, activate, reconcile,
    table: name => tables[name]?.rows, snapshot: () => clone(tables),
    capacity(name, rows, cols) { tables[name].maxRows = rows; tables[name].maxColumns = cols; },
    failNext: when => { fail = when; }, remove: name => { delete tables[name]; },
    online: fn => { activeAllowed = true; try { return fn(); } finally { activeAllowed = false; } } };
}

test('complete online and offline debrief use shared database effects, preserve dates, and exclude offline notifications', () => {
  const offline = fixture(), online = fixture();
  for (const s of [offline, online]) s.activate();
  const op = offline.operation('recordDebriefLog', [offline.debrief()]);
  const result = offline.apply(op);
  assert.equal(result.status, 'persisted', result.error);
  assert.equal(result.effects.items.filter(item => item.status === 'failed').length, 0,
    JSON.stringify(result.effects));
  online.online(() => online.context.recordDebriefLog(online.debrief()));
  assert.equal(offline.table('DB_Aircraft')[1][1], online.table('DB_Aircraft')[1][1]);
  assert.equal(offline.table('DB_Aircraft')[1][3], 89);
  const squawk = s => JSON.parse(s.table('DB_Aircraft')[1][4])[0];
  assert.equal(squawk(offline).description, squawk(online).description);
  assert.equal(squawk(offline).createdAt, at);
  assert.equal(offline.table('LOG_Audit')[1][3], 'DISCREPANCY_CREATE');
  assert.equal(offline.table('LOG_Audit')[1][0].toISOString(), at);
  const duty = s => JSON.parse(s.table('LOG_Duty')[1][5]);
  assert.equal(duty(offline).flightHours, duty(online).flightHours);
  assert.equal(offline.table('LOG_Duty').length, 2);
  assert.equal(offline.table('DB_Checks')[1][8], '2026-12-20');
  assert.equal(online.table('DB_Checks')[1][8], '2026-12-20');
  const evals = offline.table('DB_Flight_Lesson_Evals');
  assert.equal(evals[1][evals[0].indexOf('MISSION_DATE')], '2026-12-20');
  assert.equal(evals[1][evals[0].indexOf('RESULT_AT')], at);
  assert.equal(offline.notifications.length, 0);
  assert.ok(online.notifications.length > 0);
  assert.ok(offline.opened.every(id => id === 'development-only'));
  const normalize = (s, name) => s.table(name).map((row, i) => row.map((value, col) => {
    if (!i) return value;
    const header = s.table(name)[0][col];
    if (['EVAL_ID', 'CHECK_ID', 'Check_ID', 'RESULT_AT', 'UPDATED_AT', 'CREATED_AT',
      'Created_At', 'Updated_At', 'Timestamp'].includes(header)) return '<event-specific>';
    if (name === 'LOG_Audit' && header === 'Note') return String(value).split(' | ').slice(1).join(' | ');
    if (['ACTUAL_LOAD_JSON', 'OPEN_SQUAWKS', 'JSON'].includes(header) && value) {
      const body = JSON.parse(value);
      if (body.debrief) delete body.debrief.debriefAt;
      if (body.updatedAt) delete body.updatedAt;
      if (Array.isArray(body)) body.forEach(item => { delete item.id; delete item.createdAt; });
      return JSON.stringify(body);
    }
    return value;
  }));
  for (const name of ['LOG_Flights', 'DB_Dispatch', 'DB_Aircraft', 'LOG_Audit', 'LOG_Duty',
    'DB_Checks', 'DB_Flight_Lesson_Evals']) {
    assert.deepEqual(normalize(offline, name), normalize(online, name), name + ' online/offline parity');
  }
});

test('multiple legs and out-of-order synchronization retain newer tach and aggregate one student duty summary', () => {
  const s = fixture();
  s.activate(A); s.activate(B);
  const newer = { ...s.debrief(B), endTach: '412', airborne: '14:05', landed: '14:55', brakesRelease: '14:00', brakesApplied: '15:00' };
  assert.equal(s.apply(s.operation('recordDebriefLog', [newer], B, '2026-12-20T16:00:00.000Z')).status, 'persisted');
  const older = s.apply(s.operation('recordDebriefLog', [s.debrief()], A));
  assert.equal(older.status, 'persisted');
  assert.equal(s.table('DB_Aircraft')[1][1], 412);
  assert.equal(s.table('DB_Aircraft')[1][3], 88);
  assert.equal(s.table('LOG_Duty').length, 2);
  assert.equal(JSON.parse(s.table('LOG_Duty')[1][5]).flightHours, 2);
  assert.equal(JSON.parse(s.table('LOG_Duty')[1][5]).updatedAt, '2026-12-20T16:00:00.000Z');
  assert.equal(s.table('DB_Checks').length, 3);
  assert.equal(older.effects.items.find(item => item.key === 'aircraft_tach').status, 'not_applicable');
});

test('lower latest tach is retained for explicit correction rather than silently decreasing aircraft hours', () => {
  const s = fixture(); s.activate();
  const result = s.apply(s.operation('recordDebriefLog', [{ ...s.debrief(), endTach: '409' }]));
  assert.equal(result.status, 'persisted');
  assert.equal(s.table('DB_Aircraft')[1][1], 410);
  assert.equal(result.effects.items.find(item => item.key === 'aircraft_tach').status, 'review_required');
});

test('duplicate debrief and interruption before/after commit never duplicate database effects or acquire nested locks', () => {
  const s = fixture(); s.activate();
  const op = s.operation('recordDebriefLog', [s.debrief()]);
  const before = s.snapshot();
  s.failNext('before');
  assert.equal(s.apply(op).status, 'retry');
  assert.deepEqual(s.snapshot(), before);
  s.failNext('after');
  assert.equal(s.apply(op).status, 'retry');
  const committed = s.snapshot();
  assert.equal(s.apply(op).duplicate, true);
  assert.deepEqual(s.snapshot(), committed);
  assert.equal(s.table('LOG_Audit').length, 2);
  assert.equal(s.table('LOG_Duty').length, 2);
});

test('existing evaluations retain scores, notes, original dates and newer results', () => {
  const s = fixture(); s.activate();
  s.context.savePilotLessonEvaluation({ missionId, trainingCode: 'LESSON1', result: 'FAIL', resultAt: '2026-12-24T10:00:00Z',
    scores: { first: 3 }, notes: { first: 'Preserve' }, missionDate: '2026-12-20' },
  { ss: s.ss, at: new Date('2026-12-24T10:00:00Z'), actor: 'instructor@example.test' });
  assert.equal(s.apply(s.operation('recordDebriefLog', [s.debrief()])).status, 'persisted');
  const rows = s.table('DB_Flight_Lesson_Evals'), row = rows[1], h = rows[0];
  assert.equal(row[h.indexOf('RESULT')], 'FAIL');
  assert.equal(row[h.indexOf('SCORES_JSON')], '{"first":3}');
  assert.equal(row[h.indexOf('NOTES_JSON')], '{"first":"Preserve"}');
});

test('runway approval replay enters supervisor review once without approving an airport', () => {
  const s = fixture(); s.activate();
  const op = s.operation('submitRunwayApprovalRequest', [{ flightLegId: A, icao: 'SBEND', rwyIdent: '09',
    pilotName: 'Test Pilot', survey: { runwaySnapshot: { cutdownAreaM: 500 } } }]);
  assert.equal(s.apply(op).status, 'persisted');
  assert.equal(s.apply(op).duplicate, true);
  const rows = s.table('RUNWAY_WALKTHROUGH_LOG');
  assert.equal(rows.length, 2);
  assert.equal(rows[1][8], 'PENDING');
  assert.equal(rows[1][5], at);
  assert.equal(rows[1][11], '');
});

test('standalone and flight fuel quantities, logs and receipts commit atomically and resist duplicate retries', () => {
  const s = fixture(); s.activate();
  for (const leg of ['', A]) {
    const args = ['SBTEST', -20, 'PT-TEST', 'Test Pilot', leg];
    const op = s.operation('logFuelChange', args, leg);
    const before = s.snapshot();
    s.failNext('before');
    assert.equal(s.apply(op).status, 'retry');
    assert.deepEqual(s.snapshot(), before);
    s.failNext('after');
    assert.equal(s.apply(op).status, 'retry');
    assert.equal(s.apply(op).duplicate, true);
    assert.equal(s.context.pwaOfflineSyncAPI('reconcileFlightSyncOperation', [op]).status, 'persisted');
  }
  assert.equal(s.table('DB_Fuel_Logs').length, 3);
  assert.equal(s.table('DB_Fuel_Logs')[1][0].toISOString(), at);
  assert.equal(s.table('DB_Fuel_Logs')[1][8], '');
  assert.equal(s.table('DB_Fuel_Caches')[1][s.app.FUEL_CACHE_COL.CURRENT_QTY], 960);
});

test('a failed effect is recorded, rolls back partial writes, and is recoverable without replaying the flight', () => {
  const s = fixture(); s.activate();
  s.remove('LOG_Audit');
  const op = s.operation('recordDebriefLog', [s.debrief()]);
  const result = s.apply(op);
  assert.equal(result.status, 'persisted');
  assert.equal(result.effects.items.find(item => item.key === 'maintenance_discrepancies').status, 'failed');
  assert.equal(s.table('DB_Aircraft')[1][4], '[]');
  const receipt = s.table('OFFLINE_SYNC_REVIEW')[2].slice(0, 7);
  s.ss.insertSheet('LOG_Audit').appendRow(['Timestamp', 'Actor', 'Aircraft', 'Action', 'Old', 'New', 'Note']);
  const flight = clone(s.table('LOG_Flights'));
  s.failNext('after');
  assert.equal(s.reconcile(op.id).status, 'retry');
  assert.equal(s.reconcile(op.id).status, 'completed');
  assert.deepEqual(s.table('LOG_Flights'), flight);
  assert.deepEqual(s.table('OFFLINE_SYNC_REVIEW')[2].slice(0, 7), receipt);
  assert.equal(s.table('LOG_Audit').length, 2);
  assert.equal(s.notifications.length, 0);
});

test('legacy deferred debrief reconciliation verifies receipt and committed flight before recovering effects', () => {
  const s = fixture(); s.activate();
  const op = s.operation('recordDebriefLog', [s.debrief()]);
  s.apply(op);
  const ledger = s.table('OFFLINE_SYNC_REVIEW')[2];
  ledger[7] = 'NEEDS_REVIEW';
  ledger[8] = JSON.stringify(['Aircraft maintenance and tach', 'Duty records', 'Training records and lesson evaluation']);
  ledger[3] = s.context._offlineSyncDigest_(s.context._offlineSyncRequestParts_(op));
  s.table('DB_Aircraft')[1].splice(1, 4, 410, 500, 90, '[]');
  s.table('LOG_Audit').splice(1);
  s.table('LOG_Duty').splice(1);
  s.remove('DB_Checks'); s.remove('DB_Flight_Lesson_Evals');
  const immutable = ledger.slice(0, 7), flight = clone(s.table('LOG_Flights'));
  assert.equal(s.reconcile(op.id).status, 'completed');
  assert.equal(s.reconcile(op.id).duplicate, true);
  assert.deepEqual(ledger.slice(0, 7), immutable);
  assert.deepEqual(s.table('LOG_Flights'), flight);
  assert.equal(s.table('DB_Aircraft')[1][1], 411);
  assert.equal(s.table('LOG_Audit').length, 2);
  assert.equal(s.table('LOG_Duty').length, 2);
});

test('historical missing timestamps, replaced missions and changed evidence fail closed without modifying receipts', () => {
  for (const change of ['timestamp', 'creation', 'fingerprint', 'flight']) {
    const s = fixture(); s.activate();
    const op = s.operation('recordDebriefLog', [s.debrief()]);
    s.apply(op);
    const ledger = s.table('OFFLINE_SYNC_REVIEW')[2];
    ledger[8] = '["Aircraft maintenance and tach"]';
    const row = s.table('LOG_Flights')[1], col = s.app.LOG_FLIGHT_COL;
    if (change === 'timestamp') { const load = JSON.parse(row[col.ACTUAL_LOAD_JSON]); delete load.debrief.debriefAt; row[col.ACTUAL_LOAD_JSON] = JSON.stringify(load); }
    if (change === 'creation') s.table('DB_Dispatch').slice(1).forEach(row => { row[9] = '{"missionCreationId":"replacement"}'; });
    if (change === 'fingerprint') ledger[3] = 'unprovable';
    if (change === 'flight') row[col.END_TACH] = '999';
    const before = s.snapshot();
    assert.equal(s.reconcile(op.id).status, 'review_required', change);
    assert.deepEqual(s.snapshot(), before);
  }
});

test('reconciliation requires explicit authorization and unchanged verification evidence', () => {
  const s = fixture(); s.activate(); s.remove('LOG_Audit');
  const op = s.operation('recordDebriefLog', [s.debrief()]); s.apply(op);
  const before = s.snapshot(), verified = s.reconcile(op.id, false);
  assert.equal(verified.status, 'verified');
  assert.deepEqual(s.snapshot(), before);
  const response = s.context._offlineSyncReconcileEffects_(s.ss, s.actor, {
    operationId: op.id, authorized: true, evidence: 'changed'
  });
  assert.equal(response.status, 'review_required');
  s.properties.ENABLE_OFFLINE_FLIGHT_SYNC = '0';
  assert.match(s.reconcile(op.id).error, /disabled/);
});

test('26 historical deferred entries reconcile eligible database effects repeatedly without sending old notifications', () => {
  const s = fixture(), eligible = [], external = [];
  for (let i = 1; i <= 13; i++) {
    const id = missionId + '-' + i;
    if (i > 2) s.table('DB_Dispatch').push([id, missionId, '2026-12-20', 'PT-TEST', 'Test Pilot', '', '', '', '',
      JSON.stringify({ missionCreationId: creation }), '', 'APPROVED']);
    s.activate(id);
    const hour = String(i).padStart(2, '0'), next = String(i + 1).padStart(2, '0');
    const eventAt = '2026-12-20T' + next + ':00:00.000Z';
    const body = { ...s.debrief(id), endTach: String(410 + i), brakesRelease: hour + ':00',
      airborne: hour + ':05', landed: hour + ':55', brakesApplied: next + ':00' };
    const op = s.operation('recordDebriefLog', [body], id, eventAt);
    assert.equal(s.apply(op).status, 'persisted');
    eligible.push(op.id);
    const notice = s.operation('sendFlightFollowMessage', [{ flightLegId: id }], id, eventAt);
    assert.equal(s.apply(notice).status, 'persisted');
    external.push(notice.id);
  }
  for (const row of s.table('OFFLINE_SYNC_REVIEW').slice(1)) {
    if (eligible.includes(row[0])) row[8] = '["Aircraft maintenance and tach","Duty records","Training records and lesson evaluation","Post-flight email eligibility"]';
    if (external.includes(row[0])) row[8] = '["Flight-follow notification"]';
    if (eligible.includes(row[0]) || external.includes(row[0])) row[7] = 'NEEDS_REVIEW';
  }
  s.table('DB_Aircraft')[1].splice(1, 4, 410, 500, 90, '[]');
  s.table('LOG_Audit').splice(1); s.table('LOG_Duty').splice(1);
  s.remove('DB_Checks'); s.remove('DB_Flight_Lesson_Evals');
  const immutable = s.table('OFFLINE_SYNC_REVIEW').map(row => row.slice(0, 7));
  const flights = clone(s.table('LOG_Flights'));
  const review = s.context._offlineSyncReview_(s.ss, s.actor);
  assert.equal(review.length, 26);
  assert.ok(review.some(entry => entry.effects.items.some(item => item.status === 'pending')));
  for (const id of eligible) {
    const result = s.reconcile(id);
    assert.equal(result.status, 'completed', result.error);
    assert.equal(s.reconcile(id).duplicate, true);
  }
  for (const id of external) assert.equal(s.reconcile(id).status, 'review_required');
  assert.equal(s.table('DB_Aircraft')[1][1], 423);
  assert.equal(s.table('LOG_Audit').length, 14);
  assert.equal(s.table('LOG_Duty').length, 2);
  assert.equal(JSON.parse(s.table('LOG_Duty')[1][5]).flightHours, 13);
  assert.equal(s.table('DB_Checks').length, 14);
  assert.equal(s.notifications.length, 0);
  assert.deepEqual(s.table('LOG_Flights'), flights);
  assert.deepEqual(s.table('OFFLINE_SYNC_REVIEW').map(row => row.slice(0, 7)), immutable);
});

test('manual duty and ordinary pilot crew do not generate redundant automatic duty records', () => {
  const s = fixture(); s.activate();
  s.context.savePilotDutyReport({ pilotName: 'Test Student', dateYmd: '2026-12-20',
    status: 'DUTY_CLOSED', department: 'Training', flightHours: 3, summaryText: 'Manual instructor entry' }, { ss: s.ss });
  const manual = clone(s.table('LOG_Duty'));
  s.apply(s.operation('recordDebriefLog', [s.debrief()]));
  assert.deepEqual(s.table('LOG_Duty'), manual);
  const row = s.table('LOG_Flights')[1];
  s.table('DB_Pilots').push(['Other Pilot', 'other@example.test', true, 'PILOT']);
  row[s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = JSON.stringify({ copilot: 'Other Pilot',
    seats: { seat2: { passenger: { name: 'Other Pilot' } } } });
  assert.equal(s.context._dutyPersistOnboardAlunoRowsFromFlight_(s.ss, row, A, { at: new Date(at) }).length, 0);
  assert.deepEqual(s.table('LOG_Duty'), manual);
});

test('legacy checkout Flight -10 never suppresses Flight -1 and dispatch training student is reused', () => {
  const s = fixture(); s.activate();
  const body = s.debrief(), training = { ...body.trainingDebrief };
  s.context._debr8AppendTrainingCheckouts_(s.ss, A + '0', 'Test Student', training,
    { flightDate: '2026-12-20', at: new Date(at), operationId: 'earlier-checkout' });
  delete training.traineeName; delete training.instructorName;
  s.table('DB_Dispatch')[1][9] = JSON.stringify({ missionCreationId: creation, training: { student: 'Test Student', instructor: 'Test Pilot' } });
  const result = s.apply(s.operation('recordDebriefLog', [{ ...body, trainingDebrief: training }]));
  assert.equal(result.status, 'persisted');
  assert.equal(s.table('DB_Checks').length, 3);
  assert.equal(s.table('DB_Checks')[2][1], 'Test Student');
  assert.equal(s.table('DB_Checks')[2][10], 'Test Pilot');
});

test('unavailable cache effects remain failed, repeated failures remain retryable and historical untimed fuel is never guessed', () => {
  const s = fixture(), op = s.operation('logFuelChange', ['MISSING', -20, 'PT-TEST', 'Test Pilot'], '');
  const result = s.apply(op);
  assert.equal(result.status, 'persisted');
  assert.equal(result.effects.items[0].status, 'failed');
  assert.equal(s.reconcile(op.id).status, 'review_required');
  assert.equal(s.reconcile(op.id).status, 'review_required');
  const row = clone(s.table('DB_Fuel_Caches')[1]); row[s.app.FUEL_CACHE_COL.ICAO] = 'MISSING';
  s.table('DB_Fuel_Caches').push(row);
  assert.equal(s.reconcile(op.id).status, 'completed');
  assert.equal(s.reconcile(op.id).duplicate, true);
  assert.equal(s.table('DB_Fuel_Logs').length, 2);
  const legacy = s.table('OFFLINE_SYNC_REVIEW')[1];
  legacy[8] = '["Fuel inventory"]';
  const before = s.snapshot();
  assert.match(s.reconcile(op.id).error, /timestamp/);
  assert.deepEqual(s.snapshot(), before);
});

test('legacy online fuel endpoint commits inventory with its log atomically', () => {
  const s = fixture(), before = s.snapshot();
  s.failNext('before');
  assert.throws(() => s.online(() => s.context.logFuelChange('SBTEST', -10, 'PT-TEST', 'Test Pilot')), /Interrupted/);
  assert.deepEqual(s.snapshot(), before);
  assert.equal(s.online(() => s.context.logFuelChange('SBTEST', -10, 'PT-TEST', 'Test Pilot')), true);
  assert.equal(s.table('DB_Fuel_Logs').length, 2);
  assert.equal(s.table('DB_Fuel_Caches')[1][s.app.FUEL_CACHE_COL.CURRENT_QTY], 990);
});

test('atomic effect staging extends physical grids and retains existing aircraft/audit data', () => {
  const s = fixture(); s.activate();
  s.table('DB_Aircraft')[0].pop(); s.table('DB_Aircraft')[1].pop();
  s.capacity('DB_Aircraft', 2, 4);
  s.capacity('LOG_Audit', 1, 7);
  s.capacity('LOG_Duty', 1, 7);
  const result = s.apply(s.operation('recordDebriefLog', [s.debrief()]));
  assert.equal(result.status, 'persisted', result.error);
  assert.equal(result.effects.items.filter(item => item.status === 'failed').length, 0, JSON.stringify(result.effects));
  assert.equal(s.table('DB_Aircraft')[0][4], 'OPEN_SQUAWKS');
  assert.equal(JSON.parse(s.table('DB_Aircraft')[1][4]).length, 1);
  assert.equal(s.table('LOG_Audit').length, 2);
  assert.equal(s.table('LOG_Duty').length, 2);
});

test('changed backend sources and every generated PWA inline script pass parser-backed JavaScript checks', () => {
  const acorn = require('acorn');
  for (const file of ['Backend_Flight.js', 'Backend_Utils.js', 'Backend_Pilot.js', 'Backend_Other.js',
    'Backend_OfflineSync.js', 'Backend_OfflineSyncAPI.js']) {
    acorn.parse(fs.readFileSync(path.join(root, file), 'utf8'), { ecmaVersion: 'latest' });
  }
  const pwa = path.join(root, '..', 'Flight_App_PWA');
  for (const file of ['flight-oauth-transport.js', 'service-worker.js']) {
    acorn.parse(fs.readFileSync(path.join(pwa, file), 'utf8'), { ecmaVersion: 'latest' });
  }
  const html = fs.readFileSync(path.join(pwa, 'index.html'), 'utf8');
  let count = 0;
  for (const match of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi)) {
    if (!match[2].trim() || /type\s*=\s*["']application\/(?:json|ld\+json)/i.test(match[1])) continue;
    acorn.parse(match[2], { ecmaVersion: 'latest' });
    count++;
  }
  assert.ok(count > 10);
  assert.doesNotMatch(html, /This build blocks live replay/);
});
