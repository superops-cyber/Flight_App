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
      flush: noop,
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
    'Backend_OfflineSync.js', 'Backend_OfflineNotifications.js', 'Backend_OfflineSyncAPI.js']) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), context, { filename: file });
  }
  context.invalidateScheduledMissionsCache_ = noop;
  const sendPostFlight = context._sendPostFlightReportToStudent_;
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
  add('DB_Pilots', [['PILOT_NAME', 'PILOT_EMAIL', 'ACTIVE', 'PERSON_TYPE', 'WEIGHT_KGS'],
    ['Test Pilot', 'pilot@example.test', true, 'PILOT', 82], ['Test Student', 'student@example.test', true, 'STUDENT', 68]]);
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
    actualLoadJSON: JSON.stringify({ copilot: 'Test Student', seats: { seat2: { passenger: { name: 'Test Student' } } } }) });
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
  return { context, ss, actor, app, notifications, opened, properties, brief, debrief, operation, apply, activate, reconcile, add, sendPostFlight,
    table: name => tables[name]?.rows, snapshot: () => clone(tables),
    capacity(name, rows, cols) { tables[name].maxRows = rows; tables[name].maxColumns = cols; },
    failNext: when => { fail = when; }, remove: name => { delete tables[name]; },
    online: fn => { activeAllowed = true; try { return fn(); } finally { activeAllowed = false; } } };
}

function completedOfflineOperation(s, training = false) {
  const id = 'OFL261220-abcdef0123456789abcdef0123456789-01';
  return {
    id: 'outbox_' + crypto.randomUUID(), method: 'submitCompletedOfflineFlight', flightLegId: id,
    actorKey: s.context._offlineSyncDigest_([s.ss.getId(), s.actor.email]), queuedAt: '2026-12-20T14:00:00.000Z',
    args: [{
      mission: { flightLegId: id, date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot',
        copilot: training ? 'Test Student' : '', route: ['SBTEST', 'SBEND'] },
      acknowledgements: { license: true, duty: true, runwayAuthorization: true },
      briefing: { flightLegId: id, date: '2026-12-20', pilot: 'Test Pilot', acft: 'PT-TEST',
        from: 'SBTEST', to: 'SBEND', startTach: 410, fuelTotal: 118, totalDist: 60,
        actualLoadJSON: JSON.stringify({ customEvidence: 'original' }) },
      wb: { flightId: id, isSafe: true, grossWeight: 950, cgPosition: 2.2, items: [],
        crew: { pic: 'Test Pilot', copilot: training ? 'Test Student' : '',
          members: [{ name: 'Test Pilot', role: 'PIC' },
            ...(training ? [{ name: 'Test Student', role: 'COPILOT' }] : [])] },
        seats: { pilot: { status: 'installed', passenger: { name: 'Test Pilot', actualWeight: 82, verified: true } },
          ...(training ? { copilot: { status: 'installed', passenger: { name: 'Test Student', actualWeight: 68, verified: true } } } : {}) },
        fuel: 80 },
      performance: { flightId: id, lastPerformanceResult: { success: true, blocking: false, takeoffRollM: 420, landingRollM: 350 } },
      release: { flightLegId: id, riskTotal: 7, riskDetail: { weather: 2 },
        runwaySnapshot: { runwayIdent: '09', fromIcao: 'SBTEST', surfaceCondition: 'WET',
          runwayLengthM: 900, takeoffRollM: 420, rollStopM: 770 }, wbSnapshot: { weightKg: 950, cgIn: 2.2 } },
      takeoffRoll: { capturedAt: '2026-12-20T12:05:00.000Z', distanceAtVrM: 390, vrKts: 50 },
      events: { brakesRelease: '2026-12-20T12:00:00.000Z', airborne: '2026-12-20T12:05:00.000Z',
        landed: '2026-12-20T12:55:00.000Z', brakesApplied: '2026-12-20T13:00:00.000Z',
        debriefAt: '2026-12-20T13:30:00.000Z' },
      arrival: { flightLegId: id, riskTotal: 9, arrivalJson: { savedAt: '2026-12-20T13:00:00.000Z', runwayIdent: '27' } },
      debrief: { flightLegId: id, endTach: 411, fuelEnd: 78, fuelUsed: 40, numLdgs: 1,
        squawks: 'Latch stiff', landingLog: [{ icao: 'SBEND', timeZ: '12:55', type: 'FULL' }],
        ...(training ? { trainingDebrief: { traineeName: 'Test Student', instructorName: 'Test Pilot',
          trainingCode: 'LESSON1', flightResult: 'PASS' } } : {}) }
    }]
  };
}

test('completed offline solo and training flights commit atomically without Dispatch or downstream effects', () => {
  for (const empty of [true, false]) for (const training of [true, false]) {
    const s = fixture();
    if (empty) s.table('DB_Dispatch').splice(1);
    const before = s.snapshot(), op = completedOfflineOperation(s, training);
    const result = s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]);
    assert.equal(result.status, 'persisted', result.error);
    assert.equal(result.effects.items[0].status, 'pending');
    assert.deepEqual(s.table('DB_Dispatch'), before.DB_Dispatch.rows);
    assert.equal(s.table('LOG_Flights').length, 2);
    const row = s.table('LOG_Flights')[1], col = s.app.LOG_FLIGHT_COL;
    assert.equal(row[col.FLIGHT_ID], op.flightLegId);
    assert.equal(row[col.BRAKES_RELEASE], '12:00');
    assert.equal(row[col.AIRBORNE], '12:05');
    assert.equal(row[col.LANDED], '12:55');
    assert.equal(row[col.BRAKES_APPLIED], '13:00');
    assert.equal(row[col.TO_RISK_MATRIX], 7);
    assert.equal(row[col.LANDING_RISK_MATRIX], 9);
    assert.equal(row[col.ACTUAL_TO_ROLL], 390);
    const load = JSON.parse(row[col.ACTUAL_LOAD_JSON]);
    assert.deepEqual(load.offlineFlight.events, op.args[0].events);
    assert.deepEqual(load.offlineFlight.mission, op.args[0].mission);
    assert.deepEqual(load.wb, op.args[0].wb);
    assert.deepEqual(load.performance, op.args[0].performance);
    assert.deepEqual(load.runwaySnapshot, op.args[0].release.runwaySnapshot);
    assert.deepEqual(load.wbSnapshot, op.args[0].release.wbSnapshot);
    assert.deepEqual(load.arrival, op.args[0].arrival.arrivalJson);
    assert.deepEqual(load.takeoffRoll, op.args[0].takeoffRoll);
    assert.equal(load.calcToRoll, 420);
    assert.equal(load.actualToRollM, 390);
    assert.equal(load.wet, true);
    assert.equal(load.customEvidence, 'original');
    assert.deepEqual(load.debrief.landingLog, op.args[0].debrief.landingLog);
    if (training) assert.equal(load.debrief.trainingDebrief.traineeName, 'Test Student');
    for (const name of Object.keys(before).filter(name => !['LOG_Flights', 'OFFLINE_SYNC_REVIEW'].includes(name)))
      assert.deepEqual(s.table(name), before[name].rows, name);
    assert.deepEqual(s.notifications, []);
    assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).duplicate, true);
    assert.equal(s.context.pwaOfflineSyncAPI('reconcileFlightSyncOperation', [op]).status, 'persisted');
    assert.equal(s.table('LOG_Flights').length, 2);
    assert.equal(s.table('OFFLINE_SYNC_REVIEW')[1][7], 'NEEDS_REVIEW');
    assert.equal(s.reconcile(op.id).status, 'review_required');
  }
});

test('completed offline submission safely recovers uncertain commits and rejects conflicts', () => {
  const s = fixture(), op = completedOfflineOperation(s), dispatch = clone(s.table('DB_Dispatch'));
  s.failNext('before');
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).status, 'retry');
  assert.equal(s.table('LOG_Flights').length, 1);
  s.failNext('after');
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).status, 'retry');
  assert.equal(s.table('LOG_Flights').length, 2);
  assert.equal(s.context.pwaOfflineSyncAPI('reconcileFlightSyncOperation', [op]).status, 'persisted');
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).duplicate, true);
  const changed = clone(op); changed.args[0].debrief.fuelEnd = 77;
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [changed]).status, 'conflict');
  changed.id = 'outbox_' + crypto.randomUUID();
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [changed]).status, 'conflict');
  assert.equal(s.table('LOG_Flights').length, 2);
  assert.deepEqual(s.table('DB_Dispatch'), dispatch);
  s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.END_TACH] = 999;
  assert.equal(s.context.pwaOfflineSyncAPI('reconcileFlightSyncOperation', [op]).status, 'conflict');
});

test('completed offline submission rejects invalid evidence and account binding', () => {
  const s = fixture();
  for (const edit of [
    op => { op.args[0].acknowledgements.license = false; },
    op => { op.args[0].mission.pilot = 'Unknown Pilot'; },
    op => { op.args[0].mission.acft = 'UNKNOWN'; },
    op => { op.args[0].events.landed = '2026-12-20T11:00:00.000Z'; },
    op => { op.args[0].debrief.landingLog = []; },
    op => { op.args[0].wb = {}; },
    op => { op.args[0].wb.isSafe = false; },
    op => { op.args[0].performance.lastPerformanceResult.blocking = true; },
    op => { op.args[0].briefing.pilot = 'Test Student'; },
    op => { op.args[0].wb.seats.pilot.passenger.verified = false; },
    op => { op.args[0].debrief.trainingDebrief = { traineeName: 'Test Student' }; },
    op => { delete op.args[0].release.riskTotal; },
    op => { delete op.args[0].arrival.arrivalJson; }
  ]) {
    const op = completedOfflineOperation(s); edit(op);
    assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).status, 'rejected');
  }
  const op = completedOfflineOperation(s); op.actorKey = 'other-account';
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).status, 'conflict');
  s.properties.ENABLE_OFFLINE_FLIGHT_SYNC = '0';
  assert.throws(() => s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]), /disabled/);
  assert.equal(s.table('LOG_Flights').length, 1);
});

test('completed flight accepts the original HH:mm events without fabricating dates', () => {
  const s = fixture(), op = completedOfflineOperation(s);
  Object.assign(op.args[0].events, { brakesRelease: '23:40', airborne: '23:50', landed: '00:20', brakesApplied: '00:30' });
  const result = s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]);
  assert.equal(result.status, 'persisted', result.error);
  const row = s.table('LOG_Flights')[1], col = s.app.LOG_FLIGHT_COL;
  assert.equal(row[col.TOTAL_TIME], '00:50');
  assert.equal(row[col.AIRBORNE], '23:50');
  assert.equal(JSON.parse(row[col.ACTUAL_LOAD_JSON]).offlineFlight.events.landed, '00:20');
});

test('completed flight rejects a different actor and supports distinct OFL identities on the same day', () => {
  const s = fixture(), first = completedOfflineOperation(s);
  const student = { email: 'student@example.test', staffName: 'Test Student' };
  const unassigned = clone(first);
  unassigned.actorKey = s.context._offlineSyncDigest_([s.ss.getId(), student.email]);
  assert.equal(s.context._offlineSyncSubmitCompleted_(s.ss, student, unassigned).status, 'rejected');
  s.context.Session.getActiveUser = () => ({ getEmail: () => 'unauthorized@example.test' });
  assert.throws(() => s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [first]), /authenticated active staff/);
  s.context.Session.getActiveUser = () => ({ getEmail: () => 'pilot@example.test' });
  assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [first]).status, 'persisted');
  for (const suffix of ['1234567890abcdef1234567890abcdef', '12345']) {
    const op = completedOfflineOperation(s);
    op.flightLegId = 'OFL261220-' + suffix + '-01';
    for (const part of [op.args[0].mission, op.args[0].briefing, op.args[0].release, op.args[0].arrival, op.args[0].debrief]) part.flightLegId = op.flightLegId;
    op.args[0].wb.flightId = op.flightLegId;
    op.args[0].performance.flightId = op.flightLegId;
    assert.equal(s.context.pwaOfflineSyncAPI('submitCompletedOfflineFlight', [op]).status, 'persisted');
  }
  assert.equal(s.table('LOG_Flights').length, 4);
});

test('legacy creation receipts remain verifiable without creating new Dispatch records', () => {
  for (const empty of [true, false]) for (const training of [true, false])
    for (const suffix of ['abcdef0123456789abcdef0123456789', '1234567890abcdef1234567890abcdef', '12345']) {
    const s = fixture();
    if (empty) s.table('DB_Dispatch').splice(1);
    s.table('DB_Aircraft')[0].push('AIRCRAFT_TYPE', 'ANNUAL DUE_(CVA)', 'EMPTY_WEIGHT', 'EMPTY_ARM', 'MTOW',
      'PILOT_SEAT_KGS', 'MID_SEAT_KGS', 'AFT_SEAT_KGS');
    s.table('DB_Aircraft')[1].push('C206', '2027-06-01', 1000, 47, 1800, 13, 11, 10);
    s.add('REF_Airframes', [['AIRCRAFT_TYPE', 'STATION_NAME', 'ARM'],
      ['C206', 'PILOT', 36], ['C206', 'COPILOT', 38], ['C206', 'MID', 60], ['C206', 'AFT', 75]]);
    s.add('REF_Envelopes', [['AIRCRAFT_TYPE', 'POINT_SEQUENCE', 'CG_ARM_X', 'WEIGHT_Y'],
      ['C206', 1, 30, 1000], ['C206', 2, 60, 1000], ['C206', 3, 60, 1800], ['C206', 4, 30, 1800]]);
    s.add('DB_Pilot_Authorizations', [['PILOT_NAME', 'AIRCRAFT_TYPE', 'ROLE', 'STATUS', 'EXPIRY_DATE'],
      ['Test Pilot', 'C206', 'Operational', 'ACTIVE', '2027-01-01']]);
    const id = 'OFL261220-' + suffix + '-01';
    const op = { id: 'outbox_' + crypto.randomUUID(), method: 'createOfflineFlight', flightLegId: id,
      actorKey: s.context._offlineSyncDigest_([s.ss.getId(), s.actor.email]), queuedAt: at,
      args: [{ acknowledgements: { license: true, duty: true, runwayAuthorization: true },
        mission: { date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot',
          copilot: training ? 'Test Student' : '', type: 'Offline Flight',
          training: training ? { student: 'Test Student', instructor: 'Test Pilot', trainingCode: 'LESSON1' } : null,
          legs: [{ flightLegId: id, from: 'SBTEST', to: 'SBEND', time: 1, pax: [] }] } }] };
    const before = clone(s.table('DB_Dispatch'));
    s.failNext('before');
    assert.equal(s.context._offlineSyncCreateFlight_(s.ss, s.actor, op).status, 'retry');
    assert.deepEqual(s.table('DB_Dispatch'), before);
    s.failNext('after');
    assert.equal(s.context._offlineSyncCreateFlight_(s.ss, s.actor, op).status, 'retry');
    assert.equal(s.context.pwaOfflineSyncAPI('reconcileFlightSyncOperation', [op]).status, 'persisted');
    const receipt = s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]);
    assert.equal(receipt.status, 'persisted', receipt.error);
    assert.equal(receipt.duplicate, true);
    assert.equal(receipt.missionId, id.slice(0, -3));
    assert.equal(s.table('DB_Dispatch').length, before.length + 1);
    assert.deepEqual(s.table('DB_Dispatch').slice(0, before.length), before);
    const row = s.table('DB_Dispatch').at(-1), raw = JSON.parse(row[s.app.DISPATCH_COL.RAW_DATA]);
    assert.equal(row[s.app.DISPATCH_COL.STATUS], 'DRAFT_OFFLINE');
    assert.equal(raw.missionCreationId, receipt.missionCreationId);
    assert.equal(raw.cvaPolicy.cvaExpiryDate, '2027-06-01');
    assert.equal(row[s.app.DISPATCH_COL.COPILOT], training ? 'Test Student' : '');
    const restored = s.context._getMissionByIdFromSpreadsheet_(s.ss, receipt.missionId);
    assert.equal(restored.id, receipt.missionId);
    assert.equal(restored.legs[0].flightLegId, id);
    assert.equal(restored.missionCreationId, receipt.missionCreationId);
    if (training) assert.equal(restored.meta.training.student, 'Test Student');
    const baseline = s.context._offlineSyncBaseline_(s.ss, s.actor, id);
    assert.equal(baseline.missionCreationId, receipt.missionCreationId);
    assert.notEqual(baseline.revision, receipt.revision);
    const ack = raw.offlineAcknowledgements;
    raw.offlineAcknowledgements = { ...ack, license: false };
    row[s.app.DISPATCH_COL.RAW_DATA] = JSON.stringify(raw);
    assert.throws(() => s.context._offlineSyncBaseline_(s.ss, s.actor, id), /not approved/);
    raw.offlineAcknowledgements = ack;
    row[s.app.DISPATCH_COL.RAW_DATA] = JSON.stringify(raw);
    const receiptRow = s.table('OFFLINE_SYNC_REVIEW').find(entry => entry[0] === op.id);
    receiptRow[9] = 'different-creation';
    assert.throws(() => s.context._offlineSyncBaseline_(s.ss, s.actor, id), /not approved/);
    receiptRow[9] = receipt.missionCreationId;
    assert.throws(() => s.context._offlineSyncBaseline_(s.ss, { email: 'other@example.test', staffName: 'Other Pilot' }, id),
      /not assigned/);
    if (!empty) {
      const scheduled = s.table('DB_Dispatch')[1], oldStatus = scheduled[s.app.DISPATCH_COL.STATUS];
      scheduled[s.app.DISPATCH_COL.STATUS] = 'DRAFT_OFFLINE';
      assert.throws(() => s.context._offlineSyncBaseline_(s.ss, s.actor, A), /not approved/);
      scheduled[s.app.DISPATCH_COL.STATUS] = oldStatus;
    }
    const brief = s.brief(id);
    brief.actualLoadJSON = JSON.stringify({ pilot: 'Test Pilot', copilot: training ? 'Test Student' : '' });
    const briefing = { ...s.operation('saveMissionToLog', [brief], id), missionCreationId: receipt.missionCreationId };
    const savedBriefing = s.apply(briefing);
    assert.equal(savedBriefing.status, 'persisted', savedBriefing.error);
    assert.equal(s.apply(briefing).duplicate, true);
    const wb = s.context._initializeWBFromSpreadsheet_(s.ss, id);
    Object.values(wb.seats).forEach(seat => {
      if (seat.passenger) { seat.passenger.actualWeight = seat.passenger.weight; seat.passenger.verified = true; }
    });
    const wbOp = { ...s.operation('saveWBToLog', [id, wb], id), missionCreationId: receipt.missionCreationId };
    const savedWb = s.apply(wbOp);
    assert.equal(savedWb.status, 'persisted', savedWb.error);
    assert.equal(s.apply(wbOp).duplicate, true);
    assert.equal(s.table('LOG_Flights').filter(logRow => logRow[0] === id).length, 1);
    const altered = clone(op); altered.args[0].mission.notes = 'different';
    const saved = s.snapshot();
    assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [altered]).status, 'conflict');
    const otherOp = clone(op); otherOp.id = 'outbox_' + crypto.randomUUID();
    assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [otherOp]).status, 'review_required');
    assert.deepEqual(s.snapshot(), saved);
    const second = clone(op);
    second.id = 'outbox_' + crypto.randomUUID();
    second.flightLegId = 'OFL261220-' + crypto.randomUUID().replace(/-/g, '') + '-01';
    second.args[0].mission.legs[0].flightLegId = second.flightLegId;
    const result = s.context._offlineSyncCreateFlight_(s.ss, s.actor, second);
    assert.equal(result.status, 'persisted', result.error);
    assert.equal(result.duplicate, false);
    assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [second]).duplicate, true);
    assert.equal(s.table('DB_Dispatch').length, before.length + 2);
    const third = clone(second);
    third.id = 'outbox_' + crypto.randomUUID();
    third.flightLegId = 'OFL261220-' + crypto.randomUUID().replace(/-/g, '') + '-01';
    third.args[0].mission.legs[0].flightLegId = third.flightLegId;
    s.table('DB_Aircraft')[1][s.table('DB_Aircraft')[0].indexOf('ANNUAL DUE_(CVA)')] = '2026-01-01';
    const beforeInvalid = s.snapshot();
    assert.match(s.context._offlineSyncCreateFlight_(s.ss, s.actor, third).error, /CVA expiry/);
    assert.deepEqual(s.snapshot(), beforeInvalid);
    assert.deepEqual(s.notifications, []);
  }
});

test('offline creation rejects missing acknowledgements, bindings and disabled writes', () => {
  const s = fixture();
  const id = 'OFL261220-' + crypto.randomUUID().replace(/-/g, '') + '-01';
  const op = { id: 'outbox_' + crypto.randomUUID(), method: 'createOfflineFlight', flightLegId: id,
    actorKey: s.context._offlineSyncDigest_([s.ss.getId(), s.actor.email]), queuedAt: at,
    args: [{ acknowledgements: { license: true, duty: false, runwayAuthorization: true },
      mission: { date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot', type: 'Offline Flight',
        legs: [{ flightLegId: id, from: 'SBTEST', to: 'SBEND', time: 1 }] } }] };
  const before = s.snapshot();
  assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]).status, 'review_required');
  op.actorKey = 'wrong-account';
  assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]).status, 'conflict');
  s.properties.ENABLE_OFFLINE_FLIGHT_SYNC = '0';
  assert.throws(() => s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]), /disabled/);
  assert.deepEqual(s.snapshot(), before);
});

test('retired public creation never writes a new offline Dispatch record', () => {
  for (const empty of [true, false]) {
    const s = fixture();
    if (empty) s.table('DB_Dispatch').splice(1);
    const id = 'OFL261220-12345-01';
    const op = { id: 'outbox_' + crypto.randomUUID(), method: 'createOfflineFlight', flightLegId: id,
      actorKey: s.context._offlineSyncDigest_([s.ss.getId(), s.actor.email]), queuedAt: at,
      args: [{ acknowledgements: { license: true, duty: true, runwayAuthorization: true },
        mission: { date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot', type: 'Offline Flight',
          legs: [{ flightLegId: id, from: 'SBTEST', to: 'SBEND', time: 1 }] } }] };
    const before = s.snapshot();
    assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]).status, 'review_required');
    assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]).status, 'review_required');
    assert.equal(s.context.pwaOfflineSyncAPI('reconcileFlightSyncOperation', [op]).status, 'not-found');
    assert.deepEqual(s.snapshot(), before);
    assert.deepEqual(s.notifications, []);
  }
});

test('offline creation refuses unauthorized pilot or unassigned authenticated account', () => {
  const s = fixture();
  s.table('DB_Aircraft')[0].push('AIRCRAFT_TYPE');
  s.table('DB_Aircraft')[1].push('C206');
  s.add('DB_Pilot_Authorizations', [['PILOT_NAME', 'AIRCRAFT_TYPE', 'ROLE', 'STATUS'],
    ['Test Pilot', 'C206', 'Operational', 'REVOKED']]);
  const id = 'OFL261220-' + crypto.randomUUID().replace(/-/g, '') + '-01';
  const op = { id: 'outbox_' + crypto.randomUUID(), method: 'createOfflineFlight', flightLegId: id,
    actorKey: s.context._offlineSyncDigest_([s.ss.getId(), s.actor.email]), queuedAt: at,
    args: [{ acknowledgements: { license: true, duty: true, runwayAuthorization: true },
      mission: { date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot', type: 'Offline Flight',
        legs: [{ flightLegId: id, from: 'SBTEST', to: 'SBEND', time: 1 }] } }] };
  const before = s.snapshot();
  assert.match(s.context._offlineSyncCreateFlight_(s.ss, s.actor, op).error, /not authorized/);
  s.table('DB_Pilot_Authorizations')[1][3] = 'ACTIVE';
  const other = { email: 'other@example.test', staffName: 'Someone Else' };
  op.actorKey = s.context._offlineSyncDigest_([s.ss.getId(), other.email]);
  assert.match(s.context._offlineSyncCreateFlight_(s.ss, other, op).error, /authenticated account/);
  s.context.Session.getActiveUser = () => ({ getEmail: () => other.email });
  assert.throws(() => s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]), /authenticated active staff/);
  assert.deepEqual(s.table('DB_Dispatch'), before.DB_Dispatch.rows);
  assert.deepEqual(s.table('OFFLINE_SYNC_REVIEW'), before.OFFLINE_SYNC_REVIEW.rows);
});

test('retired creation preserves occupied Dispatch and flight identities for review', () => {
  for (const source of ['DB_Dispatch', 'LOG_Flights']) for (const lower of [false, true]) {
    const s = fixture();
    const id = 'OFL261220-12345-01', mission = 'OFL261220-12345';
    const row = new Array(s.table(source)[0].length).fill('');
    row[0] = lower ? id.toLowerCase() : id;
    if (source === 'DB_Dispatch') row[1] = lower ? mission.toLowerCase() : mission;
    s.table(source).push(row);
    const op = { id: 'outbox_' + crypto.randomUUID(), method: 'createOfflineFlight', flightLegId: id,
      actorKey: s.context._offlineSyncDigest_([s.ss.getId(), s.actor.email]), queuedAt: at,
      args: [{ acknowledgements: { license: true, duty: true, runwayAuthorization: true },
        mission: { date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot', type: 'Offline Flight',
          legs: [{ flightLegId: id, from: 'SBTEST', to: 'SBEND', time: 1 }] } }] };
    const before = s.snapshot();
    assert.equal(s.context.pwaOfflineSyncAPI('createOfflineFlight', [op]).status, 'review_required');
    assert.deepEqual(s.snapshot(), before);
  }
});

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

test('blank inspection due records actual tach and continues all legitimate online/offline effects', () => {
  for (const online of [false, true]) {
    const s = fixture();
    s.table('DB_Aircraft')[1][2] = '';
    s.activate();
    const result = online ? s.online(() => s.context.recordDebriefLog(s.debrief())) :
      s.apply(s.operation('recordDebriefLog', [s.debrief()]));
    if (!online) {
      assert.equal(result.status, 'persisted', result.error);
      assert.equal(result.effects.items.find(item => item.key === 'aircraft_tach').status, 'completed');
    }
    assert.equal(s.table('DB_Aircraft')[1][1], 411);
    assert.equal(s.table('DB_Aircraft')[1][2], '');
    assert.equal(s.table('DB_Aircraft')[1][3], 90, 'Existing inspection information retained, not fabricated');
    assert.equal(s.table('LOG_Audit').length, 2);
    assert.equal(s.table('LOG_Duty').length, 2);
    assert.ok(s.table('DB_Checks').length > 1);
  }
});

function crewWBFixture(copilot = 'Test Student', personType = 'STUDENT', training = false) {
  const s = fixture();
  s.table('DB_Pilots')[2][3] = personType;
  s.add('DB_Aircraft', [['REGISTRATION', 'AIRCRAFT_TYPE', 'EMPTY_WEIGHT', 'EMPTY_ARM', 'MTOW',
    'PILOT_SEAT_KGS', 'MID_SEAT_KGS', 'AFT_SEAT_KGS', 'CURRENT_TACH', 'NEXT_DUE_TACH', 'HOURS_TO_INSPECTION', 'OPEN_SQUAWKS'],
    ['PT-TEST', 'TEST206', 1000, 47, 1800, 13, 11, 10, 410, 500, 90, '[]']]);
  s.add('REF_Airframes', [['AIRCRAFT_TYPE', 'STATION_NAME', 'ARM'],
    ['TEST206', 'PILOT', 36], ['TEST206', 'COPILOT', 38], ['TEST206', 'MID', 60], ['TEST206', 'AFT', 75]]);
  s.add('REF_Envelopes', [['AIRCRAFT_TYPE', 'POINT_SEQUENCE', 'CG_ARM_X', 'WEIGHT_Y'],
    ['TEST206', 1, 30, 1000], ['TEST206', 2, 60, 1000], ['TEST206', 3, 60, 1800], ['TEST206', 4, 30, 1800]]);
  const pax = ['Passenger One', 'Passenger Two', 'Passenger Three'].map(name => ({ name, weight: 60 }));
  for (const row of s.table('DB_Dispatch').slice(1)) {
    row[s.app.DISPATCH_COL.COPILOT] = copilot;
    row[s.app.DISPATCH_COL.TYPE] = training ? 'Training' : 'Charter';
    row[s.app.DISPATCH_COL.RAW_DATA] = JSON.stringify({ missionCreationId: creation, legs: [{
      flightLegId: row[0], pax: [...pax, ...(copilot ? [{ name: copilot, weight: 68 }] : [])],
      ...(training ? { training: { student: copilot } } : {})
    }] });
  }
  return s;
}

test('solo, qualified copilot and ordinary/training student use explicit crew seats on every leg', () => {
  for (const [copilot, type, training] of [['', 'PILOT', false], ['Test Student', 'PILOT', false],
    ['Test Student', 'STUDENT', false], ['Test Student', 'ALUNO', true]]) {
    const s = crewWBFixture(copilot, type, training);
    for (const id of [A, B]) {
      const wb = s.context._initializeWBFromSpreadsheet_(s.ss, id);
      assert.equal(wb.crew.pic, 'Test Pilot');
      assert.equal(wb.crew.copilot, copilot);
      const student = copilot && ['STUDENT', 'ALUNO'].includes(type);
      assert.equal(wb.seats['Pilot Seat'].passenger.name, student ? copilot : 'Test Pilot');
      if (copilot) {
        assert.equal(wb.seats['Copilot Seat'].passenger.name, student ? 'Test Pilot' : copilot);
        assert.equal(wb.seats['Copilot Seat'].locked, false);
        assert.equal(wb.seats['Copilot Seat'].arm, 38);
      }
      const persons = Object.values(wb.seats).filter(seat => seat.passenger);
      assert.equal(persons.length, 3 + (copilot ? 2 : 1));
      assert.equal(new Set(persons.map(seat => seat.passenger.name)).size, persons.length);
      assert.equal(persons.reduce((sum, seat) => sum + seat.occupiedWeight, 0), 180 + 82 + (copilot ? 68 : 0));
      assert.ok(wb.crew.members.every(member => member.plannedWeight > 0));
    }
  }
});

test('missing crew weight is surfaced and never marked as verified actual weight', () => {
  const s = crewWBFixture();
  s.table('DB_Pilots')[2][4] = '';
  const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
  assert.equal(wb.crew.members[1].plannedWeight, null);
  assert.ok(wb.crewWeightErrors.some(message => message.includes('Test Student')));
  assert.equal(wb.seats['Pilot Seat'].passenger.verified, false);
  assert.throws(() => s.context._flightCrewResolve_(s.ss, { copilot: 'Test Pilot' }, 'Test Pilot'), /different people/);
  const payload = { date: '2026-12-20', acft: 'PT-TEST', pilot: 'Test Pilot', copilot: 'Test Student',
    legs: [{ flightLegId: A, from: 'SBTEST', to: 'SBEND', time: 1 }] };
  const before = s.snapshot();
  assert.throws(() => s.online(() => s.context._saveMissionLocked_(payload)), /body weight is required/);
  assert.throws(() => s.online(() => s.context._saveMissionLocked_({ ...payload, copilot: 'Test Pilot' })), /different people/);
  assert.deepEqual(s.snapshot(), before);
});

test('saved manual crew seating survives server initialization and offline duplicate replay without changing PIC', () => {
  const s = crewWBFixture();
  s.activate();
  const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
  [wb.seats['Pilot Seat'].passenger, wb.seats['Copilot Seat'].passenger] =
    [wb.seats['Copilot Seat'].passenger, wb.seats['Pilot Seat'].passenger];
  Object.values(wb.seats).forEach(seat => {
    if (seat.passenger) { seat.passenger.actualWeight = seat.passenger.weight; seat.passenger.verified = true; }
  });
  wb.savedAt = at;
  const op = s.operation('saveWBToLog', [A, wb]);
  const savedResult = s.apply(op);
  assert.equal(savedResult.status, 'persisted', savedResult.error);
  const before = clone(s.table('LOG_Flights'));
  assert.equal(s.apply(op).duplicate, true);
  assert.deepEqual(s.table('LOG_Flights'), before);
  const restored = s.context._initializeWBFromSpreadsheet_(s.ss, A);
  assert.equal(restored.seats['Pilot Seat'].passenger.name, 'Test Pilot');
  assert.equal(restored.seats['Copilot Seat'].passenger.name, 'Test Student');
  assert.equal(restored.crew.pic, 'Test Pilot');
  assert.equal(restored.seats['Copilot Seat'].locked, false);
  assert.equal(restored.savedAt, at);
  assert.throws(() => s.online(() => s.context.saveWBToLog(A, { ...wb, pilot: 'Test Student' })), /cannot change.*PIC/);
  assert.deepEqual(s.table('LOG_Flights'), before);
});

test('online and offline W&B restoration preserve actual load when a planned passenger is not flying', () => {
  for (const online of [true, false]) {
    const s = crewWBFixture();
    s.activate();
    const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
    const noShowSeat = Object.values(wb.seats).find(seat => seat.passenger?.name === 'Passenger Three');
    assert.ok(noShowSeat);
    noShowSeat.passenger = null;
    noShowSeat.occupiedWeight = 0;
    Object.values(wb.seats).forEach(seat => {
      if (seat.passenger) {
        seat.passenger.actualWeight = seat.passenger.weight;
        seat.passenger.verified = true;
      }
    });
    const expectedNames = Object.values(wb.seats).filter(seat => seat.status === 'installed' && seat.passenger)
      .map(seat => seat.passenger.name).sort();
    const expectedWeight = Object.values(wb.seats).reduce((sum, seat) => sum + (seat.passenger?.actualWeight || 0), 0);
    if (online) {
      assert.equal(s.online(() => s.context.saveWBToLog(A, wb)), true);
    } else {
      const op = s.operation('saveWBToLog', [A, wb]);
      const result = s.apply(op);
      assert.equal(result.status, 'persisted', result.error);
      assert.equal(s.apply(op).duplicate, true);
    }
    const restored = s.context._initializeWBFromSpreadsheet_(s.ss, A);
    const restoredOccupants = Object.values(restored.seats).filter(seat => seat.status === 'installed' && seat.passenger);
    assert.deepEqual(restoredOccupants.map(seat => seat.passenger.name).sort(), expectedNames);
    assert.ok(!restoredOccupants.some(seat => seat.passenger.name === 'Passenger Three'));
    assert.equal(restoredOccupants.reduce((sum, seat) => sum + seat.occupiedWeight, 0), expectedWeight);
    assert.equal(restored.crew.members.length + restoredOccupants.filter(seat =>
      !restored.crew.members.some(member => s.context._flightCrewSame_(member.name, seat.passenger.name))).length, 4);
  }
});

test('historical nested/legacy seats and explicit crew fields resolve only assigned or explicit crew', () => {
  for (const load of [
    { copilot: 'Test Student', wb: { seats: { left: { passenger: { name: 'Test Student' } } } } },
    { copilotName: 'Test Student', seats: { right: { passenger: { name: 'Test Student' } } } },
    { crew: { pic: 'Test Pilot', copilot: 'Test Student' } },
    { copilot: '', wb: { seats: { left: { passenger: { name: 'Test Student' } } } } }
  ]) {
    const s = crewWBFixture();
    s.activate();
    s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = JSON.stringify(load);
    assert.equal(s.context._flightCrewForRow_(s.ss, s.table('LOG_Flights')[1]).copilot, 'Test Student');
  }
  const s = crewWBFixture('');
  s.activate();
  s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = JSON.stringify({
    wb: { seats: { mid: { passenger: { name: 'Test Student' } } } }
  });
  assert.equal(s.context._flightCrewForRow_(s.ss, s.table('LOG_Flights')[1]).members.length, 1);
  assert.deepEqual(Array.from(s.context._dutyCollectOnboardAlumnoNamesFromLoadJson_(
    JSON.stringify({ wb: { seats: { mid: { passenger: { name: 'Test Student' } } } } }), 'Test Pilot', s.ss)), []);
});

test('ordinary student crew accrue original-day flight hours without training effects or passenger charges', () => {
  const s = crewWBFixture();
  s.activate(A); s.activate(B);
  for (const id of [A, B]) {
    const result = s.apply(s.operation('recordDebriefLog', [{ ...s.debrief(id), trainingDebrief: null }], id));
    assert.equal(result.status, 'persisted', result.error);
    assert.equal(result.effects.items.find(item => item.key === 'student_duty').status, 'completed');
    assert.equal(result.effects.items.find(item => item.key === 'training_evaluation').status, 'not_applicable');
  }
  assert.equal(s.table('LOG_Duty').length, 2);
  const duty = JSON.parse(s.table('LOG_Duty')[1][5]);
  assert.equal(duty.flightHours, 2);
  assert.equal(duty.autoSummary.intervalsOnly, true);
  assert.equal(s.table('DB_Flight_Lesson_Evals'), undefined);
  assert.equal(s.table('LOG_Duty')[1][0], '2026-12-20');
});

test('supervisor flight-only duty reports include both qualified crew, not registered-pilot passengers', () => {
  const s = crewWBFixture('Test Student', 'PILOT');
  s.activate();
  assert.equal(s.apply(s.operation('recordDebriefLog', [{ ...s.debrief(), trainingDebrief: null }])).status, 'persisted');
  s.context._toolsDutyContext_ = () => ({ canManageAll: true });
  s.context._toolsDutyCanViewAllLogs_ = () => true;
  const result = s.online(() => s.context.getToolsDutyLogs({ fromYmd: '2026-12-20', toYmd: '2026-12-20' }));
  assert.equal(result.success, true, result.error);
  assert.deepEqual(Array.from(result.rows, row => row.pilotName).sort(), ['Test Pilot', 'Test Student']);
  assert.ok(result.rows.every(row => row.derivedFlightHours === 1 && row.startTime === ''));
});

test('receipt-verified reconciliation can recover incorrectly not-applicable student duty without flight replay', () => {
  const s = fixture();
  s.activate();
  const op = s.operation('recordDebriefLog', [s.debrief()]);
  const persistDuty = s.context._dutyPersistOnboardAlunoRowsFromFlight_;
  s.context._dutyPersistOnboardAlunoRowsFromFlight_ = () => [];
  assert.equal(s.apply(op).status, 'persisted');
  s.context._dutyPersistOnboardAlunoRowsFromFlight_ = persistDuty;
  const before = clone(s.table('LOG_Flights')), receipt = clone(s.table('OFFLINE_SYNC_REVIEW').find(row => row[0] === op.id));
  const result = s.reconcile(op.id);
  assert.equal(result.status, 'completed', result.error);
  assert.equal(result.effects.items.find(item => item.key === 'student_duty').status, 'completed');
  assert.deepEqual(s.table('LOG_Flights'), before);
  assert.equal(s.table('OFFLINE_SYNC_REVIEW').find(row => row[0] === op.id)[3], receipt[3]);
  assert.equal(s.table('LOG_Duty').length, 2);
  assert.equal(s.reconcile(op.id).status, 'completed');
  assert.equal(s.table('LOG_Duty').length, 2);
});

test('mocked online debrief email resolves both assigned crew independently of seats and preserves additional recipients', () => {
  const s = fixture();
  s.context.getToolsFlightDetailReport = () => ({ success: true, flightId: A,
    summary: { pilot: 'Test Pilot', copilot: 'Test Student' }, wb: { seats: { left: 'Test Student', right: 'Test Pilot' } } });
  s.context.ScriptApp = { getService: () => ({ getUrl: () => 'https://example.test/flight' }) };
  s.context._toolsDutyReadConfigMap_ = () => ({ POSTFLIGHT_EMAIL_EXTRA_RECIPIENTS: 'extra@example.test,pilot@example.test' });
  const result = s.sendPostFlight(s.ss, A, {}, null);
  assert.equal(result.sent, true, JSON.stringify(result));
  assert.equal(s.notifications.length, 1);
  assert.deepEqual(s.notifications[0][0].to.split(',').map(value => value.trim()).sort(),
    ['extra@example.test', 'pilot@example.test', 'student@example.test']);
  s.table('DB_Pilots')[2][1] = '';
  const missing = s.sendPostFlight(s.ss, A, {}, null);
  assert.equal(missing.sent, true);
  assert.deepEqual(Array.from(missing.missingCrewEmails), ['Test Student']);
});

test('original flight-detail report identifies both crew and retains actual W&B seating on ordinary missions', () => {
  const s = crewWBFixture();
  s.activate();
  const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
  const row = s.table('LOG_Flights')[1];
  row[s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = JSON.stringify({ pilot: 'Test Pilot', copilot: 'Test Student', wb });
  s.context.ScriptApp = { getService: () => ({ getUrl: () => 'https://example.test/flight' }) };
  const report = s.online(() => s.context.getToolsFlightDetailReport({ flightId: A }));
  assert.equal(report.success, true, report.error);
  assert.equal(report.summary.pilot, 'Test Pilot');
  assert.equal(report.summary.copilot, 'Test Student');
  assert.equal(report.summary.crew.members.length, 2);
  assert.equal(report.passengers.wbManifest.find(person => person.seat === 'Pilot Seat').name, 'Test Student');
});

test('similarly named passengers remain distinct from PIC and all body weights are included', () => {
  const s = crewWBFixture();
  for (const row of s.table('DB_Dispatch').slice(1)) {
    const raw = JSON.parse(row[s.app.DISPATCH_COL.RAW_DATA]);
    raw.legs[0].pax.push({ name: 'Test Pilot Junior', weight: 65 });
    row[s.app.DISPATCH_COL.RAW_DATA] = JSON.stringify(raw);
  }
  const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
  assert.equal(Object.values(wb.seats).filter(seat => seat.passenger).length, 6);
  assert.equal(Object.values(wb.seats).reduce((sum, seat) => sum + seat.occupiedWeight, 0), 395);
  assert.ok(Object.values(wb.seats).some(seat => seat.passenger?.name === 'Test Pilot Junior'));
  assert.equal(s.context._flightCrewSame_('Test Pilot', 'Test Pilot Junior'), false);
  assert.equal(s.context._flightCrewSame_(' Test  Pilot ', 'test pilot'), true);
});

test('initial and updated briefings validate authoritative crew and creation identity online/offline, retaining legacy replay', () => {
  for (const online of [false, true]) {
    for (const initial of [false, true]) {
      const s = crewWBFixture();
      if (!initial) s.activate();
      const crew = { ...s.context._flightCrewResolve_(s.ss, { copilot: 'Test Student' }, 'Test Pilot'), version: 2 };
      const payload = { ...s.brief(A), copilot: 'Test Student',
        actualLoadJSON: JSON.stringify({ crew, pilot: crew.pic, copilot: crew.copilot, missionCreationId: creation }) };
      const write = p => online ? s.online(() => s.context.saveMissionToLog(p))
        : s.apply(s.operation('saveMissionToLog', [p]));
      for (const load of [
        { ...JSON.parse(payload.actualLoadJSON), copilot: 'Test Pilot Junior', crew: { ...crew, copilot: 'Test Pilot Junior' } },
        { ...JSON.parse(payload.actualLoadJSON), missionCreationId: crypto.randomUUID() },
        ...(online ? [{ ...JSON.parse(payload.actualLoadJSON), missionCreationId: '' }] : [])
      ]) {
        const before = clone(s.table('LOG_Flights'));
        if (online) assert.throws(() => write({ ...payload, actualLoadJSON: JSON.stringify(load) }), /crew|identity|copilot/i);
        else assert.equal(write({ ...payload, actualLoadJSON: JSON.stringify(load) }).status, 'rejected');
        assert.deepEqual(s.table('LOG_Flights'), before);
      }
      const result = write(payload);
      if (!online) assert.equal(result.status, 'persisted', result.error);
      assert.equal(JSON.parse(s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON]).crew.copilot, 'Test Student');
      if (!online) {
        const repeat = s.operation('saveMissionToLog', [payload]);
        assert.equal(s.apply(repeat).status, 'persisted');
        const committed = clone(s.table('LOG_Flights'));
        assert.equal(s.apply(repeat).duplicate, true);
        assert.deepEqual(s.table('LOG_Flights'), committed);
      } else {
        write(payload);
        assert.equal(s.table('LOG_Flights').length, 2);
      }
      const substitutedLegacy = { ...s.brief(A), copilot: 'Test Pilot Junior' };
      if (online) assert.throws(() => write(substitutedLegacy), /copilot/);
      else assert.equal(write(substitutedLegacy).status, 'rejected');
    }
  }
});

test('rear-seat student is preserved through W&B replay, server restore, duty and report eligibility', () => {
  for (const [online, type] of [[false, 'STUDENT'], [true, 'STUDENT'], [false, 'PILOT'], [true, 'PILOT']]) {
    const s = crewWBFixture('Test Student', type);
    s.activate();
    const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
    const front = wb.seats[type === 'STUDENT' ? 'Pilot Seat' : 'Copilot Seat'], rear = wb.seats['LH Mid Seat'];
    [front.passenger, rear.passenger] = [rear.passenger, front.passenger];
    Object.values(wb.seats).forEach(seat => {
      if (seat.passenger) { seat.passenger.actualWeight = seat.passenger.weight; seat.passenger.verified = true; }
    });
    const expectedWeight = Object.values(wb.seats).reduce((sum, seat) => sum + (seat.passenger?.weight || 0), 0);
    const op = s.operation('saveWBToLog', [A, wb]);
    if (online) assert.equal(s.online(() => s.context.saveWBToLog(A, wb)), true);
    else {
      const result = s.apply(op);
      assert.equal(result.status, 'persisted', result.error);
      assert.equal(s.apply(op).duplicate, true);
    }
    const restored = s.context._initializeWBFromSpreadsheet_(s.ss, A);
    assert.equal(restored.seats['LH Mid Seat'].passenger.name, 'Test Student');
    assert.equal(restored.seats[type === 'STUDENT' ? 'Pilot Seat' : 'Copilot Seat'].passenger.name, front.passenger.name);
    assert.equal(Object.values(restored.seats).reduce((sum, seat) => sum + seat.occupiedWeight, 0), expectedWeight);
    assert.equal(restored.seats['LH Mid Seat'].arm, 60);
    assert.equal(restored.crew.pic, 'Test Pilot');
    assert.equal(s.context._flightCrewForRow_(s.ss, s.table('LOG_Flights')[1]).members[1].name, 'Test Student');
    if (online) s.online(() => s.context.recordDebriefLog({ ...s.debrief(), trainingDebrief: null }));
    else assert.equal(s.apply(s.operation('recordDebriefLog', [{ ...s.debrief(), trainingDebrief: null }])).status, 'persisted');
    if (type === 'STUDENT') assert.equal(JSON.parse(s.table('LOG_Duty')[1][5]).flightHours, 1);
    else assert.equal(s.context._dutyDailyFlightSummary_(s.ss, 'Test Student', '2026-12-20').totalFlightHours, 1);
    assert.ok(Array.from(s.context._postFlightResolveOnboardPilotEmails_(s.ss,
      { summary: { pilot: 'Test Pilot', copilot: 'Test Student' } }, {}, null)).includes('student@example.test'));
  }
});

test('W&B rear-seat flexibility still rejects duplicate crew, unverified occupants and altered aircraft seats', () => {
  const s = crewWBFixture();
  s.activate();
  const wb = s.context._initializeWBFromSpreadsheet_(s.ss, A);
  Object.values(wb.seats).forEach(seat => {
    if (seat.passenger) { seat.passenger.actualWeight = seat.passenger.weight; seat.passenger.verified = true; }
  });
  const before = clone(s.table('LOG_Flights'));
  for (const change of [
    value => { value.seats['LH Mid Seat'].passenger.verified = false; },
    value => { value.seats['LH Mid Seat'].arm = 1; },
    value => { value.seats['LH Mid Seat'].passenger = clone(value.seats['Pilot Seat'].passenger); },
    value => { delete value.seats['Pilot Seat']; },
    value => { value.crew.members[1].name = 'Test Pilot Junior'; }
  ]) {
    const invalid = clone(wb);
    change(invalid);
    assert.throws(() => s.online(() => s.context.saveWBToLog(A, invalid)), /crew|seat|weight|identity/i);
    assert.deepEqual(s.table('LOG_Flights'), before);
  }
});

test('malformed historical load and Dispatch evidence do not block other valid same-day duty flights', () => {
  const s = crewWBFixture();
  s.activate(A); s.activate(B);
  for (const id of [A, B]) assert.equal(s.apply(s.operation('recordDebriefLog',
    [{ ...s.debrief(id), trainingDebrief: null }], id)).status, 'persisted');
  s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = '{broken';
  const pic = s.context._dutyDailyFlightSummary_(s.ss, 'Test Pilot', '2026-12-20');
  const student = s.context._dutyDailyFlightSummary_(s.ss, 'Test Student', '2026-12-20');
  assert.equal(pic.totalFlightHours, 2);
  assert.equal(student.totalFlightHours, 1);
  assert.equal(pic.reviewIssues[0].flightId, A);
  assert.throws(() => s.context._flightCrewForRow_(s.ss, s.table('LOG_Flights')[1]));
  s.table('DB_Dispatch')[1][s.app.DISPATCH_COL.RAW_DATA] = '{broken';
  s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = '{}';
  assert.equal(s.context._dutyDailyFlightSummary_(s.ss, 'Test Pilot', '2026-12-20').totalFlightHours, 2);
  s.context._toolsDutyContext_ = () => ({ canManageAll: true });
  s.context._toolsDutyCanViewAllLogs_ = () => true;
  const report = s.online(() => s.context.getToolsDutyLogs({ fromYmd: '2026-12-20', toYmd: '2026-12-20' }));
  assert.equal(report.success, true, report.error);
  assert.ok(report.rows.some(row => row.crewReviewIssues.length));
  s.table('LOG_Flights')[1][s.app.LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] = JSON.stringify({
    crew: { version: 2, pic: 'Test Pilot', copilot: 'Test Student', members: null }
  });
  assert.equal(s.context._dutyDailyFlightSummary_(s.ss, 'Test Pilot', '2026-12-20').totalFlightHours, 2);
  assert.throws(() => s.context._flightCrewForRow_(s.ss, s.table('LOG_Flights')[1]));
});

test('TBD mission planning retains save capability without granting pilot authorization', () => {
  const s = crewWBFixture('');
  Object.assign(s.context, { _buildMissionMxReview_: () => ({}),
    _supervisorAircraftTypeFromRegistration_: () => 'TEST206',
    isPilotAuthorizedForAircraftRole_: () => false, _enforceMissionCvaSchedulingPolicy_: () => ({}),
    checkFatigue: () => [], _mxSyncFlightMissionCalendar_: () => ({}),
    rewriteSheetData_: (sheet, values) => { s.table('DB_Dispatch').splice(0, Infinity, ...clone(values)); } });
  const payload = { isNew: false, date: '2026-12-20', acft: 'PT-TEST', pilot: 'TBD', copilot: '',
    legs: [{ flightLegId: A, from: 'SBTEST', to: 'SBEND', time: 1 }] };
  s.online(() => s.context._saveMissionLocked_(payload));
  assert.equal(s.table('DB_Dispatch')[1][s.app.DISPATCH_COL.PILOT], 'TBD');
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

function enableNotifications(s, start = new Date(Date.now() - 4 * 86400000).toISOString()) {
  s.properties.ENABLE_OFFLINE_NOTIFICATIONS = '1';
  s.properties.OFFLINE_NOTIFICATION_START_AT = start;
}

function notification(s, operationId, key) {
  return JSON.parse(s.table('OFFLINE_SYNC_REVIEW').find(row => row[0] === operationId)[8])
    .items.find(item => item.key === key);
}

test('notification delivery is independent, receipt-verified and at most once on replay', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  const op = s.operation('sendDispatchEmail', [{
    emails: ['ops@example.test'], subject: 'Dispatch Release', message: 'Fixture release'
  }], A, new Date().toISOString());
  const saved = s.apply(op);
  assert.equal(saved.status, 'persisted', saved.error);
  const receipt = clone(s.table('OFFLINE_SYNC_REVIEW').find(row => row[0] === op.id).slice(0, 7));
  assert.equal(notification(s, op.id, 'notification_dispatch_email').status, 'pending');
  const req = { operationId: op.id, key: 'notification_dispatch_email' };
  const send = s.context.MailApp.sendEmail;
  s.context.MailApp.sendEmail = message => {
    assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'sending');
    send(message);
  };
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'accepted');
  assert.equal(s.notifications.length, 1);
  assert.match(s.notifications[0][0].body, /Recorded event time \(UTC\):/);
  assert.equal(s.apply(op).duplicate, true);
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'accepted');
  assert.equal(s.notifications.length, 1);
  assert.deepEqual(s.table('OFFLINE_SYNC_REVIEW').find(row => row[0] === op.id).slice(0, 7), receipt);
});

test('ambiguous delivery never auto-retries; explicit verified resolution preserves the receipt', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  const op = s.operation('sendDispatchEmail', [{
    emails: ['ops@example.test'], subject: 'Release', message: 'Fixture'
  }], A, new Date().toISOString());
  assert.equal(s.apply(op).status, 'persisted');
  const req = { operationId: op.id, key: 'notification_dispatch_email' };
  s.context.MailApp.sendEmail = () => { s.notifications.push('accepted'); throw Error('lost acknowledgement'); };
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'uncertain');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'uncertain');
  assert.equal(s.notifications.length, 1);
  const attempt = notification(s, op.id, req.key).attemptId;
  assert.equal(s.context._offlineNotificationResolve_(s.ss, s.actor, { ...req,
    attemptId: attempt, resolution: 'confirmed_delivered' }).status, 'rejected');
  assert.equal(s.context._offlineNotificationResolve_(s.ss, s.actor, { ...req, authorized: true,
    attemptId: attempt, resolution: 'confirmed_delivered' }).status, 'delivered');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'delivered');
  assert.equal(s.notifications.length, 1);
});

test('stale and pre-activation notifications remain review-only and are never delivered', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  const cases = [
    { hours: 25, subject: 'Station Passage' },
    { hours: 73, subject: 'Dispatch Release' }
  ];
  for (const sample of cases) {
    const op = s.operation('sendDispatchEmail', [{
      emails: ['ops@example.test'], subject: sample.subject, message: 'Old event'
    }], A, new Date(Date.now() - sample.hours * 3600000).toISOString());
    assert.equal(s.apply(op).status, 'persisted');
    assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, {
      operationId: op.id, key: 'notification_dispatch_email'
    }).status, 'review_required');
  }
  s.properties.OFFLINE_NOTIFICATION_START_AT = new Date(Date.now() - 3600000).toISOString();
  const old = s.operation('sendFlightFollowMessage', [{ reg: 'PT-TEST', text: 'Old position' }], A,
    new Date(Date.now() - 2 * 3600000).toISOString());
  assert.equal(s.apply(old).status, 'persisted');
  assert.equal(notification(s, old.id, 'notification_flight_follow').status, 'review_required');
  assert.equal(s.notifications.length, 0);
});

test('redacted webhook payloads remain review-only without storing the secret', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  const secret = 'https://example.test/secret-hook';
  const op = s.operation('sendEnroutePositionReport', [{
    text: 'Position', webhookUrl: secret
  }], A, new Date().toISOString());
  assert.equal(s.apply(op).status, 'persisted');
  const item = notification(s, op.id, 'notification_enroute_chat');
  assert.equal(item.status, 'review_required');
  assert.match(item.detail, /redacted/);
  assert.equal(JSON.stringify(s.table('OFFLINE_SYNC_REVIEW')).includes(secret), false);
  assert.equal(s.notifications.length, 0);
});

test('post-flight and maintenance notifications have separate durable outcomes after flight commit', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  const op = s.operation('recordDebriefLog', [s.debrief()], A, new Date().toISOString());
  const result = s.apply(op);
  assert.equal(result.status, 'persisted', result.error);
  const record = clone(s.table('LOG_Flights'));
  const post = { operationId: op.id, key: 'notification_postflight_email' };
  const maintenance = { operationId: op.id, key: 'notification_maintenance_email' };
  assert.equal(notification(s, op.id, post.key).status, 'pending');
  assert.equal(notification(s, op.id, maintenance.key).status, 'pending');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, post).status, 'accepted');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, maintenance).status, 'accepted');
  assert.equal(s.notifications.length, 2);
  assert.equal(s.notifications[0], 'post-flight');
  assert.match(s.notifications[1][0].body, /Recorded event time \(UTC\):/);
  assert.deepEqual(s.table('LOG_Flights'), record);
  assert.equal(s.apply(op).duplicate, true);
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, maintenance).status, 'accepted');
  assert.equal(s.notifications.length, 2);
});

test('maintenance reconciliation enables only an eligible new notification and never historical delivery', () => {
  for (const scenario of ['enabled', 'disabled', 'legacy']) {
    const s = fixture(); s.activate();
    if (scenario !== 'disabled') enableNotifications(s);
    s.remove('LOG_Audit');
    const op = s.operation('recordDebriefLog', [s.debrief()], A, new Date().toISOString());
    assert.equal(s.apply(op).status, 'persisted');
    assert.equal(notification(s, op.id, 'notification_maintenance_email').status, 'review_required');
    const row = s.table('OFFLINE_SYNC_REVIEW').find(entry => entry[0] === op.id);
    if (scenario === 'legacy') {
      const state = JSON.parse(row[8]);
      delete state.notificationPlanVersion;
      row[8] = JSON.stringify(state);
    }
    if (scenario === 'disabled') enableNotifications(s);
    s.ss.insertSheet('LOG_Audit').appendRow(['Timestamp', 'Actor', 'Aircraft', 'Action', 'Old', 'New', 'Note']);
    assert.equal(s.reconcile(op.id).status, 'completed');
    const item = notification(s, op.id, 'notification_maintenance_email');
    assert.equal(item.status, scenario === 'enabled' ? 'pending' : 'review_required', scenario);
    assert.equal(s.notifications.length, 0);
    const auditRows = s.table('LOG_Audit').length;
    assert.equal(s.reconcile(op.id).status, 'completed');
    assert.equal(s.table('LOG_Audit').length, auditRows);
    assert.equal(notification(s, op.id, 'notification_maintenance_email').status, item.status);
  }
});

test('flight-follow and Chat reuse configured destinations and label the original event time', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  s.context.FF_RECIPIENTS_ = ['fallback@example.test'];
  s.add('SCHED_Config', [['CONFIG_KEY', 'CONFIG_VALUE', 'ACTIVE'],
    ['FLIGHT_FOLLOW_RECIPIENTS', 'one@example.test,two@example.test', true]]);
  s.properties.GOOGLE_CHAT_WEBHOOK_URL = 'https://example.test/fixture-chat';
  const requests = [];
  s.context.UrlFetchApp = { fetch: (url, options) => {
    requests.push({ url, options });
    return { getResponseCode: () => 200 };
  } };
  const eventAt = new Date(Date.now() - 3 * 3600000).toISOString();
  const ff = s.operation('sendFlightFollowMessage', [{ flightLegId: A, reg: 'PT-TEST', sender: 'AutoLog',
    text: 'Fixture airborne', eventAt }], A, new Date().toISOString());
  assert.equal(s.apply(ff).status, 'persisted');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, {
    operationId: ff.id, key: 'notification_flight_follow'
  }).status, 'accepted');
  assert.equal(s.notifications[0][0].to, 'one@example.test,two@example.test');
  assert.match(s.notifications[0][0].body, new RegExp(eventAt));
  const position = s.operation('sendEnroutePositionReport', [{ flightLegId: A,
    missionId, text: 'Fixture position' }], A, new Date().toISOString());
  assert.equal(s.apply(position).status, 'persisted');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, {
    operationId: position.id, key: 'notification_enroute_chat'
  }).status, 'accepted');
  assert.equal(requests.length, 1);
  assert.equal(requests[0].url, 'https://example.test/fixture-chat');
  assert.match(JSON.parse(requests[0].options.payload).text, /Recorded event time \(UTC\):/);
  assert.ok(s.opened.every(id => id === 'development-only'));
});

test('offline post-flight email uses the configured spreadsheet and both crew plus extra recipients', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  s.context.ScriptApp = { getService: () => ({ getUrl: () => 'https://example.test/flight' }) };
  s.context.getToolsFlightDetailReport = (payload, context) => {
    assert.equal(context.ss, s.ss);
    return { success: true, flightId: A, summary: { pilot: 'Test Pilot', copilot: 'Test Student' } };
  };
  s.context._toolsDutyReadConfigMap_ = spreadsheet => {
    assert.equal(spreadsheet, s.ss);
    return { POSTFLIGHT_EMAIL_EXTRA_RECIPIENTS: 'extra@example.test,pilot@example.test' };
  };
  s.context._sendPostFlightReportToStudent_ = s.sendPostFlight;
  const op = s.operation('recordDebriefLog', [s.debrief()], A, new Date().toISOString());
  assert.equal(s.apply(op).status, 'persisted');
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, {
    operationId: op.id, key: 'notification_postflight_email'
  }).status, 'accepted');
  assert.deepEqual(s.notifications[0][0].to.split(',').sort(),
    ['extra@example.test', 'pilot@example.test', 'student@example.test']);
  assert.match(s.notifications[0][0].body, /Recorded event time \(UTC\):/);
});

test('lost ledger acknowledgement and modified receipt evidence never resend a notification', () => {
  const s = fixture(); s.activate(); enableNotifications(s);
  const op = s.operation('sendDispatchEmail', [{
    emails: ['ops@example.test'], subject: 'Release', message: 'Fixture'
  }], A, new Date().toISOString());
  assert.equal(s.apply(op).status, 'persisted');
  const req = { operationId: op.id, key: 'notification_dispatch_email' };
  let flushes = 0;
  s.context.SpreadsheetApp.flush = () => { if (++flushes === 2) throw Error('lost ledger acknowledgement'); };
  assert.throws(() => s.context._offlineNotificationDeliver_(s.ss, s.actor, req), /lost ledger acknowledgement/);
  s.context.SpreadsheetApp.flush = () => {};
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, req).status, 'accepted');
  assert.equal(s.notifications.length, 1);
  const tampered = s.operation('sendDispatchEmail', [{
    emails: ['ops@example.test'], subject: 'Release', message: 'Original'
  }], A, new Date().toISOString());
  assert.equal(s.apply(tampered).status, 'persisted');
  const receipt = s.table('OFFLINE_SYNC_REVIEW').find(row => row[0] === tampered.id);
  receipt[9] = JSON.stringify([{ emails: ['other@example.test'], subject: 'Release', message: 'Modified' }]);
  assert.equal(s.context._offlineNotificationDeliver_(s.ss, s.actor, {
    operationId: tampered.id, key: 'notification_dispatch_email'
  }).status, 'review_required');
  assert.equal(s.notifications.length, 1);
});

test('changed backend sources and every generated PWA inline script pass parser-backed JavaScript checks', () => {
  const acorn = require('acorn');
  for (const file of ['Backend_Flight.js', 'Backend_Utils.js', 'Backend_Pilot.js', 'Backend_Other.js',
    'Backend_OfflineSync.js', 'Backend_OfflineNotifications.js', 'Backend_OfflineSyncAPI.js']) {
    acorn.parse(fs.readFileSync(path.join(root, file), 'utf8'), { ecmaVersion: 'latest' });
  }
  const pwa = process.env.PWA_TEST_ROOT || path.join(root, '..', 'Flight_App_PWA');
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
