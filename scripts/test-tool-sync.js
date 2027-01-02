const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
test('GAS and PWA use identical coordinate parsers', { skip: !process.env.PWA_TEST_ROOT }, () => {
  const gas = fs.readFileSync(path.join(root, 'ToolCoordinates.html'), 'utf8')
    .replace(/^<script>\s*/, '').replace(/\s*<\/script>\s*$/, '').trim();
  const pwa = fs.readFileSync(path.join(process.env.PWA_TEST_ROOT, 'tool-coordinates.js'), 'utf8').trim();
  assert.equal(gas, pwa);
});
function extract(file, name) {
  const text = fs.readFileSync(path.join(root, file), 'utf8');
  const match = text.match(new RegExp(`^function ${name}\\(`, 'm'));
  assert.ok(match, name);
  const tail = text.slice(match.index);
  for (const end of tail.matchAll(/^\}/gm)) {
    const candidate = tail.slice(0, end.index + 1);
    try { new vm.Script(candidate); return candidate; } catch (error) {
      if (error.name !== 'SyntaxError') throw error;
    }
  }
  throw Error('Unable to parse ' + name);
}

function fixture() {
  const tables = {
    DB_Waypoints: [['WP_ID', 'LATITUDE', 'LONGITUDE', 'TYPE'], ['EXIST', -3, -60, 'FIX']],
    DB_Airports: [['ICAO', 'RWY_IDENT', 'NOME', 'LATITUDE', 'LONGITUDE', 'ELEVATION', 'SURFACE',
      'INFRASTRUCTURE', 'RUNWAY_HEADING', 'KNOWN_FEATURES'],
    ['SBXX', '09', 'EXISTING', -3, -60, 100, 'WATER', 'WATER', 90, '']],
    DB_Passengers: [['PASSENGER_NAME', 'ID_TYPE', 'ID_NUMBER_CPF_PASSPORT', 'DOB', 'WEIGHT_KG',
      'GENDER', 'PHONE', 'NOTES', 'LAST_FLOWN']],
    DB_Dispatch: [['FLIGHT_ID', 'PILOT'], ['SCHEDULED-1', 'Pilot']],
    RUNWAY_WALKTHROUGH_LOG: [['STAGING_ID', 'ICAO', 'RWY_IDENT', 'PILOT_NAME', 'PILOT_EMAIL', 'WALK_DATE',
      'NOTES', 'FEATURES_JSON', 'STATUS', 'SUPERVISOR_NAME', 'SUPERVISOR_NOTES', 'APPROVED_AT', 'PUBLISHED_AT',
      'ENTRY_KIND', 'SURVEY_JSON', 'OFFICIAL_JSON', 'CAPTURE_SUMMARY_JSON', 'DEVICE_INFO_JSON']],
    OFFLINE_SYNC_REVIEW: [['Operation_ID', 'Flight_Leg_ID', 'Actor', 'Request_Digest', 'Revision',
      'Committed_At', 'Method', 'Review_Status', 'Deferred_Effects', 'Review_Payload']]
  };
  const ids = { DB_Waypoints: 1, DB_Airports: 2, OFFLINE_SYNC_REVIEW: 3, DB_Passengers: 4, DB_Dispatch: 5, RUNWAY_WALKTHROUGH_LOG: 6 };
  const sheets = Object.fromEntries(Object.keys(tables).map(name => [name, {
    getSheetId: () => ids[name],
    getDataRange: () => ({ getValues: () => structuredClone(tables[name]) }),
    appendRow(row) { tables[name].push(Array.from(row)); }
  }]));
  const ss = { getId: () => 'fixture', getSpreadsheetTimeZone: () => 'UTC',
    getSheetByName: name => sheets[name] || null };
  const props = { ENABLE_OFFLINE_TOOL_SYNC: '1' };
  let lost = false, failBefore = false, batchRequests = [];
  const context = {
    APP_SHEETS: { WAYPOINTS: 'DB_Waypoints', AIRPORTS: 'DB_Airports', PASSENGERS: 'DB_Passengers' },
    SpreadsheetApp: { getActiveSpreadsheet: () => ss },
    PropertiesService: { getScriptProperties: () => ({ getProperty: key => props[key] }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    Utilities: { DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (algorithm, value) => crypto.createHash(algorithm).update(value).digest(),
      formatDate: value => value.toISOString().replace(/Z$/, ''),
      base64EncodeWebSafe: bytes => Buffer.from(bytes).toString('base64url') },
    Sheets: { Spreadsheets: { batchUpdate({ requests }) {
      batchRequests = structuredClone(requests);
      if (failBefore) { failBefore = false; throw Error('batch failed'); }
      const copy = structuredClone(tables);
      for (const req of requests) {
        if (!req.appendCells) continue;
        const name = Object.keys(ids).find(key => ids[key] === req.appendCells.sheetId);
        const cells = req.appendCells.rows[0].values;
        copy[name].push(cells.map(cell => cell.userEnteredValue?.stringValue ??
          cell.userEnteredValue?.numberValue ?? cell.userEnteredValue?.boolValue ?? ''));
      }
      for (const name of Object.keys(tables)) tables[name] = copy[name];
      if (lost) { lost = false; throw Error('lost response'); }
    } } },
    console: { warn() {}, error() {} }
  };
  vm.createContext(context);
  vm.runInContext(['getRequiredSheet_', '_ensureRunwayWalkthroughLogSchema_'].map(n => extract('Backend_Utils.js', n)).join('\n'), context);
  vm.runInContext(extract('Backend_Flight.js', 'addWaypointToDatabase'), context);
  vm.runInContext(extract('Backend_Dispatch.js', 'savePassengerToDB'), context);
  vm.runInContext(['_airportRegistrationRunway_', 'addWaterRunwayToDatabase', 'submitRunwaySurvey'].map(n => extract('Backend_Other.js', n)).join('\n'), context);
  vm.runInContext(fs.readFileSync(path.join(root, 'Backend_OfflineSync.js'), 'utf8'), context);
  vm.runInContext(['_toolSyncEnabled_', 'pwaOfflineSyncAPI'].map(n => extract('Backend_OfflineSyncAPI.js', n)).join('\n'), context);
  vm.runInContext(fs.readFileSync(path.join(root, 'Backend_ToolSync.js'), 'utf8'), context);
  const actor = { email: 'pilot@example.test', staffName: 'Fixture Pilot' };
  context._offlineSyncStaffContext_ = () => ({ ss, actor });
  const operation = (method, payload, id = crypto.randomUUID()) => ({
    id: 'tool_' + id, method, args: [payload], flightLegId: '', actorKey: context._offlineSyncDigest_(['fixture', actor.email]),
    queuedAt: '2026-12-31T12:00:00.000Z'
  });

  return { tables, ss, actor, context, props, operation, lose: () => { lost = true; },
    failBefore: () => { failBefore = true; },
    requests: () => batchRequests };
}

test('authenticated API advertises and routes survey synchronization', () => {
  const f = fixture();
  f.tables.DB_Dispatch.splice(1);
  const ready = f.context.pwaOfflineSyncAPI('flightSyncReady', []);
  assert.equal(ready.capabilities.toolRunwaySurvey, 1);
  assert.equal(ready.toolSyncWritesEnabled, true);
  const op = f.operation('submitRunwaySurvey', { icao: 'SBXX', rwyIdent: '09',
    pilotName: 'Untrusted', survey: { mode: 'WATER_STRAIGHT' } });
  assert.equal(op.actorKey, ready.actorKey);
  const result = f.context.pwaOfflineSyncAPI('applyToolSyncOperation', [op]);
  assert.equal(result.status, 'persisted');
  assert.equal(result.submissionDisposition, 'submitted-for-supervisor-review');
  assert.equal(f.tables.RUNWAY_WALKTHROUGH_LOG[1][3], f.actor.staffName);
  assert.equal(f.context.pwaOfflineSyncAPI('reconcileToolSyncOperation', [op]).duplicate, true);
});

test('survey staging and receipt are atomic and retry-safe', () => {
  const f = fixture();
  f.tables.DB_Dispatch.splice(1);
  const payload = { icao: 'SBXX', rwyIdent: '09', pilotName: 'Spoofed', pilotEmail: 'wrong',
    features: [{ capturedAt: '2026-01-01T10:00:00Z' }],
    survey: { perimeterTrace: [{ ts: 12345 }], photoUploads: [] }, official: {}, captureSummary: {}, deviceInfo: {} };
  const op = f.operation('submitRunwaySurvey', payload);
  const airports = structuredClone(f.tables.DB_Airports);
  f.failBefore();
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'retry');
  assert.equal(f.tables.RUNWAY_WALKTHROUGH_LOG.length, 1);
  assert.equal(f.tables.OFFLINE_SYNC_REVIEW.length, 1);
  f.lose();
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'retry');
  const retried = f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  assert.equal(retried.status, 'persisted');
  assert.equal(retried.duplicate, true);
  assert.equal(retried.submissionDisposition, 'submitted-for-supervisor-review');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, true).status, 'persisted');
  assert.equal(f.tables.RUNWAY_WALKTHROUGH_LOG.length, 2);
  const row = f.tables.RUNWAY_WALKTHROUGH_LOG[1];
  assert.equal(row[3], 'Fixture Pilot');
  assert.equal(row[4], f.actor.email);
  assert.equal(row[8], 'PENDING');
  assert.equal(JSON.parse(row[14]).perimeterTrace[0].ts, 12345);
  assert.deepEqual(JSON.parse(row[14])._originalSubmission, payload);
  assert.equal(row[9], '');
  assert.equal(row[11], '');
  assert.deepEqual(f.tables.DB_Airports, airports);
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, { ...op, args: [{ ...payload, notes: 'changed' }] }, false).status, 'conflict');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, f.operation('submitRunwaySurvey',
    { ...payload, survey: { photoUploads: [{ name: 'photo' }] } }), false).status, 'rejected');
});

test('explicit water survey dependencies require the original verified registration', () => {
  const f = fixture();
  f.tables.DB_Dispatch.splice(1);
  const run = op => f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  const data = { waterName: 'São José', elevationFt: 0, midpointLat: -3.5, midpointLon: -60.25,
    runwayDesignators: '09,18L,36' };
  const registration = f.operation('addWaterRunwayToDatabase', data);
  const payload = { icao: 'W-SAO-JOSE', rwyIdent: '18L', features: [],
    survey: { mode: 'WATER_STRAIGHT', perimeterTrace: [{ lat: -3.5, ts: 12345 }],
      obstacles: [{ angle: 12, capturedAt: '2026-01-02T03:04:05Z' }], photos: [] } };
  const survey = f.operation('submitRunwaySurvey', { ...payload, registrationOperation: registration });
  assert.equal(run(survey).status, 'waiting-for-registration');
  assert.equal(run(registration).status, 'persisted');
  assert.equal(JSON.parse(f.tables.DB_Airports[2][9]).registrationOperationId, registration.id);
  assert.equal(run(f.operation('submitRunwaySurvey',
    { ...payload, registrationOperation: { ...registration, id: 'tool_unverified_registration' } })).status, 'conflict');
  assert.equal(run(f.operation('submitRunwaySurvey',
    { ...payload, registrationOperation: { ...registration, args: [{ ...data, waterName: 'Other' }] } })).status, 'conflict');
  assert.equal(run(f.operation('submitRunwaySurvey',
    { ...payload, registrationOperation: { ...registration, actorKey: 'wrong-account' } })).status, 'conflict');
  assert.equal(run(f.operation('submitRunwaySurvey', { ...payload, registrationOperation: null })).status, 'conflict');
  assert.equal(run(f.operation('submitRunwaySurvey',
    { ...payload, rwyIdent: '27', registrationOperation: registration })).status, 'waiting-for-registration');
  assert.equal(run(f.operation('submitRunwaySurvey',
    { ...payload, icao: 'SBXX', rwyIdent: '09', registrationOperation: registration })).status, 'conflict');
  const originalReceipt = structuredClone(f.tables.OFFLINE_SYNC_REVIEW[1]);
  f.tables.OFFLINE_SYNC_REVIEW.splice(1, 1);
  assert.equal(run(survey).status, 'waiting-for-registration');
  f.tables.OFFLINE_SYNC_REVIEW.push(structuredClone(originalReceipt));
  f.tables.OFFLINE_SYNC_REVIEW[1][2] = 'other@example.test';
  assert.equal(run(survey).status, 'conflict');
  f.tables.OFFLINE_SYNC_REVIEW[1] = originalReceipt;
  const airports = structuredClone(f.tables.DB_Airports);
  f.lose();
  assert.equal(run(survey).status, 'retry');
  assert.equal(run(survey).duplicate, true);
  assert.equal(f.tables.RUNWAY_WALKTHROUGH_LOG.length, 2);
  const row = f.tables.RUNWAY_WALKTHROUGH_LOG[1];
  assert.equal(row[8], 'PENDING');
  assert.deepEqual(JSON.parse(row[14])._originalSubmission, survey.args[0]);
  assert.deepEqual(f.tables.DB_Airports, airports);
  assert.equal(f.tables.DB_Dispatch.length, 1);
  assert.equal(f.context._toolSyncOperation_(f.ss, { email: 'other@example.test', staffName: 'Other' }, survey, false).status, 'rejected');
  f.ss.getId = () => 'another-spreadsheet';
  assert.equal(run(survey).status, 'rejected');
});

test('another authorized pilot can survey a verified server runway without the private registration operation', () => {
  const f = fixture();
  f.tables.DB_Dispatch.splice(1);
  const pilotB = { email: 'pilot-b@example.test', staffName: 'Pilot B' };
  const runA = op => f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  const opB = payload => ({ ...f.operation('submitRunwaySurvey', payload),
    actorKey: f.context._offlineSyncDigest_([f.ss.getId(), pilotB.email]) });
  const runB = op => f.context._toolSyncOperation_(f.ss, pilotB, op, false);
  const registration = f.operation('addWaterRunwayToDatabase', {
    waterName: 'Shared Lake', elevationFt: 2, midpointLat: -3, midpointLon: -61, runwayDesignators: '09,18L'
  });
  const payload = { icao: 'W-SHARED-LAKE', rwyIdent: '18L', survey: { mode: 'WATER_STRAIGHT', photos: [] } };
  assert.equal(runB(opB(payload)).status, 'waiting-for-registration');
  f.failBefore();
  assert.equal(runA(registration).status, 'retry');
  assert.equal(runB(opB({ ...payload, committed: true })).status, 'waiting-for-registration');
  assert.equal(runA(registration).status, 'persisted');
  const airports = structuredClone(f.tables.DB_Airports);
  assert.equal(runB(opB({ ...payload, registrationOperation: registration })).status, 'conflict');
  assert.equal(runB(opB({ ...payload, registrationOperation: { ...registration,
    actorKey: f.context._offlineSyncDigest_([f.ss.getId(), pilotB.email]) } })).status, 'conflict');
  const survey = opB(payload);
  f.lose();
  assert.equal(runB(survey).status, 'retry');
  assert.equal(runB(survey).duplicate, true);
  assert.equal(f.tables.RUNWAY_WALKTHROUGH_LOG.length, 2);
  const row = f.tables.RUNWAY_WALKTHROUGH_LOG[1];
  assert.equal(row[3], pilotB.staffName);
  assert.equal(row[4], pilotB.email);
  assert.equal(row[8], 'PENDING');
  assert.equal(row[11], '');
  assert.deepEqual(f.tables.DB_Airports, airports);
  assert.equal(f.tables.DB_Dispatch.length, 1);
  assert.equal(JSON.parse(airports[2][9]).registrationOperationId, registration.id);
  assert.equal(runB(opB({ ...payload, rwyIdent: '27' })).status, 'waiting-for-registration');
});

test('server runway provenance requires a unique valid committed registration receipt', () => {
  const f = fixture();
  const registration = f.operation('addWaterRunwayToDatabase', {
    waterName: 'Verified Lake', elevationFt: 2, midpointLat: -3, midpointLon: -61, runwayDesignators: '09,18'
  });
  const run = op => f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  assert.equal(run(registration).status, 'persisted');
  const payload = { icao: 'W-VERIFIED-LAKE', rwyIdent: '18', survey: {} };
  const survey = () => run(f.operation('submitRunwaySurvey', payload));
  const receipt = structuredClone(f.tables.OFFLINE_SYNC_REVIEW[1]);
  f.tables.OFFLINE_SYNC_REVIEW.splice(1, 1);
  assert.equal(survey().status, 'waiting-for-registration');
  f.tables.OFFLINE_SYNC_REVIEW.push(structuredClone(receipt), structuredClone(receipt));
  assert.equal(survey().status, 'conflict');
  f.tables.OFFLINE_SYNC_REVIEW.pop();
  for (const [index, value] of [[1, 'flight'], [2, ''], [3, 'bad'], [4, 'tool:other'],
    [5, 'not-a-date'], [6, 'savePassengerToDB']]) {
    f.tables.OFFLINE_SYNC_REVIEW[1] = structuredClone(receipt);
    f.tables.OFFLINE_SYNC_REVIEW[1][index] = value;
    assert.equal(survey().status, 'conflict');
  }
  f.tables.OFFLINE_SYNC_REVIEW[1] = structuredClone(receipt);
  const row = f.tables.DB_Airports.find(item => item[0] === payload.icao && item[1] === payload.rwyIdent);
  const known = JSON.parse(row[9]);
  for (const changes of [{ runwayPair: '09' }, { source: 'other' }, { waterRunway: false },
    { registrationOperationId: 'invalid' }, { registrationOperationId: '' }, { registrationOperationId: null }]) {
    row[9] = JSON.stringify({ ...known, ...changes });
    assert.equal(survey().status, 'conflict');
  }
  row[9] = JSON.stringify(known);
  assert.equal(survey().status, 'persisted');
});

test('survey dependencies reject wrong directions and accept existing authoritative references', () => {
  const f = fixture();
  const run = op => f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  const existing = { icao: 'SBXX', rwyIdent: '09', survey: { mode: 'WATER_STRAIGHT' } };
  assert.equal(run(f.operation('submitRunwaySurvey', existing)).status, 'persisted');
  assert.equal(run(f.operation('submitRunwaySurvey', { ...existing, survey: { photos: {} } })).status, 'persisted');
  assert.equal(f.context._toolSyncOperation_(f.ss, { email: f.actor.email, staffName: '' },
    f.operation('submitRunwaySurvey', existing), false).status, 'rejected');
  f.props.ENABLE_OFFLINE_TOOL_SYNC = '0';
  assert.equal(run(f.operation('submitRunwaySurvey', existing)).status, 'rejected');
  f.props.ENABLE_OFFLINE_TOOL_SYNC = '1';
  const registration = f.operation('addWaterRunwayToDatabase', {
    waterName: 'Lake', elevationFt: 12, midpointLat: -4, midpointLon: -61, runwayDesignators: '09,18' });
  assert.equal(run(registration).status, 'persisted');
  const changed = structuredClone(f.tables.DB_Airports.find(row => row[0] === 'W-LAKE' && row[1] === '18'));
  changed[1] = '27';
  f.tables.DB_Airports.push(changed);
  assert.equal(run(f.operation('submitRunwaySurvey', {
    icao: 'W-LAKE', rwyIdent: '27', registrationOperation: registration, survey: { mode: 'WATER_STRAIGHT' }
  })).status, 'conflict');
  f.tables.DB_Airports.push(structuredClone(f.tables.DB_Airports[1]));
  assert.equal(run(f.operation('submitRunwaySurvey', existing)).status, 'conflict');
  assert.equal(run(f.operation('submitRunwaySurvey', { ...existing, survey: { obstacle: { photoUrl: 'drive-id' } } })).status, 'rejected');
});

test('water registration using headings verifies only the recorded directions', () => {
  const f = fixture();
  const run = op => f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  const registration = f.operation('addWaterRunwayToDatabase', {
    waterName: 'Heading Lake', elevationFt: 2, midpointLat: -3, midpointLon: -61, runwayHeadings: '90,,180'
  });
  assert.equal(run(registration).status, 'persisted');
  const rows = f.tables.DB_Airports.filter(row => row[0] === 'W-HEADING-LAKE');
  assert.deepEqual(rows.map(row => row[1]), ['09', '18']);
  const payload = { icao: 'W-HEADING-LAKE', rwyIdent: '18', registrationOperation: registration, survey: {} };
  assert.equal(run(f.operation('submitRunwaySurvey', payload)).status, 'persisted');
  const forged = structuredClone(rows[0]);
  forged[1] = '36';
  f.tables.DB_Airports.push(forged);
  assert.equal(run(f.operation('submitRunwaySurvey', { ...payload, rwyIdent: '36' })).status, 'conflict');
});

test('survey requests reject oversized data and an unprovisioned provenance column', () => {
  const f = fixture();
  const run = op => f.context._toolSyncOperation_(f.ss, f.actor, op, false);
  const payload = { icao: 'SBXX', rwyIdent: '09', survey: { notes: 'x'.repeat(49001) } };
  assert.equal(run(f.operation('submitRunwaySurvey', payload)).status, 'rejected');
  assert.equal(f.tables.RUNWAY_WALKTHROUGH_LOG.length, 1);
  f.tables.DB_Airports.forEach(row => row.pop());
  const registration = f.operation('addWaterRunwayToDatabase', {
    waterName: 'Lake', elevationFt: 1, midpointLat: -3, midpointLon: -60, runwayDesignators: '09'
  });
  assert.equal(run(registration).status, 'rejected');
  assert.equal(f.tables.OFFLINE_SYNC_REVIEW.length, 1);
});

test('passenger registration is atomic, retry-safe and rejects duplicate identification', () => {
  const f = fixture();
  const person = { name: 'Maria', id_type: 'CPF', id_num: '123.456', dob: '1990-01-02',
    weight: '67.5', gender: 'F', phone: '123' };
  const op = f.operation('savePassengerToDB', person);
  const dispatch = structuredClone(f.tables.DB_Dispatch);
  f.lose();
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'retry');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'persisted');
  assert.equal(f.tables.DB_Passengers.length, 2);
  assert.equal(f.requests().find(request => request.appendCells?.sheetId === 4).appendCells.fields,
    'userEnteredValue,userEnteredFormat');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor,
    { ...op, args: [{ ...person, weight: 70 }] }, false).status, 'conflict');
  assert.equal(f.context._toolSyncOperation_(f.ss, { email: 'other@example.test' }, op, false).status, 'rejected');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, f.operation(op.method, person), false).status, 'rejected');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor,
    f.operation(op.method, { ...person, id_num: '999', weight: '' }), false).status, 'rejected');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor,
    f.operation(op.method, { ...person, id_num: '999' }), false).status, 'persisted');
  assert.equal(f.tables.DB_Passengers.length, 3);
  assert.deepEqual(f.tables.DB_Dispatch, dispatch);
});

test('tool receipt and row commit atomically; lost response and identical retry do not duplicate', () => {
  const f = fixture();
  const op = f.operation('addWaypointToDatabase', { wp_id: 'NEW', latitude: -3.5, longitude: -60.25, type: 'FIX' });
  f.lose();
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'retry');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'persisted');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, true).status, 'persisted');
  assert.equal(f.tables.DB_Waypoints.length, 3);
  assert.equal(f.tables.OFFLINE_SYNC_REVIEW.length, 2);
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, { ...op, args: [{ ...op.args[0], latitude: -4 }] }, false).status, 'conflict');
  assert.equal(f.context._toolSyncOperation_(f.ss, { email: 'other@example.test' }, op, false).status, 'rejected');
  f.props.ENABLE_OFFLINE_TOOL_SYNC = '0';
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, f.operation(op.method, op.args[0]), false).status, 'rejected');
});

test('water runways retain existing rows, create requested directions only, and reject code collisions', () => {
  const f = fixture();
  const data = { waterName: 'São José', elevationFt: 0, midpointLat: -3.5, midpointLon: -60.25,
    runwayDesignators: '09,18L,36', runwayLengthM: 1200, runwayWidthM: 30 };
  const op = f.operation('addWaterRunwayToDatabase', data);
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'persisted');
  assert.deepEqual(f.tables.DB_Airports.slice(2).map(row => [row[0], row[1]]),
    [['W-SAO-JOSE', '09'], ['W-SAO-JOSE', '18L'], ['W-SAO-JOSE', '36']]);
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor, op, false).status, 'persisted');
  assert.equal(f.context._toolSyncOperation_(f.ss, f.actor,
    f.operation(op.method, { ...data, midpointLat: -4 }), false).status, 'rejected');
  assert.deepEqual(f.tables.DB_Airports[1], ['SBXX', '09', 'EXISTING', -3, -60, 100, 'WATER', 'WATER', 90, '']);
  assert.equal(f.tables.DB_Airports.length, 5);
});

test('online tools preserve legacy ICAO runway pairs and duplicate waypoint protection', () => {
  const f = fixture();
  const water = { icao: 'SBNEW', waterName: 'Araca', elevationFt: 10, midpointLat: -2, midpointLon: -61,
    runwayPair: '01/19' };
  assert.equal(f.context.addWaterRunwayToDatabase(water).success, true);
  assert.deepEqual(f.tables.DB_Airports.slice(2).map(row => [row[0], row[1], row[2]]),
    [['SBNEW', '01', 'W-ARACA'], ['SBNEW', '19', 'W-ARACA']]);
  assert.equal(f.context.addWaterRunwayToDatabase(water).success, true);
  assert.equal(f.tables.DB_Airports.length, 4);
  assert.equal(f.context.addWaterRunwayToDatabase({ ...water, midpointLat: -5 }).success, false);
  assert.equal(f.tables.DB_Airports.length, 4);
  assert.throws(() => f.context.addWaypointToDatabase({ wp_id: 'exist', latitude: -3, longitude: -60, type: 'FIX' }), /already exists/);
  assert.throws(() => f.context.addWaypointToDatabase({ wp_id: 'NEW', latitude: '3junk', longitude: -60, type: 'FIX' }), /LATITUDE/);
  f.context._airportBuildMtowMap_ = () => ({});
  vm.runInContext(extract('Backend_Utils.js', '_airportMapRow_'), f.context);
  const mapped = f.context._airportMapRow_(f.tables.DB_Airports[0], f.tables.DB_Airports[1]);
  assert.equal(mapped.icao, 'SBXX'); assert.equal(mapped.runwayIdent, '09');
  assert.equal(mapped.runwayInfrastructureType, 'WATER');
});
