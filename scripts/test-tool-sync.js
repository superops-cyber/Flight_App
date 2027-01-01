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
    OFFLINE_SYNC_REVIEW: [['Operation_ID', 'Flight_Leg_ID', 'Actor', 'Request_Digest', 'Revision',
      'Committed_At', 'Method', 'Review_Status', 'Deferred_Effects', 'Review_Payload']]
  };
  const ids = { DB_Waypoints: 1, DB_Airports: 2, OFFLINE_SYNC_REVIEW: 3, DB_Passengers: 4, DB_Dispatch: 5 };
  const sheets = Object.fromEntries(Object.keys(tables).map(name => [name, {
    getSheetId: () => ids[name],
    getDataRange: () => ({ getValues: () => structuredClone(tables[name]) }),
    appendRow(row) { tables[name].push(Array.from(row)); }
  }]));
  const ss = { getId: () => 'fixture', getSpreadsheetTimeZone: () => 'UTC',
    getSheetByName: name => sheets[name] || null };
  const props = { ENABLE_OFFLINE_TOOL_SYNC: '1' };
  let lost = false, batchRequests = [];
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
  vm.runInContext(['getRequiredSheet_'].map(n => extract('Backend_Utils.js', n)).join('\n'), context);
  vm.runInContext(extract('Backend_Flight.js', 'addWaypointToDatabase'), context);
  vm.runInContext(extract('Backend_Dispatch.js', 'savePassengerToDB'), context);
  vm.runInContext(['_airportRegistrationRunway_', 'addWaterRunwayToDatabase'].map(n => extract('Backend_Other.js', n)).join('\n'), context);
  vm.runInContext(fs.readFileSync(path.join(root, 'Backend_OfflineSync.js'), 'utf8'), context);
  vm.runInContext(extract('Backend_OfflineSyncAPI.js', '_toolSyncEnabled_'), context);
  vm.runInContext(fs.readFileSync(path.join(root, 'Backend_ToolSync.js'), 'utf8'), context);
  const actor = { email: 'pilot@example.test' };
  const operation = (method, payload, id = crypto.randomUUID()) => ({
    id: 'tool_' + id, method, args: [payload], flightLegId: '', actorKey: context._offlineSyncDigest_(['fixture', actor.email]),
    queuedAt: '2026-12-31T12:00:00.000Z'
  });

  return { tables, ss, actor, context, props, operation, lose: () => { lost = true; },
    requests: () => batchRequests };
}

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
