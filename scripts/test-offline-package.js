const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const backendFiles = ['AppUtils.js', 'Backend_Utils.js', 'Backend_Maintenance.js', 'Backend_Dropdowns.js',
  'Backend_Pilot.js', 'Backend_Dispatch.js', 'Backend_Flight.js', 'Backend_Other.js', 'Backend_OfflinePackage.js'];

function fixture(count = 2) {
  const tables = {};
  function table(name, headers, records = []) {
    tables[name] = [headers, ...records.map(record => headers.map(header => record[header] ?? ''))];
  }
  const dispatchHeaders = ['FLIGHT_ID', 'MISSION_ID', 'DATE', 'AIRCRAFT', 'PILOT', 'COPILOT', 'ROUTE',
    'FLIGHT_TIME', 'TYPE', 'RAW_DATA', 'NOTES', 'STATUS'];
  const missions = [];
  for (let i = 1; i <= count; i++) {
    const id = 'ADS26-' + String(i).padStart(3, '0');
    for (let leg = 1; leg <= 2; leg++) {
      missions.push({
        FLIGHT_ID: id + '-0' + leg, MISSION_ID: id, DATE: '2026-11-06',
        AIRCRAFT: i % 2 ? 'PT-ONE' : 'PT-TWO', PILOT: 'Test Pilot', COPILOT: '', ROUTE: 'SBGR - FIX - SBRJ',
        FLIGHT_TIME: 1, TYPE: 'MISSION', STATUS: 'APPROVED',
        RAW_DATA: JSON.stringify({ pax: [{ name: 'Passenger', weight: 70, cargo: 5 }] })
      });
    }
  }
  table('DB_Dispatch', dispatchHeaders, missions);
  table('DB_Pilots', ['NAME', 'EMAIL', 'STAFF_ID', 'ACTIVE', 'PRIMARY_ROLE', 'WEIGHT_KGS',
    'MEDICAL_EXPIRY', 'MNTE_VALIDITY', 'MNAF_VALIDITY'], [{
    NAME: 'Test Pilot', EMAIL: 'pilot@example.org', STAFF_ID: 'P1', ACTIVE: 'Y', PRIMARY_ROLE: 'PILOT',
    WEIGHT_KGS: 80, MEDICAL_EXPIRY: '2027-01-01', MNTE_VALIDITY: '2027-01-01', MNAF_VALIDITY: '2027-01-01'
  }]);
  const aircraftHeaders = ['REGISTRATION', 'AIRCRAFT_TYPE', 'EMPTY_WEIGHT', 'EMPTY_ARM', 'MTOW', 'CURRENT_TACH',
    'MAX_FUEL', 'NUM_TANKS', 'TANK_NAMES', 'PILOT_SEAT_KGS', 'MID_SEAT_KGS', 'AFT_SEAT_KGS', 'TECH_STATUS',
    'CRUISE_KTS', 'BURN_LPH', 'MAIN_CAPACITY_L', 'TIP_CAPACITY_L', 'TRANSFER_RATE_LPM',
    'NEXT_DUE_TACH', 'HOURS_TO_INSPECTION', 'LICENSE_REQUIRED'];
  table('DB_Aircraft', aircraftHeaders, ['PT-ONE', 'PT-TWO'].map((reg, index) => ({
    REGISTRATION: reg, AIRCRAFT_TYPE: index ? 'C206' : 'C172', EMPTY_WEIGHT: 900, EMPTY_ARM: 40,
    MTOW: 1600, CURRENT_TACH: 100, MAX_FUEL: 200, NUM_TANKS: 2, TANK_NAMES: 'LM,RM',
    PILOT_SEAT_KGS: 10, MID_SEAT_KGS: 10, AFT_SEAT_KGS: 10, TECH_STATUS: 'SERVICEABLE',
    CRUISE_KTS: 120, BURN_LPH: 40, MAIN_CAPACITY_L: 100, TIP_CAPACITY_L: 0,
    TRANSFER_RATE_LPM: 0, NEXT_DUE_TACH: 200, HOURS_TO_INSPECTION: 100, LICENSE_REQUIRED: 'MNTE'
  })));
  table('REF_Airframes', ['AIRCRAFT_TYPE', 'STATION_NAME', 'ARM', 'MAX_WEIGHT_LBS'],
    ['C172', 'C206'].flatMap(type => ['PILOT', 'MID', 'AFT', 'CARGO', 'FUEL'].map(name => ({
      AIRCRAFT_TYPE: type, STATION_NAME: name, ARM: 42, MAX_WEIGHT_LBS: 300
    }))));
  table('REF_Envelopes', ['AIRCRAFT_TYPE', 'POINT_SEQUENCE', 'CG_ARM_X', 'WEIGHT_Y'],
    ['C172', 'C206'].flatMap(type => [[35, 1000], [45, 1000], [45, 1600], [35, 1600]].map((point, index) => ({
      AIRCRAFT_TYPE: type, POINT_SEQUENCE: index, CG_ARM_X: point[0], WEIGHT_Y: point[1]
    }))));
  table('DB_Airports', ['ICAO', 'NOME', 'LATITUDE', 'LONGITUDE', 'RWY_IDENT', 'LENGTH_OFFICIAL',
    'WIDTH_OFFICIAL', 'SURFACE_ACTUAL', 'ELEVATION', 'RUNWAY_HEADING'],
  ['SBGR', 'SBRJ'].map(icao => ({
    ICAO: icao, NOME: icao, LATITUDE: -23, LONGITUDE: -46, RWY_IDENT: '09',
    LENGTH_OFFICIAL: 2000, WIDTH_OFFICIAL: 30, SURFACE_ACTUAL: 'Paved', ELEVATION: 100, RUNWAY_HEADING: 90
  })));
  table('DB_Routes', ['ORIGIN', 'DESTINATION', 'WAYPOINT_LIST'], [{ ORIGIN: 'SBGR', DESTINATION: 'SBRJ', WAYPOINT_LIST: 'FIX' }]);
  table('DB_Waypoints', ['WP_ID', 'LATITUDE', 'LONGITUDE', 'TYPE'], [{ WP_ID: 'FIX', LATITUDE: -23.5, LONGITUDE: -45.5, TYPE: 'FIX' }]);
  table('DB_Passengers', ['PASSENGER_NAME', 'WEIGHT_KG'], [{ PASSENGER_NAME: 'Passenger', WEIGHT_KG: 70 }]);
  table('DB_Checks', ['PILOT_NAME', 'AUTH_DESTINATIONS'], [{ PILOT_NAME: 'Test Pilot', AUTH_DESTINATIONS: 'SBGR,SBRJ' }]);
  table('DB_Pilot_Authorizations', ['PILOT_NAME', 'AIRCRAFT_TYPE', 'ROLE', 'STATUS', 'EXPIRY_DATE'], [
    { PILOT_NAME: 'Test Pilot', AIRCRAFT_TYPE: 'C172', ROLE: 'Operational', STATUS: 'ACTIVE', EXPIRY_DATE: '2027-01-01' }
  ]);
  table('DB_Funds', ['NAME', 'CURRENT_BALANCE'], [{ NAME: 'General', CURRENT_BALANCE: 0 }]);
  table('Ref_Syllabus', ['TRAINING_CODE', 'REQUIRED_HOURS', 'REQUIRED_FUEL']);
  table('DB_Fuel_Caches', ['ICAO', 'LOCATION_NAME', 'CURRENT_QTY', 'FUEL_TYPE'], [{
    ICAO: 'SBGR', LOCATION_NAME: 'Test', CURRENT_QTY: 1000, FUEL_TYPE: 'AVGAS'
  }]);
  table('DB_Fuel_Logs', ['TIMESTAMP', 'ICAO', 'AIRPORT_NAME', 'AIRCRAFT', 'PILOT', 'CHANGE_QTY', 'TYPE', 'VERIFIED', 'FLIGHT_ID']);
  table('LOG_Flights', ['Flight_ID', 'DATE', 'PILOT', 'ACFT', 'FROM', 'TO', 'DIST', 'START_TACH', 'END_TACH',
    'TOTAL_TIME', 'FUEL_START', 'FUEL_END', 'FUEL_USED', 'OIL', 'VOLTS', 'SQUAWKS', 'TO_RISK_MATRIX',
    'BRAKES_RELEASE', 'ACTUAL_LOAD_JSON', 'LANDING_RISK_MATRIX', 'NUMBER_LDGS', 'AIRBORNE', 'LANDED', 'BRAKES_APPLIED', 'ACTUAL_TO_ROLL']);
  table('SCHED_Config', ['CONFIG_KEY', 'CONFIG_VALUE', 'ACTIVE'], [{
    CONFIG_KEY: 'DUTY_LANDING_THRESHOLD_KTS', CONFIG_VALUE: '30', ACTIVE: 'Y'
  }]);
  table('DB_Maint_Assignments', ['ASSIGNMENT_ID', 'AIRCRAFT_REG', 'TASK_CODE', 'TASK_NAME', 'CATEGORY', 'REFERENCE',
    'DUE_MODE', 'INTERVAL_HOURS', 'INTERVAL_DAYS', 'INTERVAL_MONTHS', 'INTERVAL_YEARS',
    'START_TACH', 'START_DATE', 'ACTIVE', 'NOTES']);
  table('DB_Maint_Log', ['ASSIGNMENT_ID', 'COMPLETED_DATE', 'COMPLETED_TACH', 'CREATED_AT']);
  table('Aircraft_Roll_Numbers', ['AIRCRAFT_TYPE', 'WEIGHT_KG', 'TO_ROLL_M', 'LDG_ROLL_M'],
    ['C172', 'C206'].map(type => ({ AIRCRAFT_TYPE: type, WEIGHT_KG: 1400, TO_ROLL_M: 400, LDG_ROLL_M: 350 })));
  const multiplierHeaders = ['AIRCRAFT_TYPE', 'FLAP_SETTING', 'TO_MULTIPLIER', 'LDG_MULTIPLIER',
    'DA_FT', 'WIND_KTS', 'HUMIDITY', 'HUMIDITY_FACTOR', 'FLAP_FACTOR', 'SLOPE', 'SURFACE',
    'TAKEOFF_HEAD', 'TAKEOFF_TAIL', 'LANDING_HEAD', 'LANDING_TAIL',
    'TAKEOFF_UP', 'TAKEOFF_DOWN', 'LANDING_UP', 'LANDING_DOWN',
    'TAKEOFF_DRY', 'TAKEOFF_WET', 'LANDING_DRY', 'LANDING_WET'];
  table('Performance_Multipliers', multiplierHeaders, ['C172', 'C206'].map(type => ({
    ...Object.fromEntries(multiplierHeaders.map(header => [header, 1])),
    AIRCRAFT_TYPE: type, FLAP_SETTING: 0, DA_FT: 0, WIND_KTS: 0, HUMIDITY: 50, SLOPE: 0, SURFACE: 'Paved'
  })));
  return tables;
}

function harness(tables = fixture(), email = 'pilot@example.org') {
  const writes = [];
  const reads = {};
  const deny = label => (...args) => { writes.push(label); throw new Error('Forbidden side effect: ' + label); };
  const sheet = name => {
    if (!tables[name]) return null;
    return new Proxy({
      getName: () => name,
      getLastRow: () => tables[name].length,
      getLastColumn: () => tables[name][0].length,
      getDataRange: () => ({ getValues: () => {
        reads[name] = (reads[name] || 0) + 1;
        return structuredClone(tables[name]);
      } }),
      getRange: (r, c, nr = 1, nc = 1) => new Proxy({
        getValues: () => tables[name].slice(r - 1, r - 1 + nr).map(row => row.slice(c - 1, c - 1 + nc))
      }, { get: (target, key) => key in target ? target[key] : deny(name + '.' + String(key)) })
    }, { get: (target, key) => key in target ? target[key] : deny(name + '.' + String(key)) });
  };
  class Clock extends Date {
    constructor(...args) { super(...(args.length ? args : ['2026-11-06T15:00:00Z'])); }
    static now() { return new Clock().getTime(); }
  }
  const ss = new Proxy({
    getSheetByName: sheet, getSpreadsheetTimeZone: () => 'America/Sao_Paulo'
  }, { get: (target, key) => key in target ? target[key] : deny('Spreadsheet.' + String(key)) });
  const context = {
    Date: Clock, console: { log() {}, warn() {} },
    SpreadsheetApp: { getActiveSpreadsheet: () => ss },
    Session: { getActiveUser: () => ({ getEmail: () => email }), getScriptTimeZone: () => 'America/Sao_Paulo' },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      formatDate: (date, zone) => new Intl.DateTimeFormat('en-CA', {
        timeZone: zone === 'GMT' ? 'UTC' : zone, year: 'numeric', month: '2-digit', day: '2-digit'
      }).format(date),
      computeDigest: (algorithm, text) => [...crypto.createHash('sha256').update(text).digest()],
      base64EncodeWebSafe: bytes => Buffer.from(bytes).toString('base64url'),
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' }
    }
  };
  for (const service of ['MailApp', 'UrlFetchApp', 'DriveApp', 'CacheService', 'PropertiesService', 'CalendarApp', 'ScriptApp']) {
    context[service] = new Proxy({}, { get: (_, key) => deny(service + '.' + String(key)) });
  }
  vm.createContext(context);
  for (const file of backendFiles) vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), context, { filename: file });
  return { context, writes, reads, ss, export: days => context.exportOfflineMissionPackage(days) };
}

test('Execution API downloads the same package through explicit spreadsheet readers without active-container access or writes', () => {
  const tables = fixture();
  const logHeaders = tables.LOG_Flights[0];
  for (const [index, header] of [[3, 'AIRCRAFT'], [6, 'DISTANCE_NM'], [13, 'OIL_ADDED'],
    [14, 'BATTERY_VOLTS'], [20, 'NUMBER_LDGS']]) logHeaders[index] = header;
  logHeaders.push('NUMBER_TOUCH_AND_GOS');
  tables.DB_Airports[1][1] = 'São Paulo — aeroporto';
  const assignment = { ASSIGNMENT_ID: 'inspection-api', AIRCRAFT_REG: 'PT-ONE', TASK_CODE: '100H',
    TASK_NAME: 'Inspection', CATEGORY: 'Inspection', REFERENCE: 'Manual', DUE_MODE: 'HORAS',
    INTERVAL_HOURS: 100, START_TACH: 100, START_DATE: '2026-10-01', ACTIVE: 'Y' };
  tables.DB_Maint_Assignments.push(tables.DB_Maint_Assignments[0].map(header => assignment[header] ?? ''));
  tables.DB_Maint_Log.push(['inspection-api', '2026-10-20', 120, '2026-10-20']);
  const h = harness(tables);
  const expected = JSON.parse(JSON.stringify(h.export(7)));
  const activeReads = [];
  h.context.SpreadsheetApp.getActiveSpreadsheet = () => {
    const error = Error('Execution API has no active spreadsheet');
    activeReads.push(error.stack);
    throw error;
  };
  const spreadsheet = { getSheetByName: name => h.ss.getSheetByName(name),
    getSpreadsheetTimeZone: () => h.ss.getSpreadsheetTimeZone(), getId: () => 'test-spreadsheet' };
  h.context.SpreadsheetApp.openById = id => { assert.equal(id, 'test-spreadsheet'); return spreadsheet; };
  let enabled = '0';
  h.context.PropertiesService = { getScriptProperties: () => ({ getProperty: key =>
    key === 'ENABLE_OFFLINE_FLIGHT_SYNC' ? enabled : key === 'OFFLINE_SYNC_DEV_SPREADSHEET_ID' ? 'test-spreadsheet' : null }) };
  h.context.Utilities.newBlob = text => ({ getBytes: () => Buffer.from(text, 'utf8') });
  for (const file of ['Backend_OfflineSync.js', 'Backend_OfflineSyncAPI.js']) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), h.context);
  }
  const transfer = h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [7]);
  assert.equal(typeof transfer.json, 'string');
  assert.equal(transfer.package, undefined);
  const actual = JSON.parse(transfer.json);
  for (const entry of actual.missions) for (const [id, leg] of Object.entries(entry.legs)) {
    assert.ok(leg.syncRevision, id);
    const actor = h.context._offlineSyncStaffContext_().actor;
    assert.equal(leg.syncRevision, h.context._offlineSyncBaseline_(spreadsheet, actor, id).revision);
  }
  assert.ok(transfer.json.includes('São Paulo'));
  assert.ok(transfer.bytes > transfer.json.length);
  assert.equal(transfer.bytes, Buffer.byteLength(transfer.json));
  assert.equal(transfer.digest, crypto.createHash('sha256').update(transfer.json).digest('hex'));
  assert.deepEqual(activeReads, []);
  assert.equal(actual.syncActorKey, transfer.actorKey);
  delete actual.syncActorKey;
  for (const entry of actual.missions) for (const leg of Object.values(entry.legs)) delete leg.syncRevision;
  delete actual.packageId; delete expected.packageId;
  assert.deepEqual(actual, expected);
  assert.deepEqual(h.writes, []);
  assert.equal(JSON.parse(h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [14]).json).window.days, 14);
  delete tables.REF_Envelopes;
  const incomplete = JSON.parse(h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [7]).json);
  assert.equal(incomplete.completeness.ready, false);
  assert.match(JSON.stringify(incomplete.completeness), /REF_Envelopes/);
  assert.throws(() => h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [8]), /7 or 14/);
  assert.throws(() => h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', []), /argument count/);
  enabled = '1';
  assert.equal(JSON.parse(h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [7]).json).window.days, 7);
  assert.deepEqual(h.writes, []);
  enabled = '0';
  h.context.Session.getActiveUser = () => ({ getEmail: () => '' });
  assert.throws(() => h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [7]), /authenticated/i);
  h.context.Session.getActiveUser = () => ({ getEmail: () => 'unlisted@example.org' });
  assert.throws(() => h.context.pwaOfflineSyncAPI('exportOfflineMissionPackage', [7]), /active|staff/i);
  assert.deepEqual(activeReads, []);
  assert.deepEqual(h.writes, []);
});

test('text humidity categories use actual factors; numeric interpolation remains supported', () => {
  const tables = fixture(1);
  const header = tables.Performance_Multipliers[0];
  const key = header.indexOf('HUMIDITY'), factor = header.indexOf('HUMIDITY_FACTOR');
  tables.Performance_Multipliers[1][key] = 'Less than 80%';
  tables.Performance_Multipliers[1][factor] = 1;
  tables.Performance_Multipliers[2][key] = 'More than 80%';
  tables.Performance_Multipliers[2][factor] = 1.1;
  const h = harness(tables);
  assert.equal(h.export(7).completeness.ready, true);
  const rows = tables.Performance_Multipliers.slice(1).map(row => Object.fromEntries(header.map((name, i) => [name, row[i]])));
  for (const [humidity, expected] of [[60, 1], [79.9, 1], [80, 1.1], [90, 1.1]]) {
    assert.equal(h.context._nearestMultiplier(rows, ['HUMIDITY'], humidity, ['HUMIDITY_FACTOR'], 1), expected);
  }
  assert.equal(h.context._nearestMultiplier([{ HUMIDITY: 0, HUMIDITY_FACTOR: 1 },
    { HUMIDITY: 100, HUMIDITY_FACTOR: 2 }], ['HUMIDITY'], 50, ['HUMIDITY_FACTOR'], 1), 1.5);
  assert.throws(() => h.context._nearestMultiplier(rows.slice(0, 1), ['HUMIDITY'], 90, ['HUMIDITY_FACTOR'], 1), /Missing humidity factor/);
  tables.Performance_Multipliers[2][factor] = '';
  assert.match(JSON.stringify(harness(tables).export(7).completeness), /HUMIDITY -> HUMIDITY_FACTOR/);
  assert.deepEqual(h.writes, []);
});

test('mission-wide approval permits future unactivated legs; departure, landing and duplicate logs are distinguished', () => {
  function withLog(fields, status = 'APPROVED') {
    const tables = fixture(1);
    for (const row of tables.DB_Dispatch.slice(1)) row[11] = status;
    const log = { FLIGHT_ID: 'ADS26-001-01', ACFT: 'PT-ONE', ACTUAL_LOAD_JSON: '{}', ...fields };
    tables.LOG_Flights.push(tables.LOG_Flights[0].map(name => log[name.toUpperCase()] ?? ''));
    return tables;
  }
  for (const [fields, dispatchStatus, expected] of [
    [{ BRAKES_RELEASE: '2026-11-06T09:00:00Z' }, 'APPROVED', 'APPROVED'],
    [{ AIRBORNE: '2026-11-06T09:05:00Z' }, 'APPROVED', 'IN-FLIGHT'],
    [{ LANDED: '2026-11-06T10:00:00Z' }, 'IN-FLIGHT', 'IN-FLIGHT'],
    [{}, 'IN-FLIGHT', 'IN-FLIGHT']
  ]) {
    const tables = withLog(fields, dispatchStatus);
    const before = JSON.stringify(tables);
    const h = harness(tables), pack = h.export(7);
    assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
    assert.equal(pack.missions[0].summary.status, expected);
    assert.equal(pack.missions[0].legs['ADS26-001-02'].flightLog, null);
    assert.equal(pack.missions[0].legs['ADS26-001-02'].authorizedFor, 'pilot@example.org');
    assert.equal(JSON.stringify(tables), before);
    assert.deepEqual(h.writes, []);
  }
  const tables = withLog({});
  tables.LOG_Flights.push([...tables.LOG_Flights[1]]);
  assert.match(JSON.stringify(harness(tables).export(7).completeness), /Duplicate flight-log baselines/);
});

test('Asfalto follows the available paved surface option without inventing dry or wet factors', () => {
  for (const option of ['Asphalt', 'Paved']) {
    const tables = fixture(1);
    tables.DB_Airports.slice(1).forEach(row => { row[7] = 'Asfalto'; });
    const column = tables.Performance_Multipliers[0].indexOf('SURFACE');
    tables.Performance_Multipliers.slice(1).forEach(row => { row[column] = option; });
    const h = harness(tables), pack = h.export(7);
    assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
    assert.equal(pack.references.performanceSetups['SBGR|C172'].surfaceTranslator.ASFALTO, option);
    const dry = tables.Performance_Multipliers[0].indexOf('TAKEOFF_DRY');
    tables.Performance_Multipliers.slice(1).forEach(row => { row[dry] = ''; });
    assert.match(JSON.stringify(harness(tables).export(7).completeness), /TAKEOFF_DRY/);
    assert.deepEqual(h.writes, []);
  }
});

test('W&B uses the aircraft burn reference and preserves the explicit legacy field', () => {
  const tables = fixture(1);
  const aircraft = tables.DB_Aircraft;
  const burnIndex = aircraft[0].indexOf('BURN_LPH');
  const h = harness(tables);
  assert.equal(h.context._initializeWBFromSpreadsheet_(h.ss, 'ADS26-001-01').airframeData.Fuel_Burn_Per_Hour, aircraft[1][burnIndex]);
  aircraft[0].push('FUEL_BURN_PER_HOUR');
  aircraft.slice(1).forEach(row => row.push(35));
  assert.equal(h.context._initializeWBFromSpreadsheet_(h.ss, 'ADS26-001-01').airframeData.Fuel_Burn_Per_Hour, 35);
  assert.deepEqual(h.writes, []);
});

test('real readers export all missions and legs beyond the dashboard limit, with shared references', () => {
  const tables = fixture(18);
  const before = JSON.stringify(tables);
  const h = harness(tables);
  const pack = h.export(14);
  assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
  assert.equal(pack.missions.length, 18);
  assert.ok(pack.missions.every(mission => Object.keys(mission.legs).length === 2));
  assert.equal(Object.keys(pack.references.aircraftRecords).length, 2);
  assert.equal(pack.references.pilotAircraftAuthorizations[0].aircraftType, 'C172');
  assert.ok(pack.references.airportRecords.length);
  assert.equal(Object.keys(pack.references.envelopes).length, 2);
  assert.equal(Object.keys(pack.references.performanceSetups).length, 4);
  assert.equal(Object.keys(pack.references.performanceReferences).length, 1);
  for (const mission of pack.missions) for (const leg of Object.values(mission.legs)) {
    assert.ok(pack.references.wbConfigurations[leg.wbConfigurationRef]);
    assert.ok(pack.references.envelopes[leg.envelopeRef]);
    assert.equal('envelopeData' in leg.wb, false);
    assert.equal(leg.flightLog, null); // No prior log row is needed before Briefing.
    assert.deepEqual(Array.from(leg.route.waypoints), ['FIX']);
  }
  assert.equal(JSON.stringify(tables), before);
  assert.deepEqual(h.writes, []);
});

test('7/14-day windows include today and exclude the exact upper bound', () => {
  const tables = fixture(4);
  for (const row of tables.DB_Dispatch.slice(1)) {
    row[2] = ['2026-11-06', '2026-11-12', '2026-11-13', '2026-11-20'][Number(row[1].slice(-3)) - 1];
  }
  const h = harness(tables);
  assert.equal(h.export(7).missions.length, 2);
  assert.equal(h.export(14).missions.length, 3);
  assert.throws(() => h.export(10), /7 or 14/);
  assert.deepEqual(h.writes, []);
});

test('a remaining leg inside the window includes the entire mission and preserves approval statuses', () => {
  const tables = fixture(1);
  tables.DB_Dispatch[1][2] = '2026-11-05';
  tables.DB_Dispatch[1][11] = 'FLOWN';
  const h = harness(tables);
  const pack = h.export(7);
  assert.equal(pack.missions.length, 1);
  assert.equal(Object.keys(pack.missions[0].legs).length, 2);
  assert.equal(pack.missions[0].summary.status, 'IN-FLIGHT');
  assert.equal(pack.missions[0].detail.status, 'IN-FLIGHT');
  assert.equal(pack.missions[0].legs['ADS26-001-02'].dispatchStatus, 'APPROVED');
  assert.equal(pack.completeness.ready, false); // Completed leg is missing its log baseline.
  assert.match(pack.completeness.missionResults[0].missing.join(';'), /flight-log baseline/);
  assert.deepEqual(h.writes, []);
});

test('approval and active identity are required; exported legs explicitly identify pilot authorization', () => {
  const tables = fixture(5);
  for (const row of tables.DB_Dispatch.slice(1)) {
    if (row[1].endsWith('002')) row[11] = 'PENDING';
    if (row[1].endsWith('003')) row[4] = 'Other Pilot';
    if (row[1].endsWith('004') && row[0].endsWith('02')) row[11] = 'CANCELLED';
    if (row[1].endsWith('005')) row[11] = 'FLOWN';
  }
  const pack = harness(tables).export(7);
  assert.equal(pack.missions.length, 2);
  assert.equal(pack.missions.find(entry => entry.id === 'ADS26-001').legs['ADS26-001-01'].authorizedFor, 'pilot@example.org');
  assert.equal(pack.missions.find(entry => entry.id === 'ADS26-003').legs['ADS26-003-01'].authorizedFor, '');
  assert.throws(() => harness(tables, '').export(7), /authenticated/);
  assert.throws(() => harness(tables, 'unknown@example.org').export(7), /active staff/);
  tables.DB_Pilots[1][3] = 'N';
  assert.throws(() => harness(tables).export(7), /active staff/);
});

test('existing supervisor role permits other assignments without changing approval', () => {
  const tables = fixture(2);
  tables.DB_Pilots[1][4] = 'SUPERVISOR';
  tables.DB_Dispatch[3][4] = 'Other Pilot';
  tables.DB_Dispatch[4][4] = 'Other Pilot';
  const pack = harness(tables).export(7);
  assert.equal(pack.missions.length, 2);
  assert.equal(pack.missions[1].detail.pilot, 'Other Pilot');
});

test('one missing aircraft reference blocks only its mission and whole-package readiness', () => {
  const tables = fixture();
  tables.REF_Envelopes = tables.REF_Envelopes.filter((row, i) => !i || row[0] !== 'C206');
  const h = harness(tables);
  const pack = h.export(7);
  assert.equal(pack.completeness.ready, false);
  assert.equal(pack.completeness.missionResults[0].ready, true);
  assert.equal(pack.completeness.missionResults[1].ready, false);
  assert.match(pack.completeness.missionResults[1].missing.join(';'), /envelope/);
  assert.deepEqual(h.writes, []);
});

test('missing maintenance sheets/columns are reported without repair or hidden writes', () => {
  for (const damage of [
    tables => { delete tables.DB_Maint_Log; },
    tables => { tables.DB_Maint_Assignments[0][1] = 'WRONG_COLUMN'; }
  ]) {
    const tables = fixture();
    damage(tables);
    const h = harness(tables);
    const pack = h.export(7);
    assert.equal(pack.completeness.ready, false);
    assert.ok(pack.completeness.missionResults.every(result => !result.ready));
    assert.match(JSON.stringify(pack.completeness), /DB_Maint/);
    assert.deepEqual(h.writes, []);
  }
});

test('normal startup and maintenance callers still initialize schemas', () => {
  const h = harness();
  vm.runInContext('var schemaCalls = 0; _mxEnsureFrameworkSheets_ = function() { schemaCalls++; };', h.context);
  assert.equal(h.context.getMaintenanceScheduleData({}).success, true);
  assert.equal(h.context.getDispatchMaintenanceStatus({}).success, true);
  assert.ok(h.context.getDropdownData().aircraft.length);
  assert.ok(h.context.getPilotStartupData().aircraft.length);
  assert.equal(h.context.schemaCalls, 4);
  assert.ok(h.context._getPilotStartupDataReadOnly_().aircraft.length);
  assert.equal(h.context.schemaCalls, 4);
  assert.deepEqual(h.writes, []);
});

test('maintenance assignments, history and forecasts are read without schema initialization', () => {
  const tables = fixture(1);
  const record = {
    ASSIGNMENT_ID: 'inspection-1', AIRCRAFT_REG: 'PT-ONE', TASK_CODE: '100H', TASK_NAME: 'Inspection',
    CATEGORY: 'Inspection', REFERENCE: 'Manual', DUE_MODE: 'HORAS', INTERVAL_HOURS: 100,
    START_TACH: 100, START_DATE: '2026-10-01', ACTIVE: 'Y'
  };
  tables.DB_Maint_Assignments.push(tables.DB_Maint_Assignments[0].map(header => record[header] ?? ''));
  tables.DB_Maint_Log.push(['inspection-1', '2026-10-20', 120, '2026-10-20']);
  const h = harness(tables);
  const pack = h.export(7);
  assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
  assert.ok(h.reads.DB_Maint_Log >= 2);
  assert.deepEqual(h.writes, []);
});

test('missing runway, performance type, waypoint, malformed Dispatch and duplicate legs fail completeness', () => {
  const damages = [
    tables => { tables.DB_Airports = tables.DB_Airports.filter((row, i) => !i || row[0] !== 'SBRJ'); },
    tables => { tables.Aircraft_Roll_Numbers = tables.Aircraft_Roll_Numbers.filter((row, i) => !i || row[0] !== 'C172'); },
    tables => { tables.DB_Waypoints = [tables.DB_Waypoints[0]]; },
    tables => { tables.REF_Envelopes[1][2] = 'invalid'; },
    tables => { tables.REF_Airframes = tables.REF_Airframes.filter((row, i) => !i || row[1] !== 'MID'); },
    tables => { tables.DB_Dispatch[1][9] = '{broken'; },
    tables => { tables.DB_Dispatch[2][0] = tables.DB_Dispatch[1][0]; }
  ];
  for (const damage of damages) {
    const tables = fixture(1);
    damage(tables);
    const h = harness(tables);
    const pack = h.export(7);
    assert.equal(pack.completeness.ready, false);
    assert.equal(pack.completeness.missionResults[0].ready, false);
    assert.ok(pack.completeness.missionResults[0].missing.length);
    assert.deepEqual(h.writes, []);
  }
});

test('ANAC runway surfaces use the existing performance translator without masking missing factors', () => {
  for (const surface of ['ASFALTO', 'CONCRETO', 'GRAMA', 'TERRA']) {
    const tables = fixture(1);
    for (const row of tables.DB_Airports.slice(1)) row[7] = surface;
    const translated = { ASFALTO: 'Paved', CONCRETO: 'Paved', GRAMA: 'Grass to 6"', TERRA: 'Rough' }[surface];
    for (const row of tables.Performance_Multipliers.slice(1)) row[10] = translated;
    const h = harness(tables);
    const pack = h.export(7);
    assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
    assert.equal(pack.references.performanceSetups['SBGR|C172'].runways[0].surface, surface);
    assert.deepEqual(h.writes, []);
    for (const row of tables.Performance_Multipliers.slice(1)) row[19] = '';
    assert.equal(h.export(7).completeness.ready, false);
  }
});

test('reordered positional flight-log and fuel-log columns are incomplete rather than misread', () => {
  for (const [sheet, header] of [
    ['DB_Fuel_Logs', 'FLIGHT_ID'], ['DB_Fuel_Logs', 'CHANGE_QTY'],
    ['LOG_Flights', 'Flight_ID'], ['LOG_Flights', 'LANDED'], ['LOG_Flights', 'BRAKES_APPLIED']
  ]) {
    const tables = fixture(1);
    const headers = tables[sheet][0];
    const index = headers.indexOf(header);
    [headers[index], headers[1]] = [headers[1], headers[index]];
    const h = harness(tables);
    const pack = h.export(7);
    assert.equal(pack.completeness.ready, false);
    assert.match(pack.completeness.errors.join(';'), /unexpected column position/);
    assert.ok(pack.completeness.missionResults.every(result => !result.ready));
    assert.deepEqual(h.writes, []);
  }
});

test('flight-log baselines and Date values are exported as JSON-safe data', () => {
  const tables = fixture(1);
  const header = tables.LOG_Flights[0];
  const log = header.map(() => '');
  log[0] = 'ADS26-001-01';
  log[17] = new Date('2026-11-06T14:00:00Z');
  log[18] = '{"tanks":{"LM":50,"RM":50}}';
  tables.LOG_Flights.push(log);
  const h = harness(tables);
  const pack = h.export(7);
  assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
  assert.equal(pack.missions[0].legs['ADS26-001-01'].flightLog.brakesRelease, '2026-11-06T14:00:00.000Z');
  assert.equal(JSON.parse(JSON.stringify(pack)).missions.length, 1);
  assert.deepEqual(h.writes, []);
});

test('empty authorized collection remains ready when references are complete', () => {
  const h = harness(fixture(0));
  const pack = h.export(7);
  assert.equal(pack.completeness.ready, true, JSON.stringify(pack.completeness));
  assert.equal(pack.completeness.referenceReady, true);
  assert.equal(pack.missions.length, 0);
  assert.deepEqual(Object.keys(pack.references.envelopes).sort(), ['C172', 'C206']);
  assert.deepEqual(h.writes, []);
});

test('zero-mission package includes all passenger fields without inventing weights', () => {
  const tables = fixture(0);
  tables.DB_Passengers = [
    ['PASSENGER_NAME', 'ID_TYPE', 'ID_NUMBER_CPF_PASSPORT', 'DOB', 'WEIGHT_KG', 'PHONE'],
    ['Maria', 'CPF', '123456', '1990-01-02', 67, '123'],
    ['Maria', 'CPF', '987654', '1991-02-03', '', '456']
  ];
  const pack = harness(tables).export(7);
  assert.equal(pack.completeness.referenceReady, true);
  assert.equal(pack.missions.length, 0);
  assert.equal(pack.references.passengerRecords.length, 2);
  assert.equal(pack.references.passengerRecords[1].ID_NUMBER_CPF_PASSPORT, '987654');
  assert.equal(pack.references.startup.passengers[0].weight, 67);
  assert.equal(pack.references.startup.passengers[1].weight, null);
  assert.equal(pack.references.startup.passengers[1].phone, '456');
});

test('zero-mission packages with damaged independent references are not ready', () => {
  for (const damage of [
    tables => { tables.REF_Airframes.length = 1; },
    tables => { tables.DB_Aircraft[1][tables.DB_Aircraft[0].indexOf('CURRENT_TACH')] = ''; },
    tables => { tables.DB_Airports.slice(1).forEach(row => { row[tables.DB_Airports[0].indexOf('RWY_IDENT')] = ''; }); },
    tables => { tables.Performance_Multipliers.slice(1).forEach(row => { row[tables.Performance_Multipliers[0].indexOf('HUMIDITY_FACTOR')] = ''; }); }
  ]) {
    const tables = fixture(0);
    damage(tables);
    const h = harness(tables);
    const pack = h.export(7);
    assert.equal(pack.completeness.referenceReady, false, JSON.stringify(pack.completeness));
    assert.equal(pack.completeness.ready, false);
    assert.deepEqual(h.writes, []);
  }
});

test('reference aircraft and crew are not filtered by scheduled missions', () => {
  const tables = fixture(0);
  const headers = tables.DB_Pilots[0];
  const instructor = { NAME: 'Test Instructor', EMAIL: 'instructor@example.org', STAFF_ID: 'P2',
    ACTIVE: 'Y', PRIMARY_ROLE: 'PILOT', WEIGHT_KGS: 72, MEDICAL_EXPIRY: '2027-01-01' };
  tables.DB_Pilots.push(headers.map(header => instructor[header] ?? ''));
  const h = harness(tables);
  const pack = h.export(7);
  assert.deepEqual(Array.from(pack.references.startup.aircraft, aircraft => aircraft.reg).sort(), ['PT-ONE', 'PT-TWO']);
  assert.deepEqual(Array.from(pack.references.startup.pilots, pilot => pilot.name).sort(), ['Test Instructor', 'Test Pilot']);
  assert.equal(Object.keys(pack.references.aircraftRecords).length, 2);
  assert.deepEqual(h.writes, []);
});

test('completed flight logs exclude already-flown missions even when Dispatch status is stale', () => {
  const tables = fixture(1);
  for (const row of tables.DB_Dispatch.slice(1)) {
    const log = tables.LOG_Flights[0].map(() => '');
    log[0] = row[0];
    log[23] = '2026-11-06T14:00:00Z';
    tables.LOG_Flights.push(log);
  }
  const h = harness(tables);
  assert.equal(h.export(7).missions.length, 0);
  assert.deepEqual(h.writes, []);
});

test('source changes during export invalidate every mission', () => {
  const tables = fixture();
  const h = harness(tables);
  h.context.mutateSource = () => { tables.DB_Aircraft[1][4] += 10; };
  vm.runInContext(`
    var originalStartupReader = _getPilotStartupDataReadOnly_;
    _getPilotStartupDataReadOnly_ = function() {
      var result = originalStartupReader();
      mutateSource();
      return result;
    };
  `, h.context);
  const pack = h.export(7);
  assert.equal(pack.completeness.ready, false);
  assert.match(pack.completeness.errors.join(';'), /Source changed during export: DB_Aircraft/);
  assert.equal(pack.dispatchInventoryAuthoritative, false);
  assert.ok(pack.completeness.missionResults.every(result => !result.ready));
  assert.deepEqual(h.writes, []);
});

test('invalid coordinates, pilot source weight and empty multiplier values cannot claim readiness', () => {
  for (const damage of [
    tables => { tables.DB_Airports[1][2] = 'not coordinates'; },
    tables => { tables.DB_Pilots[1][5] = ''; },
    tables => { tables.Performance_Multipliers.slice(1).forEach(row => { row[2] = ''; }); },
    tables => { tables.Performance_Multipliers[0][7] = 'MISSING_HUMIDITY_FACTOR'; },
    tables => { for (const row of tables.Performance_Multipliers.slice(1)) row[19] = ''; }
  ]) {
    const tables = fixture(1);
    damage(tables);
    const h = harness(tables);
    assert.equal(h.export(7).completeness.ready, false);
    assert.deepEqual(h.writes, []);
  }
});

test('download interface exposes JSON only after response and distinguishes incomplete packages', async () => {
  const tools = fs.readFileSync(path.join(root, 'View_Tools.html'), 'utf8');
  const script = tools.slice(tools.indexOf("  var _toolsOfflineDownloadUrl = ''"), tools.indexOf('  var _toolsWpPreviewMap ='));
  for (const ready of [true, false]) {
    const elements = Object.fromEntries(['prepare', 'status', 'report', 'download', 'days'].map(id => [
      'tools-offline-' + id, {
        disabled: false, value: '14', style: {}, textContent: '', children: [],
        removeAttribute(name) { delete this[name]; }, appendChild(child) { this.children.push(child); }
      }
    ]));
    let response;
    let failure;
    let receivedDays;
    let blob;
    const runner = {
      withSuccessHandler(fn) { response = fn; return this; },
      withFailureHandler(fn) { failure = fn; return this; },
      exportOfflineMissionPackage(days) { receivedDays = days; }
    };
    const context = {
      document: { getElementById: id => elements[id], createElement: () => ({ textContent: '' }) },
      google: { script: { run: runner } }, Blob,
      URL: { createObjectURL(value) { blob = value; return 'blob:package'; }, revokeObjectURL() {} }
    };
    context.window = context;
    vm.createContext(context);
    vm.runInContext(script, context);
    context.toolsPrepareOfflineDownload();
    assert.equal(receivedDays, 14);
    assert.equal(elements['tools-offline-download'].style.display, 'none');
    response({
      kind: 'flightapp.offline-package', packageId: 'test',
      window: { fromDate: '2026-11-06', days: 14 },
      completeness: { ready, eligibleCount: 2, errors: [], missionResults: [
        { missionId: '<mission>', ready, missing: ['Missing envelope'] }
      ] }
    });
    assert.equal(elements['tools-offline-prepare'].disabled, false);
    assert.equal(elements['tools-offline-download'].href, 'blob:package');
    assert.equal(JSON.parse(await blob.text()).completeness.ready, ready);
    assert.match(elements['tools-offline-status'].textContent, ready ? /data complete/ : /NOT READY/);
    assert.match(elements['tools-offline-report'].children[0].textContent, /<mission>/);
    context.toolsPrepareOfflineDownload();
    failure(new Error('Authentication expired'));
    assert.match(elements['tools-offline-status'].textContent, /Authentication expired/);
    assert.equal(elements['tools-offline-download'].style.display, 'none');
    assert.equal(elements['tools-offline-prepare'].disabled, false);
  }
});

test('changed backend files and Tools script parse; production dashboard retains its limit', () => {
  for (const file of backendFiles) new vm.Script(fs.readFileSync(path.join(root, file), 'utf8'), { filename: file });
  const tools = fs.readFileSync(path.join(root, 'View_Tools.html'), 'utf8');
  for (const block of tools.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) new vm.Script(block[1], { filename: 'View_Tools.html' });
  assert.match(fs.readFileSync(path.join(root, 'Backend_Dispatch.js'), 'utf8'), /\.reverse\(\)\.slice\(0, 15\)/);
});

test('mission IDs allocate per year across Dispatch and LOG_FLIGHTS, reuse cancelled numbers and roll over', () => {
  const tables = fixture(2); // ADS26-001 and ADS26-002 scheduled
  const legacy = [...tables.DB_Dispatch[1]];
  legacy[0] = 'ADS25-090-01';
  legacy[1] = 'ADS25-090';
  tables.DB_Dispatch.push(legacy); // previous-year sequence must not leak into this year
  const h = harness(tables);
  assert.equal(h.context.getNextMissionId(), 'ADS26-003');
  // A flown leg that only exists in LOG_FLIGHTS still reserves its mission number.
  const logRow = new Array(tables.LOG_Flights[0].length).fill('');
  logRow[0] = 'ADS26-007-2';
  tables.LOG_Flights.push(logRow);
  assert.equal(h.context.getNextMissionId(), 'ADS26-008');
  tables.LOG_Flights.pop();
  // Cancelling the highest mission from both sheets frees its number for reuse.
  tables.DB_Dispatch = [tables.DB_Dispatch[0]].concat(
    tables.DB_Dispatch.slice(1).filter(row => row[1] !== 'ADS26-002'));
  assert.equal(h.context.getNextMissionId(), 'ADS26-002');
  // Year rollover restarts the sequence.
  const h27 = harness(tables);
  h27.context.Date = class extends Date {
    constructor(...args) { super(...(args.length ? args : ['2027-02-01T12:00:00Z'])); }
  };
  assert.equal(h27.context.getNextMissionId(), 'ADS27-001');
  assert.deepEqual(h.writes, []);
});

test('a colliding new mission ID is reallocated with its leg IDs; free IDs and edits are untouched', () => {
  const tables = fixture(2);
  const h = harness(tables);
  const legs = [{ flightLegId: 'ADS26-003-01' }, { flightLegId: 'ADS26-003-02' }];
  // Free ID: unchanged.
  assert.equal(h.context._reallocateNewMissionId_(h.ss, 'ADS26-003', legs), 'ADS26-003');
  assert.deepEqual(legs.map(leg => leg.flightLegId), ['ADS26-003-01', 'ADS26-003-02']);
  // A concurrent save claimed ADS26-003 first: move to the next free number.
  const taken = [...tables.DB_Dispatch[1]];
  taken[0] = 'ADS26-003-01';
  taken[1] = 'ADS26-003';
  tables.DB_Dispatch.push(taken);
  assert.equal(h.context._reallocateNewMissionId_(h.ss, 'ADS26-003', legs), 'ADS26-004');
  assert.deepEqual(legs.map(leg => leg.flightLegId), ['ADS26-004-01', 'ADS26-004-02']);
  // Existing mission IDs saved without the new-mission flag (edits) are never remapped.
  assert.match(fs.readFileSync(path.join(root, 'Backend_Dispatch.js'), 'utf8'),
    /data\.isNew === true\) missionId = _reallocateNewMissionId_/);
  assert.deepEqual(h.writes, []);
});

test('cancelling an unflown mission deletes only its preliminary flight-log rows', () => {
  const h = harness();
  // Positional LOG_FLIGHTS columns from AppUtils LOG_FLIGHT_COL.
  const COL = { FLIGHT_ID: 0, END_TACH: 8, BRAKES_RELEASE: 17, NUM_LDGS: 20, AIRBORNE: 21 };
  const row = (id, flown = {}) => {
    const values = new Array(26).fill('');
    values[COL.FLIGHT_ID] = id;
    for (const [column, value] of Object.entries(flown)) values[COL[column]] = value;
    return values;
  };
  const rows = [fixture().LOG_Flights[0].concat('NUMBER_TOUCH_AND_GOS'),
    row('ADS26-001-01'),
    row('ADS26-001-02', { BRAKES_RELEASE: '2026-11-06T10:00' }),
    row('ADS26-001-03', { AIRBORNE: '2026-11-06T10:10' }),
    row('ADS26-001-04', { END_TACH: 101.3 }),
    row('ADS26-001-05', { NUM_LDGS: 1 }),
    row('ADS26-002-01')];
  const sheet = {
    getDataRange: () => ({ getValues: () => rows.map(r => r.slice()) }),
    deleteRow: n => rows.splice(n - 1, 1)
  };
  const ss = { getSheetByName: name => name === 'LOG_Flights' ? sheet : null };
  assert.equal(h.context._cancelMissionPreliminaryLogs_(ss, 'ADS26-001'), 1);
  // Any evidence of actual flight preserves the record; other missions are untouched.
  assert.deepEqual(rows.slice(1).map(r => r[COL.FLIGHT_ID]),
    ['ADS26-001-02', 'ADS26-001-03', 'ADS26-001-04', 'ADS26-001-05', 'ADS26-002-01']);
  assert.equal(h.context._cancelMissionPreliminaryLogs_(ss, 'ADS26-002'), 1);
  assert.equal(h.context._cancelMissionPreliminaryLogs_({ getSheetByName: () => null }, 'ADS26-001'), 0);
});

test('the package lists the authoritative Dispatch inventory beyond the window and eligibility filters', () => {
  const tables = fixture(2);
  const far = [...tables.DB_Dispatch[1]];
  far[0] = 'ADS26-030-01';
  far[1] = 'ADS26-030';
  far[2] = '2026-12-25'; // outside the 7-day window
  tables.DB_Dispatch.push(far);
  const flown = [...tables.DB_Dispatch[1]];
  flown[0] = 'ADS26-010-01';
  flown[1] = 'ADS26-010';
  flown[11] = 'FLOWN';
  tables.DB_Dispatch.push(flown);
  const h = harness(tables);
  const pack = h.export(7);
  assert.deepEqual(JSON.parse(JSON.stringify(pack.dispatchMissionIds)),
    ['ADS26-001', 'ADS26-002', 'ADS26-010', 'ADS26-030']);
  const exported = pack.missions.map(entry => entry.summary.id);
  assert.ok(!exported.includes('ADS26-030'), 'window-excluded mission stays out of missions[]');
  assert.ok(!exported.includes('ADS26-010'), 'flown mission stays out of missions[]');
  assert.deepEqual(h.writes, []);
});

test('mission creation UUID is generated by save, immutable across edits, and changes on immediate ID reuse', () => {
  const h = harness(fixture(1));
  let rows = [fixture(1).DB_Dispatch[0]];
  const sheet = { getDataRange: () => ({ getValues: () => structuredClone(rows) }),
    appendRow: row => rows.push(row) };
  h.context.SpreadsheetApp.getActiveSpreadsheet = () => h.ss;
  Object.assign(h.context, {
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    getRequiredSheet_: (_, name) => name === 'DB_Dispatch' ? sheet : h.ss.getSheetByName(name),
    rewriteSheetData_: (_, values) => { rows = values; },
    validateMissionPayload_() {}, _buildMissionMxReview_: () => ({}),
    _supervisorAircraftTypeFromRegistration_: () => 'C172',
    isPilotAuthorizedForAircraftRole_: () => true, _enforceMissionCvaSchedulingPolicy_: () => ({}),
    checkFatigue: () => [], invalidateScheduledMissionsCache_() {}, _mxSyncFlightMissionCalendar_: () => ({}),
    _reallocateNewMissionId_: (_, id) => id
  });
  const payload = { isNew: true, date: '2026-11-06', acft: 'PT-ONE', pilot: 'Test Pilot',
    legs: [{ flightLegId: 'ADS26-001-01', from: 'SBGR', to: 'SBRJ', time: 1 }] };
  h.context.saveMission(structuredClone(payload));
  const original = JSON.parse(rows[1][9]).missionCreationId;
  assert.match(original, /^[0-9a-f-]{36}$/);
  h.context.saveMission({ ...structuredClone(payload), isNew: false, notes: 'An ordinary edit',
    missionCreationId: 'untrusted-client-replacement' });
  assert.equal(JSON.parse(rows[1][9]).missionCreationId, original);
  const trained = h.context._supervisorApplyTrainingToDispatchRaw_(rows[1][9], { code: 'TRAINING' });
  assert.equal(JSON.parse(trained).missionCreationId, original);
  rows[1][11] = 'IN-FLIGHT';
  assert.equal(h.context._missionCreationIdFromRows_(rows.slice(1)), original);
  rows = [rows[0]]; // cancellation, followed by immediate creation under the same mission number
  h.context.saveMission(structuredClone(payload));
  assert.notEqual(JSON.parse(rows[1][9]).missionCreationId, original);
  rows[1][9] = '{}'; // legacy mission edit must not acquire a misleading replacement UUID
  h.context.saveMission({ ...structuredClone(payload), isNew: false });
  assert.equal(JSON.parse(rows[1][9]).missionCreationId, '');
});

test('creation identities export beyond the window, survive source edits and fail closed on inconsistent legs', () => {
  const tables = fixture(2), id = crypto.randomUUID();
  tables.DB_Dispatch.slice(1).filter(row => row[1] === 'ADS26-001').forEach(row => {
    row[9] = JSON.stringify({ ...JSON.parse(row[9]), missionCreationId: id });
  });
  const h = harness(tables);
  const original = h.export(7);
  assert.equal(original.dispatchMissionIdentities['ADS26-001'], id);
  assert.equal(original.missions[0].missionCreationId, id);
  assert.equal(original.missions[0].legs['ADS26-001-01'].missionCreationId, id);
  tables.DB_Dispatch[1][10] = 'Ordinary dispatch edit';
  const edited = h.export(7);
  assert.notEqual(edited.missions[0].sourceRevision, original.missions[0].sourceRevision);
  assert.equal(edited.missions[0].missionCreationId, id);
  tables.DB_Dispatch.slice(1).filter(row => row[1] === 'ADS26-001').forEach(row => { row[2] = '2026-12-25'; });
  assert.equal(h.export(7).dispatchMissionIdentities['ADS26-001'], id);
  tables.DB_Dispatch[1][9] = JSON.stringify({ missionCreationId: crypto.randomUUID() });
  const inconsistent = h.export(7);
  assert.equal(inconsistent.completeness.ready, false);
  assert.equal(inconsistent.completeness.referenceReady, true);
  assert.match(inconsistent.completeness.errors.join(' '), /Inconsistent mission creation identity/);
  assert.deepEqual(h.writes, []);
});
