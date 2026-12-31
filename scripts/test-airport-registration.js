const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'Backend_Other.js'), 'utf8');
const start = source.indexOf('function _airportRegistrationRunway_(');
const end = source.indexOf('function addToolsSheetRecord(', start);
const context = { _toolsNormHeader_: value => String(value || '').trim().toUpperCase().replace(/[^A-Z0-9]+/g, '_') };
vm.createContext(context);
vm.runInContext(source.slice(start, end), context);
const headers = ['ICAO', 'NOME', 'LATITUDE', 'LONGITUDE', 'RWY_IDENT', 'LENGTH_OFFICIAL',
  'WIDTH_OFFICIAL', 'SURFACE', 'ELEVATION', 'RUNWAY_HEADING', 'INFRASTRUCTURE', 'KNOWN_FEATURES', 'SURFACE_ACTUAL'];
const payload = { code: 'SBXX', name: 'Local', latitude: -3.1, longitude: -60.2, elevation: 120,
  infrastructure: 'LAND', runways: [{ designations: '9, 27', surface: 'Asphalt', length: 900, width: 25 },
    { designations: '09L,27R', surface: 'Short Grass', length: 700, width: 20 }] };

test('runway directions normalize, retain zeros, and reject invalid designations', () => {
  for (const [input, expected] of [['9', '09'], ['27', '27'], ['09l', '09L'], ['36', '36']]) {
    assert.equal(context._airportRegistrationRunway_(input), expected);
  }
  for (const input of ['0', '37', '009', '09X', '09/27', '']) {
    assert.throws(() => context._airportRegistrationRunway_(input), /inválida/);
  }
});

test('multiple runway groups generate independent rows without operational approval data', () => {
  const result = context._airportRegistrationRows_(headers, [headers], payload);
  assert.deepEqual(Array.from(result.rows, row => row[4]), ['09', '27', '09L', '27R']);
  assert.deepEqual(Array.from(result.rows, row => row[7]), ['Asphalt', 'Asphalt', 'Short Grass', 'Short Grass']);
  assert.deepEqual(Array.from(result.rows, row => row[5]), [900, 900, 700, 700]);
  assert.ok(result.rows.every(row => row[11] === ''));
  assert.ok(result.rows.every(row => row[12] === ''));
});

test('duplicate directions in existing or new rows are rejected after normalization', () => {
  const existing = headers.map(() => '');
  existing[0] = 'sbxx'; existing[4] = '9';
  assert.throws(() => context._airportRegistrationRows_(headers, [headers, existing], payload), /já cadastrada/);
  const duplicate = { ...payload, runways: [{ ...payload.runways[0], designations: '9,09' }] };
  assert.throws(() => context._airportRegistrationRows_(headers, [headers], duplicate), /repetida/);
});

test('land categories are exact; water follows WATER; invalid coordinates and schema fail closed', () => {
  for (const surface of ['Cascalho', 'Asfalto', 'Gravel', 'UNCLASSIFIED', '']) {
    assert.throws(() => context._airportRegistrationRows_(headers, [headers], {
      ...payload, runways: [{ ...payload.runways[0], surface }]
    }), /superfície/);
  }
  const water = context._airportRegistrationRows_(headers, [headers], {
    ...payload, infrastructure: 'WATER', runways: [{ ...payload.runways[0], surface: '' }]
  });
  assert.ok(water.rows.every(row => row[7] === 'WATER' && row[10] === 'WATER' && JSON.parse(row[11]).waterRunway));
  assert.throws(() => context._airportRegistrationRows_(headers, [headers], { ...payload, latitude: 91 }), /Latitude/);
  assert.throws(() => context._airportRegistrationRows_(headers.filter(h => h !== 'INFRASTRUCTURE'), [headers], payload),
    /coluna obrigatória/);
});

test('all eight exact categories are accepted, and actual surface is never filled', () => {
  for (const surface of ['Asphalt', 'Firm Turf', 'Short Grass', 'Grass to 6"', 'Long Grass', 'Rough', 'Mud', 'Sand']) {
    const result = context._airportRegistrationRows_(headers, [headers], {
      ...payload, runways: [{ ...payload.runways[0], surface }]
    });
    assert.ok(result.rows.every(row => row[7] === surface && row[12] === ''));
  }
  assert.throws(() => context._airportRegistrationRows_(headers.filter(h => h !== 'SURFACE'), [headers], payload), /coluna obrigatória/);
  assert.throws(() => context._airportRegistrationRows_(headers, [headers], { ...payload, elevation: '  ' }), /Elevação/);
});

test('supervisor snapshot reads the official surface separately from actual surface', () => {
  const utils = fs.readFileSync(path.join(__dirname, '..', 'Backend_Utils.js'), 'utf8');
  const start = utils.indexOf('function _runwayDbFindCols_(');
  const end = utils.indexOf('function _findAirportPhotoFolder_(', start);
  vm.runInContext(utils.slice(start, end), context);
  const cols = context._runwayDbFindCols_(headers);
  const row = context._airportRegistrationRows_(headers, [headers], payload).rows[0];
  row[12] = 'Rough';
  assert.equal(context._dbAirportOfficialSnapshot_(row, cols).surface, 'Asphalt');
  row[7] = '';
  assert.equal(context._dbAirportOfficialSnapshot_(row, cols).surface, 'Rough');
});

test('backend surface lookup rejects unknown or missing factors instead of using one', () => {
  const utils = fs.readFileSync(path.join(__dirname, '..', 'Backend_Utils.js'), 'utf8');
  const calc = vm.createContext({});
  vm.runInContext(utils.slice(utils.indexOf('function _perfNorm('), utils.indexOf('function _perfTable(')), calc);
  vm.runInContext(utils.slice(utils.indexOf('function _surfaceMultiplier('), utils.indexOf('function _perfAircraftTypeKey_(')), calc);
  const rows = [{ SURFACE: 'Asphalt', TAKEOFF_DRY: 1.2 }];
  assert.ok(Number.isNaN(calc._surfaceMultiplier(rows, 'Mars Dust', ['TAKEOFF_DRY'], 1)));
  assert.ok(Number.isNaN(calc._surfaceMultiplier(rows, 'Asphalt', ['TAKEOFF_WET'], 1)));
  assert.equal(calc._surfaceMultiplier(rows, 'Asphalt', ['TAKEOFF_DRY'], 1), 1.2);
});

const frontend = fs.readFileSync(path.join(__dirname, '..', 'View_Tools.html'), 'utf8');
const parserStart = frontend.indexOf('  function toolsAirportCoordinates_(');
const parserEnd = frontend.indexOf('  function toolsAirportCoordinatePreview_(', parserStart);
assert.ok(parserStart >= 0 && parserEnd > parserStart);
vm.runInContext(frontend.slice(parserStart, parserEnd), context);

test('coordinate parser accepts decimal, DDM, DMS, Portuguese west and Google Maps formats', () => {
  const examples = [
    ['-3.5, -60.25', -3.5, -60.25],
    ['(-3.5°, -60.25°)', -3.5, -60.25],
    ['3°30.0\'S 60°15.0\'O', -3.5, -60.25],
    ['3°30,0\'S 60°15,0\'O', -3.5, -60.25],
    ['3°30\'00"S, 60°15\'00"W', -3.5, -60.25],
    ['S 3°30\' W 60°15\'', -3.5, -60.25],
    ['https://maps.google.com/maps/@-3.5,-60.25,12z', -3.5, -60.25],
    ['https://maps.google.com/?q=-3.5%2C-60.25', -3.5, -60.25]
  ];
  for (const [input, lat, lon] of examples) {
    const point = context.toolsAirportCoordinates_(input);
    assert.equal(point.latitude, lat, input); assert.equal(point.longitude, lon, input);
  }
});

test('coordinate parser rejects ambiguity, conflicting signs, invalid minutes and bounds', () => {
  for (const input of ['3,5, 60,2', '-3° S 60° W', '3°60\'S 60° W', '91, 0',
    '0, 181', '3° S 60° S', 'garbage -3,-60', '']) {
    assert.throws(() => context.toolsAirportCoordinates_(input), undefined, input);
  }
});

test('online and PWA takeoff and arrival calculations reject unknown or missing surface factors', () => {
  const paths = [
    [path.join(__dirname, '..', 'Tab4_Performance.html'), path.join(__dirname, '..', 'Tab7_Arrival.html')],
    [path.join(process.env.PWA_TEST_ROOT || path.join(__dirname, '..', '..', 'Flight_App_PWA'), 'index.html'),
      path.join(process.env.PWA_TEST_ROOT || path.join(__dirname, '..', '..', 'Flight_App_PWA'), 'index.html')]
  ];
  function section(text, from, to) {
    const a = text.indexOf(from), b = text.indexOf(to, a + from.length);
    assert.ok(a >= 0 && b > a, from);
    return text.slice(a, b);
  }
  for (const [takeoffPath, arrivalPath] of paths) {
    const takeoff = fs.readFileSync(takeoffPath, 'utf8');
    const arrival = fs.readFileSync(arrivalPath, 'utf8');
    const calc = vm.createContext({ window: { arrival7: {} } });
    vm.runInContext(
      section(takeoff, '  function _perfNorm(', '  function _perfResolveAircraftTypeFromReg_(')
      + section(takeoff, '  function _perfCalcValue(', '  function _roundWind10(')
      + section(takeoff, '  function _perfInterpBaseRoll_(', '  window._selectHumidity')
      + section(arrival, '  function _arr7Norm(', '  function _arr7RiskTotal('), calc);
    const reference = { baseRows: [{ AIRCRAFT_TYPE: 'TEST', WEIGHT_KG: 1000, TO_ROLL_M: 200, LDG_ROLL_M: 180 }],
      perfRows: [{ SURFACE: 'Asphalt', TAKEOFF_DRY: 1.2, LANDING_DRY: 1.1 }] };
    const payload = { aircraftType: 'TEST', weightKg: 1000, runwayLengthM: 1200, surface: 'Mars Dust', surfaceCondition: 'DRY' };
    for (const fn of ['calculatePerformanceLocally_', '_arr7CalcLocally']) {
      assert.match(calc[fn](payload, reference).error, /Surface multiplier unavailable/);
      assert.equal(calc[fn]({ ...payload, surface: 'Asphalt' }, reference).success, true);
      assert.match(calc[fn]({ ...payload, surface: 'Asphalt', surfaceCondition: 'WET' }, reference).error, /Surface multiplier unavailable/);
    }
    assert.equal(calc.calculatePerformanceLocally_({ ...payload, surface: 'Asphalt' }, reference).factors.surfaceTakeoff, 1.2);
    for (const legacy of ['Asfalto', 'Concreto']) {
      assert.equal(calc._arr7CalculationSurface_(legacy, reference.perfRows, { ASFALTO: 'Paved', CONCRETO: 'Paved' }, []), 'Asphalt');
    }
  }
});

test('save checks existing rows while locked and writes all directions in one range', () => {
    const rows = [headers.slice()];
    let locked = false;
    const calls = [];
    const sheet = {
      getDataRange: () => ({ getValues: () => rows.map(row => row.slice()) }),
      getLastRow: () => rows.length,
      getRange(row, col, count, width) {
        assert.equal(locked, true);
        return {
          setNumberFormat(format) { calls.push(['format', row, col, count, width, format]); },
          setValues(values) { calls.push(['write', row, col, count, width]); values.forEach(value => rows.push(Array.from(value))); }
        };
      }
    };
    Object.assign(context, {
      SpreadsheetApp: { getActiveSpreadsheet: () => ({}) },
      APP_SHEETS: { AIRPORTS: 'DB_Airports' },
      getRequiredSheet_: () => sheet,
      _toolsEnsureAirportPhotoFolderForRow_: () => ({ success: true }),
      LockService: { getScriptLock: () => ({
        tryLock: () => { assert.equal(locked, false); locked = true; return true; },
        releaseLock: () => { assert.equal(locked, true); locked = false; }
      }) }
    });
    const saved = context.registerDispatchAirport(payload);
    assert.equal(saved.success, true);
    assert.equal(saved.rowsCreated, 4);
    assert.deepEqual(calls, [['format', 2, 5, 4, 1, '@'], ['write', 2, 1, 4, headers.length]]);
    const repeat = context.registerDispatchAirport(payload);
    assert.equal(repeat.success, false);
    assert.match(repeat.error, /já cadastrada/);
    assert.equal(rows.length, 5);
    assert.equal(locked, false);
});
