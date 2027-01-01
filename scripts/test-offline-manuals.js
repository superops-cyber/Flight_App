const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
test('bundled inclinometer matches the standalone source', { skip: !process.env.PWA_TEST_ROOT }, () => {
  const source = fs.readFileSync(path.join(root, 'inclinometer_hud_standalone.html'), 'utf8');
  const bundled = fs.readFileSync(path.join(process.env.PWA_TEST_ROOT, 'inclinometer_hud_standalone.html'), 'utf8');
  assert.equal(bundled, source);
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

test('authenticated manual catalog reads the bound spreadsheet without Dispatch or mutations', () => {
  const headers = ['TAIL', 'DOC_TYPE', 'DOC_NAME', 'DRIVE_URL', 'DRIVE_FILE_ID', 'REQUIRED', 'CRITICAL',
    'REVISION', 'EFFECTIVE_DATE', 'EXPIRY_DATE', 'UPLOAD_DATE', 'LAST_VERIFIED_OFFLINE', 'NOTES', 'UPDATED_AT', 'UPDATED_BY'];
  const rows = [headers,
    ['N123', 'POH', 'Pilot handbook', '', 'fixtureFileId123', 'Y', 'Y', 'A', '2026-01-01', '2028-01-01', '', '', '', '2026-01-01', ''],
    ['N456', 'CHECKLIST', 'Checklist', '', 'fixtureFileId456', '', '', 'B', '', '', '', '', '', '', '']];
  const sheet = values => ({ getLastColumn: () => values[0].length,
    getRange: () => ({ getValues: () => [values[0]], setValue() { throw Error('unexpected write'); } }),
    getDataRange: () => ({ getValues: () => structuredClone(values) }) });
  const tables = { DB_Aircraft_Docs: sheet(rows), DB_Aircraft: sheet([['REGISTRATION'], ['N123'], ['N456']]),
    DB_Dispatch: sheet([['MISSION_ID']]) };
  const ss = { getId: () => 'fixture-spreadsheet', getSheetByName: name => tables[name] || null };
  const context = { APP_SHEETS: { AIRCRAFT_DOCS: 'DB_Aircraft_Docs', AIRCRAFT: 'DB_Aircraft' },
    SpreadsheetApp: { getActiveSpreadsheet() { throw Error('wrong spreadsheet'); } },
    _offlineSyncStaffContext_: () => ({ ss, actor: { email: 'pilot@example.test' } }),
    _offlineSyncDigest_: () => 'actor-fixture',
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => '' }) } };
  vm.createContext(context);
  const functions = ['_toolsNormHeader_', '_aircraftDocsHeaders_', '_ensureAircraftDocsSheet_',
    '_aircraftDocsNormalizeTail_', '_aircraftDocsFlag_', '_aircraftDocsListAircraftRegs_'];
  vm.runInContext(functions.map(name => extract('Backend_Utils.js', name)).join('\n'), context);
  vm.runInContext(extract('Backend_Other.js', 'getAircraftDocsForTools'), context);
  vm.runInContext(fs.readFileSync(path.join(root, 'Backend_OfflineSyncAPI.js'), 'utf8'), context);
  const result = context.pwaOfflineSyncAPI('getOfflineManualsMetadata', []);
  assert.equal(result.actorKey, 'actor-fixture');
  assert.equal(result.docs.length, 2);
  assert.equal(result.docs[0].critical, true);
  assert.equal(result.docs[0].driveFileId, 'fixtureFileId123');
  assert.equal(result.docs[1].revision, 'B');
  assert.deepEqual(Array.from(result.aircraftRegs), ['N123', 'N456']);
  context._offlineSyncStaffContext_ = () => { throw Error('An authenticated active staff account is required.'); };
  assert.throws(() => context.pwaOfflineSyncAPI('getOfflineManualsMetadata', []), /authenticated active staff/);
  context._offlineSyncStaffContext_ = () => ({ ss, actor: { email: 'pilot@example.test' } });
  rows[0].pop();
  assert.throws(() => context.pwaOfflineSyncAPI('getOfflineManualsMetadata', []), /missing column/);
});
