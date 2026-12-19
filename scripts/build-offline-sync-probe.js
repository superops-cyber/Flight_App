const fs = require('node:fs');
const path = require('node:path');
const acorn = require('acorn');

const root = path.join(__dirname, '..');
const functions = {
  'Backend_OfflineSyncProbe.js': ['pwaOfflineSyncSpreadsheetTest'],
  'Backend_OfflineSync.js': ['_offlineSyncSpreadsheet_', '_offlineSyncStaffContext_', '_offlineSyncLeg_'],
  'Backend_OfflinePackage.js': ['_offlinePackageTable_'],
  'Backend_Dispatch.js': ['_missionCreationIdFromRows_'],
  'Backend_Utils.js': ['getRequiredSheet_', '_toolsLoadStaffRowsFromSpreadsheet_', '_toolsStaffRecordFromRow_',
    '_toolsHeaderIndexFromCandidates_', '_toolsNormHeader_', '_toolsTruthyFlag_', '_parseJsonLoose_']
};

function buildSource() {
  const pieces = [];
  const constants = fs.readFileSync(path.join(root, 'AppUtils.js'), 'utf8');
  const ast = acorn.parse(constants, { ecmaVersion: 'latest' });
  for (const name of ['APP_SHEETS', 'DISPATCH_COL', 'LOG_FLIGHT_COL']) {
    const node = ast.body.find(node => node.type === 'VariableDeclaration' && node.declarations[0]?.id.name === name);
    if (!node) throw Error('Missing probe constant: ' + name);
    if (name === 'APP_SHEETS') {
      const properties = node.declarations[0].init.properties.filter(property =>
        ['PILOTS', 'DISPATCH', 'LOG_FLIGHTS', 'FUEL_LOGS'].includes(property.key.name));
      pieces.push('const APP_SHEETS = {\n' + properties.map(p => constants.slice(p.start, p.end)).join(',\n') + '\n};');
    } else pieces.push(constants.slice(node.start, node.end));
  }
  for (const [file, names] of Object.entries(functions)) {
    const source = fs.readFileSync(path.join(root, file), 'utf8');
    const ast = acorn.parse(source, { ecmaVersion: 'latest' });
    for (const name of names) {
      const node = ast.body.find(node => node.type === 'FunctionDeclaration' && node.id.name === name);
      if (!node) throw Error('Missing probe function: ' + name);
      pieces.push(source.slice(node.start, node.end));
    }
  }
  const source = pieces.join('\n\n') + '\n';
  acorn.parse(source, { ecmaVersion: 'latest' });
  return source;
}

if (require.main === module) {
  const destination = process.argv[2];
  if (!destination || !path.isAbsolute(destination)) throw Error('Supply a new absolute output directory.');
  const source = buildSource();
  fs.mkdirSync(destination);
  fs.writeFileSync(path.join(destination, 'ReadOnlyProbe.js'), source);
  fs.writeFileSync(path.join(destination, 'appsscript.json'), JSON.stringify({
    timeZone: 'America/Chicago', runtimeVersion: 'V8', exceptionLogging: 'STACKDRIVER',
    oauthScopes: ['https://www.googleapis.com/auth/userinfo.email', 'https://www.googleapis.com/auth/spreadsheets.readonly']
  }, null, 2) + '\n');
  fs.writeFileSync(path.join(destination, '.claspignore'), '**/**\n!ReadOnlyProbe.js\n!appsscript.json\n');
  console.log('Built a read-only probe bundle at ' + destination + '. No upload or deployment performed.');
}

module.exports = { buildSource };
