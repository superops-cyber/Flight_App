const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
const read = name => fs.readFileSync(path.join(root, name + '.html'), 'utf8');

function render(name) {
  return read(name).replace(/<\?!=\s*([\s\S]*?)\s*\?>/g, (tag, expression) => {
    const include = expression.match(/^include\('([^']+)'\);?$/);
    return include ? read(include[1]) : '';
  });
}

test('portal evaluates crew include before dispatch without nested templates', () => {
  const portal = render('Index');
  const crew = portal.indexOf('function flightCrewResolve(');
  const dispatch = portal.indexOf('function calculateTotals()');
  assert.ok(crew >= 0 && crew < dispatch);
  assert.equal((portal.match(/function flightCrewResolve\(/g) || []).length, 1);
  assert.doesNotMatch(portal, /<\?!=\s*include\(/);
  assert.match(read('PilotApp'), /<\?!=\s*include\('FlightCrew'\);?\s*\?>/);
});

test('standalone diagnostic previews remain script-free for home and dispatch', () => {
  const context = vm.createContext({
    HtmlService: {
      createTemplateFromFile: name => ({ evaluate: () => ({ getContent: () => render(name) }) })
    },
    ScriptApp: { getService: () => ({ getUrl: () => 'https://example.test/' }) },
    Utilities: { formatDate: () => 'test', getUuid: () => '12345678' },
    Session: { getScriptTimeZone: () => 'UTC' }
  });
  vm.runInContext(fs.readFileSync(path.join(root, 'Backend_API.js'), 'utf8'), context);
  for (const part of ['home', 'dispatch']) {
    const preview = context.getPortalProbeHtml(part);
    assert.equal(preview.ok, true);
    assert.ok(preview.scriptCount > 0);
    assert.doesNotMatch(preview.html, /<script\b|<\?!=\s*include\(/i);
  }
});
