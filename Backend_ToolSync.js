function _toolSyncOperation_(ss, actor, op, verifyOnly) {
  const reject = (status, error) => ({ status, error });
  const handlers = { addWaypointToDatabase, addWaterRunwayToDatabase, savePassengerToDB };
  if (!op || !/^[a-zA-Z0-9_-]{16,100}$/.test(op.id || '') ||
      !Object.prototype.hasOwnProperty.call(handlers, op.method) || op.flightLegId !== '' ||
      op.missionCreationId || !Array.isArray(op.args) || op.args.length !== 1 ||
      !op.args[0] || typeof op.args[0] !== 'object' || Array.isArray(op.args[0]) ||
      !Number.isFinite(Date.parse(op.queuedAt)) ||
      op.actorKey !== _offlineSyncDigest_([ss.getId(), actor.email])) {
    return reject('rejected', 'Invalid tool operation or account binding.');
  }
  if (!verifyOnly && !_toolSyncEnabled_()) return reject('rejected', 'Tool synchronization is disabled.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return reject('retry', 'Another update is in progress.');
  try {
    const ledger = _offlineSyncLedger_(ss);
    const existing = ledger.rows.filter(row => row[0] === op.id);
    if (existing.length) {
      if (existing.length !== 1 || !_offlineSyncReceiptMatches_(existing[0], op, actor)) {
        return reject('conflict', 'Operation identity conflicts with an existing receipt.');
      }
      return { status: 'persisted', operationId: op.id, revision: existing[0][4], duplicate: true };
    }
    if (verifyOnly) return reject('not-found', 'No committed receipt found.');
    const requests = [];
    const allowed = [APP_SHEETS.WAYPOINTS, APP_SHEETS.AIRPORTS, APP_SHEETS.PASSENGERS];
    const staged = new Map(), expanded = new Map();
    const proxy = {
      getSheetByName(name) {
        if (!allowed.includes(name)) throw new Error('Unsupported tool spreadsheet: ' + name);
        if (staged.has(name)) return staged.get(name);
        const sheet = ss.getSheetByName(name);
        if (!sheet) return null;
        const grid = sheet.getDataRange().getValues().map(row => row.slice());
        const proxySheet = {
          getDataRange: () => ({ getValues: () => grid.map(row => row.slice()) }),
          appendRow(row) {
            const cells = row.map(value => _offlineSyncCell_(value, ss.getSpreadsheetTimeZone()));
            const maxRows = sheet.getMaxRows ? sheet.getMaxRows() : Infinity;
            const needed = grid.length + 1 - maxRows - (expanded.get(name) || 0);
            if (needed > 0) {
              requests.push({ appendDimension: { sheetId: sheet.getSheetId(), dimension: 'ROWS', length: needed } });
              expanded.set(name, (expanded.get(name) || 0) + needed);
            }
            requests.push({ appendCells: { sheetId: sheet.getSheetId(),
              rows: [{ values: cells }], fields: 'userEnteredValue,userEnteredFormat' } });
            grid.push(row.slice());
          }
        };
        staged.set(name, proxySheet);
        return proxySheet;
      }
    };
    let result;
    try { result = handlers[op.method](op.args[0], { ss: proxy }); }
    catch (error) { return reject('rejected', error.message); }
    if (!result || result.success !== true) return reject('rejected', result?.error || 'Tool entry was rejected.');
    const digest = _offlineSyncRequestDigest_(op);
    const revision = 'tool:' + digest;
    const values = [op.id, '', actor.email, digest, revision, new Date().toISOString(), op.method, '', '', ''];
    _offlineSyncAddMetadata_(requests, op.id);
    requests.push({ appendCells: { sheetId: ledger.sheet.getSheetId(),
      rows: [{ values: values.map(value => _offlineSyncCell_(value)) }], fields: 'userEnteredValue' } });
    try { Sheets.Spreadsheets.batchUpdate({ requests }, ss.getId()); }
    catch (error) {
      console.warn('Tool synchronization batch was not confirmed:', op.id, error.message);
      return reject('retry', 'Tool save was not confirmed. Retry the identical operation.');
    }
    return { status: 'persisted', operationId: op.id, revision, duplicate: false };
  } finally { lock.releaseLock(); }
}
