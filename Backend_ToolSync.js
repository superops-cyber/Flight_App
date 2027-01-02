function _toolSyncOperation_(ss, actor, op, verifyOnly) {
  const reject = (status, error) => ({ status, error });
  const handlers = { addWaypointToDatabase, addWaterRunwayToDatabase, savePassengerToDB, submitRunwaySurvey };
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
      const response = { status: 'persisted', operationId: op.id, revision: existing[0][4], duplicate: true };
      if (op.method === 'submitRunwaySurvey') response.submissionDisposition = 'submitted-for-supervisor-review';
      return response;
    }
    if (verifyOnly) return reject('not-found', 'No committed receipt found.');
    if (op.method === 'submitRunwaySurvey') {
      if (!actor.staffName || !actor.email) return reject('rejected', 'A uniquely identified staff member is required.');
      const payload = op.args[0];
      const hasContent = value => {
        if (value == null || value === '' || value === false) return false;
        if (Array.isArray(value)) return value.some(hasContent);
        if (typeof value === 'object') return Object.values(value).some(hasContent);
        return true;
      };
      const hasPhoto = value => {
        if (!value || typeof value !== 'object') return false;
        if (Array.isArray(value)) return value.some(hasPhoto);
        return Object.keys(value).some(key => {
          if (/photo/i.test(key) && hasContent(value[key])) return true;
          return hasPhoto(value[key]);
        });
      };
      if (hasPhoto(payload)) return reject('rejected', 'Photo-bearing surveys require photo synchronization.');
      const airportSheet = ss.getSheetByName(APP_SHEETS.AIRPORTS);
      if (!airportSheet) return reject('rejected', 'Airport reference sheet is unavailable.');
      const airportRows = airportSheet.getDataRange().getValues();
      const headers = (airportRows[0] || []).map(value => String(value || '').trim().toUpperCase());
      const column = names => names.map(name => headers.indexOf(name)).find(index => index >= 0);
      const icaoCol = column(['ICAO']);
      const runwayCol = column(['RWY_IDENT', 'RWY', 'RUNWAY', 'RUNWAY_DESIGNATOR']);
      const knownCol = column(['KNOWN_FEATURES', 'FEATURES']);
      if (icaoCol === undefined || runwayCol === undefined || knownCol === undefined) {
        return reject('rejected', 'Airport reference requires ICAO, runway and KNOWN_FEATURES columns.');
      }
      const icao = String(payload.icao || '').trim().toUpperCase();
      const direction = String(payload.rwyIdent || '').trim().toUpperCase();
      const matches = airportRows.slice(1).filter(row =>
        String(row[icaoCol] || '').trim().toUpperCase() === icao &&
        String(row[runwayCol] || '').trim().toUpperCase() === direction);
      if (!matches.length) return reject('waiting-for-registration', 'The selected location and runway are not registered.');
      if (matches.length !== 1) return reject('conflict', 'The selected runway has ambiguous reference records.');
      let known = {};
      if (matches[0][knownCol]) {
        try { known = JSON.parse(matches[0][knownCol]); }
        catch (error) { return reject('conflict', 'The selected runway provenance cannot be verified.'); }
        if (Array.isArray(known)) known = {};
        if (!known || typeof known !== 'object') {
          return reject('conflict', 'The selected runway provenance cannot be verified.');
        }
      }
      const registration = payload.registrationOperation;
      const registrationSupplied = Object.prototype.hasOwnProperty.call(payload, 'registrationOperation');
      const provenancePresent = Object.prototype.hasOwnProperty.call(known, 'registrationOperationId');
      if (registrationSupplied && (!registration || typeof registration !== 'object' || Array.isArray(registration))) {
        return reject('conflict', 'Invalid registration dependency.');
      }
      if (provenancePresent && (typeof known.registrationOperationId !== 'string' ||
          !/^[a-zA-Z0-9_-]{16,100}$/.test(known.registrationOperationId))) {
        return reject('conflict', 'The selected runway provenance cannot be verified.');
      }
      if (provenancePresent && !registrationSupplied) {
        const registrationId = known.registrationOperationId;
        if (known.source !== 'water_runway_tool' || known.waterRunway !== true) {
          return reject('conflict', 'The selected runway provenance cannot be verified.');
        }
        let directions;
        try { directions = String(known.runwayPair || '').split(/[,/]/).map(_airportRegistrationRunway_); }
        catch (error) { return reject('conflict', 'The selected runway provenance cannot be verified.'); }
        if (!directions.includes(direction)) {
          return reject('conflict', 'The selected direction does not match the runway provenance.');
        }
        const receipts = ledger.rows.filter(row => row[0] === registrationId);
        if (!receipts.length) return reject('waiting-for-registration', 'Registration receipt not found.');
        const receipt = receipts[0];
        if (receipts.length !== 1 || receipt[1] !== '' || receipt[6] !== 'addWaterRunwayToDatabase' ||
            typeof receipt[2] !== 'string' || !receipt[2].trim() ||
            typeof receipt[3] !== 'string' || !/^c1:[A-Za-z0-9_-]{43}$/.test(receipt[3]) ||
            receipt[4] !== 'tool:' + receipt[3] || !Number.isFinite(Date.parse(receipt[5]))) {
          return reject('conflict', 'The selected runway registration receipt cannot be verified.');
        }
      }
      if (registrationSupplied) {
        if (!/^[a-zA-Z0-9_-]{16,100}$/.test(registration.id || '') ||
            registration.method !== 'addWaterRunwayToDatabase' || registration.actorKey !== op.actorKey ||
            registration.flightLegId !== '' || !Array.isArray(registration.args) || registration.args.length !== 1) {
          return reject('conflict', 'Invalid registration dependency.');
        }
        if (provenancePresent && known.registrationOperationId !== registration.id) {
          return reject('conflict', 'Registration operation does not match the selected runway.');
        }
        const receipts = ledger.rows.filter(row => row[0] === registration.id);
        if (!receipts.length) return reject('waiting-for-registration', 'Registration receipt not found.');
        if (receipts.length !== 1 || !_offlineSyncReceiptMatches_(receipts[0], registration, actor)) {
          return reject('conflict', 'Registration receipt not verified.');
        }
        const data = registration.args[0] || {};
        const code = String(data.icao || '').trim().toUpperCase() || ('W-' + String(data.waterName || '')
          .trim().replace(/^W-/i, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
          .replace(/\s+/g, '-').replace(/[^A-Za-z0-9-]/g, '').toUpperCase());
        let rawDirections = String(data.runwayDesignators || data.runwayPair || '').trim();
        if (!rawDirections && data.runwayHeadings) {
          rawDirections = String(data.runwayHeadings).split(',').map(value => value.trim()).filter(Boolean).map(value => {
            const heading = ((Number(value) % 360) + 360) % 360;
            return String(Math.round(heading / 10) || 36);
          }).join(',');
        }
        let directions;
        try { directions = rawDirections.split(/[,/]/).map(_airportRegistrationRunway_); }
        catch (error) { return reject('conflict', 'Registration directions cannot be verified.'); }
        if (code !== icao || !directions.includes(direction)) {
          return reject('conflict', 'Registration does not match the survey location and direction.');
        }
      }
    }
    const requests = [];
    const allowed = [APP_SHEETS.WAYPOINTS, APP_SHEETS.AIRPORTS, APP_SHEETS.PASSENGERS, 'RUNWAY_WALKTHROUGH_LOG'];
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
          getLastColumn: () => grid[0].length,
          getRange: () => ({ getValues: () => [grid[0].slice()], setValue: () => {
            throw new Error('Provision all runway survey log columns before synchronization.');
          } }),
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
    try { result = handlers[op.method](op.args[0], { ss: proxy, actor, operationId: op.id }); }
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
    const response = { status: 'persisted', operationId: op.id, revision, duplicate: false };
    if (op.method === 'submitRunwaySurvey') response.submissionDisposition = 'submitted-for-supervisor-review';
    return response;
  } finally { lock.releaseLock(); }
}
