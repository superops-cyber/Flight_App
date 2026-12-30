const OFFLINE_SYNC_LEDGER = 'OFFLINE_SYNC_REVIEW';
const OFFLINE_SYNC_HEADERS = ['Operation_ID', 'Flight_Leg_ID', 'Actor', 'Request_Digest', 'Revision',
  'Committed_At', 'Method', 'Review_Status', 'Deferred_Effects', 'Review_Payload'];

function _offlineSyncSpreadsheet_() {
  const id = String(PropertiesService.getScriptProperties().getProperty('OFFLINE_SYNC_DEV_SPREADSHEET_ID') || '').trim();
  if (!id) throw new Error('OFFLINE_SYNC_DEV_SPREADSHEET_ID is not configured.');
  if (!/^[A-Za-z0-9_-]+$/.test(id)) throw new Error('OFFLINE_SYNC_DEV_SPREADSHEET_ID must be a spreadsheet ID, not a URL.');
  try {
    return SpreadsheetApp.openById(id);
  } catch (error) {
    throw new Error('Could not open the configured offline sync development spreadsheet. Check its ID and existing access.');
  }
}

function _offlineSyncContext_() {
  if (PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_FLIGHT_SYNC') !== '1') {
    throw new Error('Offline flight synchronization is disabled.');
  }
  return _offlineSyncStaffContext_();
}

function _offlineSyncStaffContext_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) throw new Error('An authenticated active staff account is required.');
  const ss = _offlineSyncSpreadsheet_();
  const active = _toolsLoadStaffRowsFromSpreadsheet_(ss).filter(p => p.active);
  const members = active.filter(p => p.email === email);
  if (members.length !== 1) throw new Error('An authenticated active staff account is required.');
  const person = members[0];
  const name = String(person.staffName || '').trim().toLowerCase();
  const actor = { ...person, staffName: active.filter(p => String(p.staffName || '').trim().toLowerCase() === name).length === 1
    ? person.staffName : '' };
  return { ss, actor };
}

function _offlineSyncConnectivityProbe_(args) {
  if (!Array.isArray(args) || args.length !== 2 ||
      typeof args[0] !== 'string' || !/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/.test(args[0]) ||
      typeof args[1] !== 'string' || !/^[A-Za-z0-9][A-Za-z0-9_-]{0,99}$/.test(args[1])) {
    throw new Error('Invalid connectivity probe arguments.');
  }
  const writesEnabled = PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_FLIGHT_SYNC') === '1';
  const result = { probe: 'flight-sync-connectivity-v1', nonce: args[0], writesEnabled };
  if (writesEnabled) return { ...result, outcome: 'writes-enabled' };
  let context;
  try {
    context = _offlineSyncStaffContext_();
  } catch (error) {
    if (error.message === 'An authenticated active staff account is required.') {
      return { ...result, outcome: 'staff-denied' };
    }
    console.warn('Connectivity probe staff prerequisite failed:', error.message);
    return { ...result, outcome: 'staff-unavailable' };
  }
  try {
    _offlineSyncLeg_(context.ss, context.actor, args[1]);
  } catch (error) {
    if (['Expected one authorized Dispatch leg.', 'The active staff account is not assigned to this leg.',
      'Dispatch mission is not approved for synchronization.'].includes(error.message)) {
      return { ...result, outcome: 'leg-denied' };
    }
    console.warn('Connectivity probe leg prerequisite failed:', error.message);
    return { ...result, outcome: 'leg-unavailable' };
  }
  return { ...result, outcome: 'authorized' };
}

function _offlineSyncDigest_(value) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, JSON.stringify(value), Utilities.Charset.UTF_8));
}

function _offlineSyncCanonical_(value) {
  const json = JSON.parse(JSON.stringify(value));
  const encode = item => {
    if (item === null || typeof item !== 'object') return JSON.stringify(item);
    if (Array.isArray(item)) return '[' + item.map(encode).join(',') + ']';
    return '{' + Object.keys(item).sort().map(key => JSON.stringify(key) + ':' + encode(item[key])).join(',') + '}';
  };
  return encode(json);
}

function _offlineSyncRequestParts_(op) {
  return [op.flightLegId, op.method, op.args, op.queuedAt].concat(op.missionCreationId ? [op.missionCreationId] : []);
}

function _offlineSyncRequestDigest_(op) {
  return 'c1:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, _offlineSyncCanonical_(_offlineSyncRequestParts_(op)), Utilities.Charset.UTF_8)).replace(/=+$/, '');
}

function _offlineSyncReceiptMatches_(row, op, actor) {
  if (row[0] !== op.id || row[1] !== op.flightLegId || row[2] !== actor.email ||
      row[6] !== op.method || typeof row[4] !== 'string' || !row[4]) return false;
  const stored = String(row[3] || '');
  if (stored === _offlineSyncRequestDigest_(op) || stored === _offlineSyncDigest_(_offlineSyncRequestParts_(op))) return true;
  if (stored.startsWith('c1:') || !row[9]) return false;
  try {
    const original = JSON.parse(row[9]);
    const candidate = { ...op, args: original };
    return Array.isArray(original) && _offlineSyncDigest_(_offlineSyncRequestParts_(candidate)) === stored &&
      _offlineSyncRequestDigest_(candidate) === _offlineSyncRequestDigest_(op);
  } catch (error) {
    console.warn('Legacy synchronization receipt payload cannot be verified:', op.id, error.message);
    return false;
  }
}

function _offlineSyncRecoverLegacyBriefing_(ss, actor, request) {
  const fail = error => ({ status: 'conflict', error });
  const op = request && request.operation;
  if (PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_FLIGHT_SYNC') !== '1' ||
      !op || op.id !== 'outbox_e3dffe7a-a525-48bd-9c9c-f84a687cc6b5' ||
      op.flightLegId !== 'ADS26-003-2' || op.method !== 'saveMissionToLog' ||
      !Array.isArray(op.args) || op.args.length !== 1) {
    return fail('This recovery is authorized only for the specified development briefing operation.');
  }
  if (op.actorKey !== _offlineSyncDigest_([ss.getId(), actor.email])) return fail('Authenticated actor binding does not match.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { status: 'retry', error: 'Another update is in progress.' };
  try {
    const receipts = _offlineSyncLedger_(ss).rows.filter(row => row[0] === op.id);
    if (receipts.length !== 1) return fail('Exactly one committed receipt is required.');
    const receipt = receipts[0];
    if (receipt[1] !== op.flightLegId || receipt[2] !== actor.email || receipt[6] !== op.method ||
        !receipt[3] || String(receipt[3]).startsWith('c1:') || !receipt[4] ||
        !Number.isFinite(new Date(receipt[5]).getTime())) return fail('Unique legacy receipt identity is not verified.');
    const leg = _offlineSyncLeg_(ss, actor, op.flightLegId);
    if (leg.index < 0 || !op.missionCreationId || op.missionCreationId !== leg.missionCreationId) {
      return fail('Existing flight row and matching immutable mission identity are required.');
    }
    const payload = op.args[0];
    if (!payload || payload.flightLegId !== op.flightLegId ||
        (payload.missionId && payload.missionId !== leg.missionId)) return fail('Briefing identity does not match.');
    const row = leg.grid[leg.index];
    const fields = { date: 'DATE', pilot: 'PILOT', acft: 'ACFT', from: 'FROM', to: 'TO',
      totalDist: 'DIST', startTach: 'START_TACH', fuelTotal: 'FUEL_START', oil: 'OIL', volts: 'VOLTS' };
    for (const key of Object.keys(fields)) {
      if (payload[key] === undefined || payload[key] === null || payload[key] === '') {
        if (['startTach', 'fuelTotal'].includes(key)) return fail('Required briefing field missing: ' + key);
        continue;
      }
      const saved = row[LOG_FLIGHT_COL[fields[key]]];
      const numeric = ['totalDist', 'startTach', 'fuelTotal', 'oil', 'volts'].includes(key);
      const value = saved instanceof Date ? Utilities.formatDate(saved, leg.zone, 'yyyy-MM-dd') : saved;
      const matches = numeric ? saved !== '' && saved != null && Number.isFinite(Number(payload[key])) &&
        Number(saved) === Number(payload[key]) : String(value) === String(payload[key]);
      if (!matches) return fail('Persisted briefing differs: ' + key);
    }
    if (typeof payload.actualLoadJSON !== 'string' || !payload.actualLoadJSON) return fail('Actual_Load_JSON is required.');
    const load = JSON.parse(payload.actualLoadJSON);
    const savedLoad = JSON.parse(row[LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] || '{}');
    if (!load || Array.isArray(load) || typeof load !== 'object' || !Object.keys(load).length ||
        !savedLoad || typeof savedLoad !== 'object' || Array.isArray(savedLoad)) return fail('Invalid Actual_Load_JSON.');
    for (const key of Object.keys(load)) {
      if (!Object.prototype.hasOwnProperty.call(savedLoad, key) ||
          _offlineSyncCanonical_(load[key]) !== _offlineSyncCanonical_(savedLoad[key])) {
        return fail('Persisted Actual_Load_JSON differs: ' + key);
      }
    }
    if (payload.riskMatrix && String(payload.riskMatrix) !== String(row[LOG_FLIGHT_COL.TO_RISK_MATRIX])) {
      return fail('Persisted briefing risk matrix differs.');
    }
    const revision = _offlineSyncRevision_(actor, leg);
    const evidence = _offlineSyncDigest_([_offlineSyncRequestDigest_(op), receipt, revision]);
    if (request.authorized !== true) return { status: 'verified', operationId: op.id,
      flightLegId: op.flightLegId, revision, evidence };
    if (request.revision !== revision || request.evidence !== evidence) return fail('Recovery evidence changed. Verify again.');
    return { status: 'persisted', operationId: op.id, flightLegId: op.flightLegId,
      revision, duplicate: true, recovery: 'verified-development-briefing' };
  } catch (error) {
    console.warn('Targeted legacy briefing verification failed:', error.message);
    return fail('Briefing verification failed: ' + error.message);
  } finally { lock.releaseLock(); }
}

function _offlineSyncReconcile_(ss, actor, op) {
  if (!op || !/^[a-zA-Z0-9_-]{16,100}$/.test(op.id || '') || !Array.isArray(op.args) ||
      typeof op.flightLegId !== 'string' || typeof op.method !== 'string' ||
      !Number.isFinite(new Date(op.queuedAt).getTime())) {
    return { status: 'rejected', error: 'Invalid operation envelope.' };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { status: 'retry', error: 'Another update is in progress.' };
  try {
    const rows = _offlineSyncLedger_(ss).rows.filter(row => row[0] === op.id);
    if (!rows.length) return { status: 'not-found', error: 'No committed receipt found; operation remains queued.' };
    let leg;
    try { leg = _offlineSyncLeg_(ss, actor, op.flightLegId); }
    catch (error) { return { status: 'conflict', error: error.message }; }
    if (String(op.missionCreationId || '') !== leg.missionCreationId ||
        rows.length !== 1 || !_offlineSyncReceiptMatches_(rows[0], op, actor)) {
      return { status: 'conflict', error: 'Receipt or mission identity does not match; operation remains queued.' };
    }
    return { status: 'persisted', operationId: op.id, flightLegId: op.flightLegId,
      revision: rows[0][4], duplicate: true };
  } finally { lock.releaseLock(); }
}

function _offlineSyncLeg_(ss, actor, id) {
  if (typeof id !== 'string' || !/^[A-Za-z0-9][A-Za-z0-9_-]{0,99}$/.test(id)) throw new Error('Invalid flightLegId.');
  const dispatch = _offlinePackageTable_(ss, APP_SHEETS.DISPATCH, ['FLIGHT_ID', 'MISSION_ID', 'PILOT', 'COPILOT', 'RAW_DATA', 'STATUS']);
  ['FLIGHT_ID', 'MISSION_ID', 'PILOT', 'COPILOT', 'RAW_DATA', 'STATUS'].forEach(key => {
    if (dispatch.headers[DISPATCH_COL[key]] !== key) throw new Error('Unexpected Dispatch column for ' + key);
  });
  const text = value => String(value || '').trim();
  const norm = value => text(value).toLowerCase();
  const matches = dispatch.rows.filter(row => text(row[DISPATCH_COL.FLIGHT_ID]) === id);
  if (matches.length !== 1) throw new Error('Expected one authorized Dispatch leg.');
  const leg = matches[0];
  if (![leg[DISPATCH_COL.PILOT], leg[DISPATCH_COL.COPILOT]].some(value =>
    norm(value) && [norm(actor.staffName), actor.email].includes(norm(value)))) {
    throw new Error('The active staff account is not assigned to this leg.');
  }
  const missionId = text(leg[DISPATCH_COL.MISSION_ID]);
  const allowed = ['approved', 'in-flight', 'in flight', 'departed', 'flown', 'complete', 'completed'];
  if (!missionId || !dispatch.rows.filter(row => text(row[DISPATCH_COL.MISSION_ID]) === missionId)
    .every(row => allowed.includes(norm(row[DISPATCH_COL.STATUS])))) {
    throw new Error('Dispatch mission is not approved for synchronization.');
  }
  const sheet = ss.getSheetByName(APP_SHEETS.LOG_FLIGHTS);
  if (!sheet) throw new Error('Missing LOG_FLIGHTS.');
  const grid = sheet.getDataRange().getValues();
  const headers = grid[0].map(value => String(value || '').trim().toUpperCase().replace(/\s+/g, '_'));
  const aliases = { ACFT: ['AIRCRAFT'], DIST: ['DISTANCE_NM'], OIL: ['OIL_ADDED'], VOLTS: ['BATTERY_VOLTS'], NUM_LDGS: ['NUMBER_LDGS'], NUM_TOUCH_AND_GOS: ['NUMBER_TOUCH_AND_GOS'],
    ON_BLOCKS: ['BRAKES_APPLIED', 'ON_BLOCKS'] };
  Object.keys(LOG_FLIGHT_COL).forEach(key => {
    if (!(aliases[key] || [key]).includes(headers[LOG_FLIGHT_COL[key]])) {
      throw new Error('Unexpected LOG_FLIGHTS column for ' + key);
    }
  });
  const rows = [];
  for (let i = 1; i < grid.length; i++) if (text(grid[i][LOG_FLIGHT_COL.FLIGHT_ID]) === id) rows.push(i);
  if (rows.length > 1) throw new Error('Duplicate LOG_FLIGHTS records require review.');
  const missionCreationId = _missionCreationIdFromRows_(
    dispatch.rows.filter(row => text(row[DISPATCH_COL.MISSION_ID]) === missionId));
  return { missionId, missionCreationId, sheet, grid, index: rows.length ? rows[0] : -1, dispatchGrid: [dispatch.headers, ...dispatch.rows],
    assignment: leg.slice(0, DISPATCH_COL.STATUS),
    zone: ss.getSpreadsheetTimeZone() };
}

function _offlineSyncRevision_(actor, leg) {
  const row = leg.index < 0 ? null : leg.grid[leg.index].map(value => value instanceof Date
    ? { sheetDate: Utilities.formatDate(value, leg.zone, "yyyy-MM-dd'T'HH:mm:ss") } : value);
  return _offlineSyncDigest_([actor.email, leg.assignment, row].concat(leg.missionCreationId ? [leg.missionCreationId] : []));
}

function _offlineSyncBaseline_(ss, actor, id) {
  const leg = _offlineSyncLeg_(ss, actor, id);
  return { flightLegId: id, missionCreationId: leg.missionCreationId, revision: _offlineSyncRevision_(actor, leg) };
}

function _offlineSyncLedger_(ss) {
  const sheet = ss.getSheetByName(OFFLINE_SYNC_LEDGER);
  if (!sheet) throw new Error('Offline synchronization review ledger is not provisioned.');
  const rows = sheet.getDataRange().getValues();
  if (!OFFLINE_SYNC_HEADERS.every((header, i) => rows[0][i] === header)) {
    throw new Error('Offline synchronization review ledger headers do not match.');
  }
  return { sheet, rows: rows.slice(1) };
}

function _offlineSyncReview_(ss, actor) {
  return _offlineSyncLedger_(ss).rows
    .filter(row => row[2] === actor.email && row[7] === 'NEEDS_REVIEW')
    .map(row => ({ operationId: row[0], flightLegId: row[1], method: row[6], effects: JSON.parse(row[8]) }));
}

function _offlineSyncCell_(value, zone) {
  if (value instanceof Date) {
    const local = Utilities.formatDate(value, zone, "yyyy-MM-dd'T'HH:mm:ss.SSS");
    const serial = (Date.parse(local + 'Z') - Date.UTC(1899, 11, 30)) / 86400000;
    return { userEnteredValue: { numberValue: serial },
      userEnteredFormat: { numberFormat: { type: 'DATE_TIME', pattern: 'yyyy-mm-dd hh:mm:ss' } } };
  }
  if (value === '' || value == null) return {};
  if (typeof value === 'number' && Number.isFinite(value)) return { userEnteredValue: { numberValue: value } };
  if (typeof value === 'boolean') return { userEnteredValue: { boolValue: value } };
  if (typeof value !== 'string' || value.length > 49000) throw new Error('Invalid or oversized flight log cell.');
  return { userEnteredValue: { stringValue: value } };
}

function _offlineSyncStage_(ss, leg, at) {
  const dispatch = ss.getSheetByName(APP_SHEETS.DISPATCH);
  const grids = { [APP_SHEETS.LOG_FLIGHTS]: leg.grid, [APP_SHEETS.DISPATCH]: leg.dispatchGrid };
  const requests = [];
  const zone = ss.getSpreadsheetTimeZone();
  const stage = (sheet, grid) => ({
    getDataRange: () => ({ getValues: () => grid.map(row => row.slice()) }),
    appendRow(row) {
      if (sheet !== leg.sheet || leg.index >= 0) throw new Error('Unexpected flight-log append.');
      const padded = Array.from({ length: Math.max(grid[0].length, row.length) }, (_, index) => row[index] ?? '');
      const cells = padded.map(value => _offlineSyncCell_(value, zone));
      requests.push({ appendCells: { sheetId: sheet.getSheetId(), rows: [{ values: cells }],
        fields: 'userEnteredValue,userEnteredFormat.numberFormat' } });
      grid.push(padded);
      leg.index = grid.length - 1;
    },
    getRange(row, col) {
      const put = (r, c, value) => {
        if (JSON.stringify(grid[r - 1][c - 1]) === JSON.stringify(value)) return;
        const cell = _offlineSyncCell_(value, zone);
        grid[r - 1][c - 1] = value;
        requests.push({ updateCells: { start: { sheetId: sheet.getSheetId(), rowIndex: r - 1, columnIndex: c - 1 },
          rows: [{ values: [cell] }],
          fields: cell.userEnteredFormat ? 'userEnteredValue,userEnteredFormat.numberFormat' : 'userEnteredValue' } });
      };
      return { getValue: () => grid[row - 1][col - 1], setValue: value => put(row, col, value),
        setValues: values => values.forEach((line, r) => line.forEach((value, c) => put(row + r, col + c, value))) };
    }
  });
  return { at, requests, ss: { getSheetByName: name => {
    if (name === APP_SHEETS.LOG_FLIGHTS) return stage(leg.sheet, grids[name]);
    if (name === APP_SHEETS.DISPATCH) return stage(dispatch, grids[name]);
    throw new Error('Unexpected synchronization write target.');
  } } };
}

function _offlineSyncApply_(ss, actor, op) {
  const reject = (status, error) => ({ status, error });
  if (!op || !/^[a-zA-Z0-9_-]{16,100}$/.test(op.id || '') || !Array.isArray(op.args)) {
    return reject('rejected', 'Invalid operation envelope.');
  }
  const methods = {
    saveMissionToLog: [1, _saveMissionToLog_], saveWBToLog: [2, _saveWBToLog_],
    releaseBrakes: [1, _releaseBrakes_], recordAirborne: [1, _recordAirborne_],
    recordLanded: [1, _recordLanded_], clearAutoLoggedLanded: [1, _clearAutoLoggedLanded_],
    recordTouchAndGo: [1, _recordTouchAndGo_], saveTakeoffRollToLog: [2, _saveTakeoffRollToLog_],
    recordArrivalOnBlocks: [1, _recordArrivalOnBlocks_], recordDebriefLog: [1, _recordDebriefLog_]
  };
  const review = {
    submitRunwayApprovalRequest: 'Runway approval', sendFlightFollowMessage: 'Flight-follow notification',
    sendEnroutePositionReport: 'Position-report notification', sendDispatchEmail: 'Dispatch email', logFuelChange: 'Fuel inventory'
  };
  const method = Object.prototype.hasOwnProperty.call(methods, op.method) ? methods[op.method] : null;
  const reviewOnly = Object.prototype.hasOwnProperty.call(review, op.method);
  if (!method && !reviewOnly) return reject('rejected', 'Action is not supported by flight synchronization.');
  const body = method && op.args[method[0] - 1];
  const id = op.flightLegId;
  const at = new Date(op.queuedAt);
  if ((method && (!body || typeof body !== 'object' || Array.isArray(body) || op.args.length !== method[0] ||
      (method[0] === 2 ? op.args[0] : body.flightLegId) !== id)) || !Number.isFinite(at.getTime())) {
    return reject('rejected', 'Invalid flight operation arguments.');
  }
  const effects = reviewOnly ? [review[op.method]] : [];
  if (op.method === 'releaseBrakes' && (body.chatMessage || body.webhookUrl)) effects.push('Google Chat');
  if (op.method === 'recordDebriefLog') {
    effects.push('Aircraft maintenance and tach', 'Duty records', 'Post-flight email eligibility');
    if (body.trainingDebrief?.flightResult) effects.push('Training records and lesson evaluation');
  }
  const reviewPayload = effects.length ? JSON.stringify(op.args, (key, value) => key === 'webhookUrl' ? undefined : value) : '';
  if (reviewPayload.length > 49000) return reject('rejected', 'Deferred review payload exceeds the ledger cell limit.');
  const digest = _offlineSyncRequestDigest_(op);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return reject('retry', 'Another update is in progress.');
  try {
    const ledger = _offlineSyncLedger_(ss);
    const existing = ledger.rows.filter(row => row[0] === op.id);
    let leg;
    try { leg = _offlineSyncLeg_(ss, actor, id); }
    catch (error) { return reject('conflict', error.message); }
    if (String(op.missionCreationId || '') !== leg.missionCreationId) {
      return reject('conflict', 'Mission was replaced. This operation belongs to a different mission creation.');
    }
    const acknowledge = (revision, duplicate) => ({
      status: 'persisted', operationId: op.id, flightLegId: id, revision, duplicate
    });
    if (existing.length) {
      const row = existing[0];
      return existing.length === 1 && _offlineSyncReceiptMatches_(row, op, actor)
        ? acknowledge(row[4], true) : reject('conflict', 'Operation ID already belongs to a different request.');
    }
    if (!op.revision || op.revision !== _offlineSyncRevision_(actor, leg)) {
      return reject('conflict', 'Missing baseline or the flight log/assignment changed. Review before resubmitting.');
    }
    if (leg.index < 0 && op.method !== 'saveMissionToLog') {
      return reject('conflict', 'The flight log must be created by the original Briefing save first.');
    }
    if (body?.missionId && body.missionId !== leg.missionId) return reject('rejected', 'Mission does not match the flight leg.');
    const sync = _offlineSyncStage_(ss, leg, at);
    let revision;
    try {
      if (method) {
        const result = method[1](...op.args, sync);
        if (!(result === true || result?.success === true) || result?.missionStatus?.success === false) {
          return reject('rejected', 'Flight log or Dispatch update was rejected.');
        }
      }
      revision = _offlineSyncRevision_(actor, leg);
    } catch (error) { return reject('rejected', error.message); }
    const values = [op.id, id, actor.email, digest, revision, new Date().toISOString(), op.method,
      effects.length ? 'NEEDS_REVIEW' : '', JSON.stringify(effects), reviewPayload];
    // The spreadsheet enforces metadata ID uniqueness even if a timed-out batch later commits.
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, op.id, Utilities.Charset.UTF_8);
    const metadataId = (((bytes[0] & 127) * 16777216 + (bytes[1] & 255) * 65536 +
      (bytes[2] & 255) * 256 + (bytes[3] & 255)) || 1);
    sync.requests.push({ createDeveloperMetadata: { developerMetadata: { metadataId,
      metadataKey: 'offline_flight_operation', metadataValue: op.id, visibility: 'DOCUMENT', location: { spreadsheet: true } } } });
    sync.requests.push({ appendCells: { sheetId: ledger.sheet.getSheetId(),
      rows: [{ values: values.map(value => _offlineSyncCell_(value)) }], fields: 'userEnteredValue' } });
    // The row changes, receipt and deferred review entry commit together or not at all.
    try { Sheets.Spreadsheets.batchUpdate({ requests: sync.requests }, ss.getId()); }
    catch (error) {
      console.warn('Flight synchronization batch was not confirmed:', op.id, error.message);
      return reject('retry', 'Sheets did not confirm the batch. Retrying the same operation is safe.');
    }
    if (method) {
      try { invalidateScheduledMissionsCache_(); }
      catch (error) { console.warn('Flight committed; Dispatch cache invalidation failed:', error.message); }
    }
    return acknowledge(revision, false);
  } finally { lock.releaseLock(); }
}
