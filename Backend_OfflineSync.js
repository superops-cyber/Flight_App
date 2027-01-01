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
    if (op.method === 'createOfflineFlight') {
      return _offlineSyncCreationReceipt_(ss, actor, op, rows);
    }
    if (op.method === 'submitCompletedOfflineFlight') {
      return _offlineSyncCompletedReceipt_(ss, actor, op, rows);
    }
    let leg;
    const standaloneFuel = op.method === 'logFuelChange' && !op.flightLegId && !op.args[4];
    try { if (!standaloneFuel) leg = _offlineSyncLeg_(ss, actor, op.flightLegId); }
    catch (error) { return { status: 'conflict', error: error.message }; }
    if ((leg && String(op.missionCreationId || '') !== leg.missionCreationId) ||
        rows.length !== 1 || !_offlineSyncReceiptMatches_(rows[0], op, actor)) {
      return { status: 'conflict', error: 'Receipt or mission identity does not match; operation remains queued.' };
    }
    return { status: 'persisted', operationId: op.id, flightLegId: op.flightLegId,
      revision: rows[0][4], duplicate: true };
  } finally { lock.releaseLock(); }
}

function _offlineSyncRetiredCreation_(ss, actor, op) {
  if (!op || op.method !== 'createOfflineFlight') {
    return { status: 'rejected', error: 'Invalid legacy offline creation operation.' };
  }
  const result = _offlineSyncReconcile_(ss, actor, op);
  return result.status === 'not-found'
    ? { status: 'review_required', error: 'Offline creation is retired. Preserve this operation for manual review; no Dispatch record was created.' }
    : result;
}

function _offlineSyncCompletedRowRevision_(row) {
  return 'completed:' + _offlineSyncDigest_(row.map(value =>
    value instanceof Date ? value.toISOString() : value == null ? '' : value));
}

function _offlineSyncCompletedReceipt_(ss, actor, op, receipts) {
  const grid = getRequiredSheet_(ss, APP_SHEETS.LOG_FLIGHTS, 'completed offline receipt').getDataRange().getValues();
  const rows = grid.slice(1).filter(row => String(row[LOG_FLIGHT_COL.FLIGHT_ID] || '').trim().toUpperCase() ===
    String(op.flightLegId || '').toUpperCase());
  if (receipts.length !== 1 || !_offlineSyncReceiptMatches_(receipts[0], op, actor) ||
      rows.length !== 1 || String(rows[0][LOG_FLIGHT_COL.FLIGHT_ID]) !== op.flightLegId ||
      _offlineSyncCompletedRowRevision_(rows[0]) !== receipts[0][4]) {
    return { status: 'conflict', error: 'Completed flight or receipt no longer matches; review is required.' };
  }
  return { status: 'persisted', operationId: op.id, flightLegId: op.flightLegId,
    revision: receipts[0][4], duplicate: true };
}

function _offlineSyncSubmitCompleted_(ss, actor, op) {
  const reject = (status, error) => ({ status, error });
  if (!op || !/^[a-zA-Z0-9_-]{16,100}$/.test(op.id || '') ||
      op.method !== 'submitCompletedOfflineFlight' || op.missionCreationId ||
      !Array.isArray(op.args) || op.args.length !== 1 ||
      !Number.isFinite(Date.parse(op.queuedAt)) ||
      op.actorKey !== _offlineSyncDigest_([ss.getId(), actor.email])) {
    return reject('rejected', 'Invalid completed flight operation or account binding.');
  }
  const id = String(op.flightLegId || '');
  const match = id.match(/^(OFL\d{6}-(?:[a-f0-9]{32}|\d{5}))-01$/);
  if (!match) return reject('rejected', 'Invalid offline flight identity.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return reject('retry', 'Another update is in progress.');
  try {
    const ledger = _offlineSyncLedger_(ss);
    const receipts = ledger.rows.filter(row => row[0] === op.id);
    if (receipts.length) return _offlineSyncCompletedReceipt_(ss, actor, op, receipts);
    const sheet = getRequiredSheet_(ss, APP_SHEETS.LOG_FLIGHTS, 'completed offline flight');
    const grid = sheet.getDataRange().getValues();
    const headers = (grid[0] || []).map(value => String(value || '').trim().toUpperCase().replace(/\s+/g, '_'));
    const aliases = { ACFT: ['AIRCRAFT'], DIST: ['DISTANCE_NM'], OIL: ['OIL_ADDED'], VOLTS: ['BATTERY_VOLTS'],
      NUM_LDGS: ['NUMBER_LDGS'], NUM_TOUCH_AND_GOS: ['NUMBER_TOUCH_AND_GOS'], ON_BLOCKS: ['BRAKES_APPLIED', 'ON_BLOCKS'] };
    Object.keys(LOG_FLIGHT_COL).forEach(key => {
      if (!(aliases[key] || [key]).includes(headers[LOG_FLIGHT_COL[key]])) {
        throw new Error('Unexpected LOG_FLIGHTS column for ' + key);
      }
    });
    if (grid.slice(1).some(row => String(row[LOG_FLIGHT_COL.FLIGHT_ID] || '').trim().toUpperCase() === id.toUpperCase()) ||
        ledger.rows.some(row => String(row[1] || '').trim().toUpperCase() === id.toUpperCase())) {
      return reject('conflict', 'Flight identity is already in use; review existing records.');
    }
    const body = op.args[0], mission = body?.mission, ack = body?.acknowledgements;
    const briefing = body?.briefing, wb = body?.wb, performance = body?.performance, release = body?.release;
    const events = body?.events, arrival = body?.arrival, debrief = body?.debrief;
    const object = value => value && typeof value === 'object' && !Array.isArray(value);
    if (![body, mission, ack, briefing, wb, performance, release, events, arrival, debrief].every(object) ||
        !Object.keys(wb).length || !Object.keys(performance).length || !Object.keys(arrival).length ||
        ack.license !== true || ack.duty !== true || ack.runwayAuthorization !== true) {
      return reject('rejected', 'Mission, acknowledgements and complete flight evidence are required.');
    }
    const date = String(mission.date || '');
    const day = new Date(date + 'T00:00:00Z');
    const reg = String(mission.acft || '').trim().toUpperCase();
    const pilot = String(mission.pilot || '').trim(), copilot = String(mission.copilot || '').trim();
    const route = Array.isArray(mission.route) ? mission.route : [];
    if (!/^\d{4}-\d\d-\d\d$/.test(date) || !Number.isFinite(day.getTime()) ||
        day.toISOString().slice(0, 10) !== date || date.replace(/-/g, '').slice(2) !== id.slice(3, 9) ||
        !reg || _flightCrewUnassigned_(pilot) || route.length < 2 ||
        route.some(fix => typeof fix !== 'string' || !fix.trim()) ||
        (mission.flightLegId && mission.flightLegId !== id) ||
        briefing.flightLegId !== id || wb.flightId !== id || release.flightLegId !== id ||
        arrival.flightLegId !== id || debrief.flightLegId !== id) {
      return reject('rejected', 'Flight identity, date, crew, aircraft or route is invalid.');
    }
    const crew = _flightCrewResolve_(ss, { copilot }, pilot);
    if (crew.members.some(member => !member.registered) ||
        !crew.members.some(member => _flightCrewSame_(member.name, actor.staffName) || _flightCrewSame_(member.email, actor.email))) {
      return reject('rejected', 'The authenticated actor must be registered and assigned to the flight.');
    }
    const aircraft = _offlinePackageTable_(ss, APP_SHEETS.AIRCRAFT, ['REGISTRATION']);
    const regCol = aircraft.headers.indexOf('REGISTRATION');
    if (aircraft.rows.filter(row => String(row[regCol] || '').trim().toUpperCase() === reg).length !== 1) {
      return reject('rejected', 'Expected one registered aircraft.');
    }
    const numeric = value => value !== '' && value != null && Number.isFinite(Number(value)) && Number(value) >= 0;
    if (!numeric(release.riskTotal) || !numeric(arrival.riskTotal) ||
        !object(release.runwaySnapshot) || !object(release.wbSnapshot) || !object(arrival.arrivalJson) ||
        (body.takeoffRoll != null && !object(body.takeoffRoll))) {
      return reject('rejected', 'Recorded release, arrival risk and runway evidence are required.');
    }
    const perf = performance.lastPerformanceResult;
    if (wb.isSafe !== true || !numeric(wb.grossWeight) || Number(wb.grossWeight) <= 0 ||
        !numeric(wb.cgPosition) || !object(wb.seats) || !Array.isArray(wb.items) ||
        !object(perf) || perf.success !== true || perf.blocking !== false ||
        !numeric(perf.takeoffRollM) || !numeric(perf.landingRollM) || performance.flightId !== id) {
      return reject('rejected', 'Recorded safe W&B and nonblocking performance results are required.');
    }
    const eventKeys = ['brakesRelease', 'airborne', 'landed', 'brakesApplied'];
    const clockPattern = /^(?:[01]\d|2[0-3]):[0-5]\d$/;
    const isoPattern = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3})?Z$/;
    const clocks = eventKeys.map(key => events[key]);
    const iso = clocks.every(value => typeof value === 'string' && isoPattern.test(value) && Number.isFinite(Date.parse(value)));
    const clockOnly = clocks.every(value => typeof value === 'string' && clockPattern.test(value));
    if ((!iso && !clockOnly) || typeof events.debriefAt !== 'string' ||
        !isoPattern.test(events.debriefAt) || !Number.isFinite(Date.parse(events.debriefAt)) ||
        Date.parse(events.debriefAt) > Date.parse(op.queuedAt)) {
      return reject('rejected', 'Original flight event times and debrief timestamp are required.');
    }
    let minutes;
    if (iso) {
      const millis = clocks.map(value => Date.parse(value));
      if (millis.some((value, i) => i && value < millis[i - 1]) || millis[3] > Date.parse(events.debriefAt)) {
        return reject('rejected', 'Flight event timestamps are out of order.');
      }
      minutes = Math.round((millis[3] - millis[0]) / 60000);
    } else {
      const toMinute = value => Number(value.slice(0, 2)) * 60 + Number(value.slice(3));
      const sequence = clocks.map(toMinute);
      let days = 0;
      for (let i = 1; i < sequence.length; i++) {
        if (sequence[i] < sequence[i - 1] % 1440) days++;
        sequence[i] += days * 1440;
      }
      if (days > 1) return reject('rejected', 'Flight event times are out of order.');
      minutes = sequence[3] - sequence[0];
    }
    if (eventKeys.some(key => debrief[key] && debrief[key] !== (iso ? events[key].slice(11, 16) : events[key]))) {
      return reject('rejected', 'Debrief and flight event times do not match.');
    }
    if (debrief.debriefAt && debrief.debriefAt !== events.debriefAt) {
      return reject('rejected', 'Debrief timestamp does not match the recorded event.');
    }
    if (!numeric(briefing.startTach) || !numeric(briefing.fuelTotal) || !numeric(debrief.endTach) ||
        !numeric(debrief.fuelEnd) || !numeric(debrief.fuelUsed) ||
        Number(debrief.endTach) < Number(briefing.startTach) ||
        !Number.isInteger(Number(debrief.numLdgs)) || Number(debrief.numLdgs) < 1 ||
        !Array.isArray(debrief.landingLog) || !debrief.landingLog.length ||
        debrief.landingLog.some(entry => !object(entry) || !(entry.timeZ || entry.icao || entry.locDesc))) {
      return reject('rejected', 'Completed tach, fuel and landing evidence is required.');
    }
    if (typeof briefing.actualLoadJSON !== 'string' || !briefing.actualLoadJSON) {
      return reject('rejected', 'Original briefing load is required.');
    }
    const briefingLoad = JSON.parse(briefing.actualLoadJSON);
    if (!object(briefingLoad)) throw new Error('Invalid briefing load.');
    const sameName = (value, expected) => !value || _flightCrewSame_(typeof value === 'object' ? value.name : value, expected);
    const sameCrew = value => !value || (object(value) &&
      sameName(value.pic, pilot) && sameName(value.copilot, copilot));
    if (!_flightCrewSame_(briefing.pilot, pilot) || !sameName(briefing.copilot, copilot) ||
        !sameName(briefingLoad.pilot, pilot) || !sameName(briefingLoad.copilot, copilot) ||
        !sameCrew(briefingLoad.crew) || !sameCrew(wb.crew) ||
        briefing.date !== date || String(briefing.acft || '').trim().toUpperCase() !== reg ||
        String(briefing.from || '').trim().toUpperCase() !== route[0].trim().toUpperCase() ||
        String(briefing.to || '').trim().toUpperCase() !== route[route.length - 1].trim().toUpperCase()) {
      return reject('rejected', 'Flight briefing or W&B identity does not match the mission.');
    }
    const occupants = Object.values(wb.seats).filter(seat => seat && seat.status === 'installed' && seat.passenger);
    if (!object(wb.crew) || !_flightCrewSame_(wb.crew.pic, pilot) ||
        _flightCrewKey_(wb.crew.copilot) !== _flightCrewKey_(copilot) ||
        !Array.isArray(wb.crew.members) || wb.crew.members.length !== crew.members.length ||
        !crew.members.every(member => wb.crew.members.filter(candidate => candidate &&
          _flightCrewSame_(candidate.name, member.name) && candidate.role === member.role).length === 1) ||
        new Set(occupants.map(seat => _flightCrewKey_(seat.passenger.name))).size !== occupants.length ||
        !crew.members.every(member => occupants.some(seat => _flightCrewSame_(seat.passenger.name, member.name))) ||
        occupants.some(seat => !numeric(seat.passenger.actualWeight) || Number(seat.passenger.actualWeight) <= 0 ||
          seat.passenger.verified !== true)) {
      return reject('rejected', 'Recorded W&B crew seating and verified occupant weights are required.');
    }
    const training = debrief.trainingDebrief;
    if (training && (!object(training) ||
        [training.traineeName, training.instructorName].some(name => name &&
          !crew.members.some(member => _flightCrewSame_(member.name, name))) ||
        (training.traineeName && training.instructorName && _flightCrewSame_(training.traineeName, training.instructorName)))) {
      return reject('rejected', 'Training identities do not match the recorded crew.');
    }
    const runway = release.runwaySnapshot, wbSnapshot = release.wbSnapshot, takeoffRoll = body.takeoffRoll;
    const load = { ...briefingLoad, pilot, copilot, crew: wb.crew, wb, performance,
      release, runwaySnapshot: runway, wbSnapshot, arrival: arrival.arrivalJson,
      offlineFlight: { version: 1, mission, acknowledgements: ack, events, release, arrival,
        briefing, debrief, ...(takeoffRoll ? { takeoffRoll } : {}),
        ...(Array.isArray(body.recordedOperations) ? { recordedOperations: body.recordedOperations } : {}),
        submissionOperationId: op.id, actor: actor.email },
      debrief: { ...debrief, debriefAt: events.debriefAt } };
    const numericRunwayFields = {
      runwayLengthM: 'runwayLengthM', runwayWidthM: 'runwayWidthM', officialRunwayLengthM: 'officialRunwayLengthM',
      officialRunwayWidthM: 'officialRunwayWidthM', elevationFt: 'elevationFt', slopePct: 'slopePct',
      cutdownAreaM: 'cutdownAreaM', heading: 'heading', windDir: 'windDir', windSpd: 'windSpd', tempC: 'tempC',
      flaps: 'flaps', humidity: 'humidity', headTailKts: 'headTailKts', crosswindKts: 'crosswindKts',
      calcToRoll: 'takeoffRollM', landingRollM: 'landingRollM', combinedRollM: 'rollStopM',
      abortPointM: 'abortPointM', vrDistM: 'vrDistM', mapDistM: 'mapDistM',
      densityAltitudeFt: 'densityAltitudeFt', pressureAltitudeFt: 'pressureAltitudeFt', isaDeviationC: 'isaDeviationC'
    };
    Object.keys(numericRunwayFields).forEach(key => {
      const value = runway[numericRunwayFields[key]];
      if (value != null && value !== '' && Number.isFinite(Number(value))) load[key] = Number(value);
    });
    const qnh = runway.qnhHpa != null ? runway.qnhHpa : runway.qnh;
    if (qnh != null && qnh !== '' && Number.isFinite(Number(qnh))) load.qnhHpa = Number(qnh);
    ['runwayIdent', 'fromIcao', 'surface', 'surfaceCondition'].forEach(key => {
      if (typeof runway[key] === 'string') load[key] = runway[key].trim();
    });
    if (load.surfaceCondition) {
      load.surfaceCondition = load.surfaceCondition.toUpperCase();
      load.wet = load.surfaceCondition === 'WET';
    }
    if (typeof runway.blocking === 'boolean') load.blocking = runway.blocking;
    if (Array.isArray(runway.warnings)) load.warnings = runway.warnings;
    if (numeric(wbSnapshot.weightKg) && Number(wbSnapshot.weightKg) > 0) load.weightKg = Number(wbSnapshot.weightKg);
    if (numeric(wbSnapshot.cgIn) && Number(wbSnapshot.cgIn) > 0) load.cgIn = Number(wbSnapshot.cgIn);
    if (arrival.arrivalJson.savedAt) load.arrivalSavedAt = arrival.arrivalJson.savedAt;
    if (iso) load.releasedAt = events.brakesRelease;
    let rollDistance = null;
    if (takeoffRoll) {
      if (numeric(takeoffRoll.distanceAtVrM)) rollDistance = Math.round(Number(takeoffRoll.distanceAtVrM));
      else if (numeric(takeoffRoll.distanceAtVrNm)) rollDistance = Math.round(Number(takeoffRoll.distanceAtVrNm) * 1852);
      load.takeoffRoll = takeoffRoll;
      if (takeoffRoll.capturedAt) load.takeoffRollSavedAt = takeoffRoll.capturedAt;
      if (rollDistance != null) { load.actualToRollM = rollDistance; load.vrDistM = rollDistance; }
    }
    const serialized = JSON.stringify(load);
    const row = new Array(headers.length).fill('');
    const put = (key, value) => { row[LOG_FLIGHT_COL[key]] = value == null ? '' : value; };
    put('FLIGHT_ID', id); put('DATE', date); put('PILOT', pilot); put('ACFT', reg);
    put('FROM', route[0].trim().toUpperCase()); put('TO', route[route.length - 1].trim().toUpperCase());
    put('DIST', briefing.totalDist == null ? '' : briefing.totalDist);
    put('START_TACH', Number(briefing.startTach)); put('END_TACH', Number(debrief.endTach));
    put('TOTAL_TIME', String(Math.floor(minutes / 60)).padStart(2, '0') + ':' + String(minutes % 60).padStart(2, '0'));
    put('FUEL_START', Number(briefing.fuelTotal)); put('FUEL_END', Number(debrief.fuelEnd));
    put('FUEL_USED', Number(debrief.fuelUsed)); put('OIL', briefing.oil); put('VOLTS', briefing.volts);
    put('SQUAWKS', String(debrief.squawks || '')); put('TO_RISK_MATRIX', Number(release.riskTotal));
    for (const [column, key] of [['BRAKES_RELEASE', 'brakesRelease'], ['AIRBORNE', 'airborne'],
      ['LANDED', 'landed'], ['BRAKES_APPLIED', 'brakesApplied']]) put(column, iso ? events[key].slice(11, 16) : events[key]);
    put('ACTUAL_LOAD_JSON', serialized); put('LANDING_RISK_MATRIX', Number(arrival.riskTotal));
    put('NUM_LDGS', Number(debrief.numLdgs)); put('ACTUAL_TO_ROLL', rollDistance);
    put('NUM_TOUCH_AND_GOS', Number(debrief.numTouchAndGos || 0));
    const revision = _offlineSyncCompletedRowRevision_(row);
    const state = { version: 1, eventAt: events.debriefAt, sourceQueuedAt: op.queuedAt,
      items: [{ key: 'completed_flight_downstream_effects', status: 'pending',
        detail: 'Downstream effects and notifications require a future verified implementation.' }] };
    const args = JSON.stringify(op.args);
    if (args.length > 49000 || serialized.length > 49000) throw new Error('Completed flight evidence exceeds the ledger cell limit.');
    const sync = _offlineSyncStage_(ss, null, new Date(events.debriefAt));
    sync.ss.getSheetByName(APP_SHEETS.LOG_FLIGHTS).appendRow(row);
    _offlineSyncAddMetadata_(sync.requests, op.id);
    _offlineSyncAddMetadata_(sync.requests, 'completed-flight:' + id.toUpperCase());
    const values = [op.id, id, actor.email, _offlineSyncRequestDigest_(op), revision,
      new Date().toISOString(), op.method, 'NEEDS_REVIEW', JSON.stringify(state), args];
    sync.requests.push({ appendCells: { sheetId: ledger.sheet.getSheetId(),
      rows: [{ values: values.map(value => _offlineSyncCell_(value)) }], fields: 'userEnteredValue' } });
    try { Sheets.Spreadsheets.batchUpdate({ requests: sync.requests }, ss.getId()); }
    catch (error) {
      console.warn('Completed offline flight batch was not confirmed:', op.id, error.message);
      return reject('retry', 'Commit was not confirmed. Retry the identical operation.');
    }
    return { status: 'persisted', operationId: op.id, flightLegId: id, revision, duplicate: false, effects: state };
  } catch (error) {
    console.warn('Completed offline flight rejected:', op.id, error.message);
    return reject('rejected', error.message);
  } finally { lock.releaseLock(); }
}

function _offlineSyncReconcileEffects_(ss, actor, request) {
  const fail = error => ({ status: 'review_required', error });
  if (PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_FLIGHT_SYNC') !== '1') {
    return fail('Offline flight synchronization is disabled.');
  }
  if (!request || !/^[a-zA-Z0-9_-]{16,100}$/.test(request.operationId || '')) return fail('A valid operation ID is required.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { status: 'retry', error: 'Another update is in progress.' };
  try {
    const ledger = _offlineSyncLedger_(ss);
    const matches = ledger.rows.map((row, i) => ({ row, i })).filter(item => item.row[0] === request.operationId);
    if (matches.length !== 1 || matches[0].row[2] !== actor.email) return fail('Exactly one receipt for this authenticated actor is required.');
    const { row, i } = matches[0];
    if (!row[3] || !row[4] || !row[5] || !Number.isFinite(new Date(row[5]).getTime())) {
      return fail('A complete original committed receipt is required.');
    }
    if (!['recordDebriefLog', 'submitRunwayApprovalRequest', 'logFuelChange'].includes(row[6])) {
      return fail('No eligible Phase 4A database effects. Historical notifications will not be sent.');
    }
    let previous = JSON.parse(row[8]);
    const recoverStudentDuty = previous?.version === 1 && row[6] === 'recordDebriefLog' &&
      previous.items.some(item => item.key === 'student_duty' && item.status === 'not_applicable');
    if (previous?.version === 1 && previous.items.every(item => item.key.startsWith('notification_') ||
          ['completed', 'not_applicable', 'review_required'].includes(item.status)) &&
        previous.items.every(item => item.status !== 'review_required' || item.key === 'external_notifications' ||
          item.key.startsWith('notification_')) && !recoverStudentDuty) {
      return { status: 'completed', operationId: row[0], effects: previous, duplicate: true };
    }
    const args = JSON.parse(row[9]);
    if (!Array.isArray(args)) return fail('Original arguments are missing.');
    const leg = row[1] ? _offlineSyncLeg_(ss, actor, row[1]) : null;
    if (leg && (!leg.missionCreationId || leg.index < 0)) return fail('Committed flight and immutable mission identity are required.');
    const flightRow = leg && leg.grid[leg.index];
    const load = flightRow ? JSON.parse(flightRow[LOG_FLIGHT_COL.ACTUAL_LOAD_JSON] || '{}') : {};
    const eventAt = previous?.version === 1 ? previous.eventAt :
      row[6] === 'recordDebriefLog' ? load.debrief?.debriefAt : '';
    if (!eventAt || !Number.isFinite(new Date(eventAt).getTime())) return fail('Original event timestamp is unavailable; manual review required.');
    const op = { id: row[0], flightLegId: row[1], method: row[6], args, queuedAt: eventAt,
      missionCreationId: previous?.version === 1 ? previous.missionCreationId : leg?.missionCreationId || '' };
    if ((leg && op.missionCreationId !== leg.missionCreationId) || !_offlineSyncReceiptMatches_(row, op, actor)) {
      return fail('Original receipt fingerprint or mission creation identity could not be verified.');
    }
    if (op.method === 'recordDebriefLog') {
      const body = args[0];
      if (_offlineSyncRevision_(actor, leg) !== row[4]) return fail('Committed flight or assignment revision changed; review is required.');
      if (body.flightLegId !== op.flightLegId || load.debrief?.debriefAt !== eventAt) {
        return fail('Committed debrief identity/timestamp no longer matches.');
      }
      const fields = { endTach: 'END_TACH', fuelEnd: 'FUEL_END', fuelUsed: 'FUEL_USED',
        airborne: 'AIRBORNE', landed: 'LANDED', brakesRelease: 'BRAKES_RELEASE', brakesApplied: 'BRAKES_APPLIED' };
      for (const [key, column] of Object.entries(fields)) {
        if (body[key] == null || body[key] === '') continue;
        const saved = flightRow[LOG_FLIGHT_COL[column]];
        if (['endTach', 'fuelEnd', 'fuelUsed'].includes(key) ? saved === '' || Number(saved) !== Number(body[key])
          : String(saved) !== String(body[key])) return fail('Committed flight differs: ' + key);
      }
      const squawks = String(body.squawks || '').split(/[\n,;]+/).map(s => s.trim()).filter(Boolean).join(', ');
      if (String(flightRow[LOG_FLIGHT_COL.SQUAWKS] || '') !== squawks ||
          _offlineSyncCanonical_(load.debrief.trainingDebrief || null) !== _offlineSyncCanonical_(body.trainingDebrief || null)) {
        return fail('Committed maintenance/training payload differs.');
      }
    }
    const evidence = _offlineSyncDigest_([row, leg ? _offlineSyncRevision_(actor, leg) : null]);
    if (request.authorized !== true) return { status: 'verified', operationId: row[0], evidence };
    if (request.evidence !== evidence) return fail('Receipt or flight changed after verification. Verify again.');
    if (recoverStudentDuty && _flightCrewForRow_(ss, flightRow).members.some(member => member.student)) {
      previous = { ...previous, items: previous.items.filter(item => item.key !== 'student_duty') };
    }
    const sync = _offlineSyncStage_(ss, leg, new Date(eventAt));
    if (flightRow) sync.debrief = { flightRow, payload: args[0] };
    const effects = _offlineSyncEffects_(sync, actor, op, previous);
    const values = [_offlineSyncEffectStatus_(effects), JSON.stringify(effects)];
    if (sync.requests.length) {
      const recoveryId = row[0] + ':effects:' + _offlineSyncDigest_(row[8]);
      _offlineSyncAddMetadata_(sync.requests, recoveryId);
    }
    sync.requests.push({ updateCells: { start: { sheetId: ledger.sheet.getSheetId(), rowIndex: i + 1, columnIndex: 7 },
      rows: [{ values: values.map(value => _offlineSyncCell_(value)) }], fields: 'userEnteredValue' } });
    try { Sheets.Spreadsheets.batchUpdate({ requests: sync.requests }, ss.getId()); }
    catch (error) {
      console.warn('Effect reconciliation batch was not confirmed:', row[0], error.message);
      return { status: 'retry', error: 'Effects were not confirmed. Reverify before retrying; original receipt is preserved.' };
    }
    const unfinished = effects.items.filter(item => item.key !== 'external_notifications' && !item.key.startsWith('notification_') &&
      !['completed', 'not_applicable'].includes(item.status));
    return { status: unfinished.length ? 'review_required' : 'completed', operationId: row[0], effects,
      ...(unfinished.length ? { error: unfinished.map(item => item.key + ': ' + item.status + (item.detail ? ' - ' + item.detail : '')).join('; ') } : {}) };
  } catch (error) {
    console.warn('Deferred database effect reconciliation stopped:', request.operationId, error.message);
    return fail(error.message);
  } finally { lock.releaseLock(); }
}

function _offlineSyncAddMetadata_(requests, operationId) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, operationId, Utilities.Charset.UTF_8);
  const metadataId = (((bytes[0] & 127) * 16777216 + (bytes[1] & 255) * 65536 +
    (bytes[2] & 255) * 256 + (bytes[3] & 255)) || 1);
  requests.push({ createDeveloperMetadata: { developerMetadata: { metadataId,
    metadataKey: 'offline_flight_operation', metadataValue: operationId, visibility: 'DOCUMENT', location: { spreadsheet: true } } } });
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
  const missionRows = dispatch.rows.filter(row => text(row[DISPATCH_COL.MISSION_ID]) === missionId);
  let verifiedOfflineDraft = false;
  if (/^OFL\d{6}-(?:[a-f0-9]{32}|\d{5})-01$/.test(id) &&
      missionRows.length === 1 && norm(leg[DISPATCH_COL.STATUS]) === 'draft_offline') {
    let raw;
    try { raw = JSON.parse(text(leg[DISPATCH_COL.RAW_DATA])); }
    catch (error) { throw new Error('Offline creation evidence is unreadable.'); }
    const ack = raw?.offlineAcknowledgements;
    const receipts = _offlineSyncLedger_(ss).rows.filter(row => row[0] === raw?.offlineCreationOperationId);
    verifiedOfflineDraft = !!raw?.missionCreationId && ack?.license === true && ack?.duty === true &&
      ack?.runwayAuthorization === true && receipts.length === 1 && receipts[0][1] === id &&
      receipts[0][2] === actor.email && receipts[0][6] === 'createOfflineFlight' &&
      !!receipts[0][3] && String(receipts[0][4] || '').startsWith('creation:') &&
      receipts[0][9] === raw.missionCreationId && missionIdFromFlightLeg_(id) === missionId;
  }
  if (!missionId || !(verifiedOfflineDraft || missionRows.every(row => allowed.includes(norm(row[DISPATCH_COL.STATUS]))))) {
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
  const missionCreationId = _missionCreationIdFromRows_(missionRows);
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

function _offlineSyncCreationReceipt_(ss, actor, op, receipts) {
  const missionId = missionIdFromFlightLeg_(op.flightLegId);
  const dispatch = _offlinePackageTable_(ss, APP_SHEETS.DISPATCH, ['FLIGHT_ID', 'MISSION_ID', 'RAW_DATA']);
  const matches = dispatch.rows.filter(row => String(row[DISPATCH_COL.MISSION_ID] || '').trim() === missionId);
  if (receipts.length !== 1 || !_offlineSyncReceiptMatches_(receipts[0], op, actor) ||
      matches.length !== 1 || String(matches[0][DISPATCH_COL.FLIGHT_ID]) !== op.flightLegId) {
    return { status: 'conflict', error: 'Creation receipt or mission identity does not match.' };
  }
  let raw;
  try { raw = JSON.parse(String(matches[0][DISPATCH_COL.RAW_DATA] || '{}')); }
  catch (error) { return { status: 'conflict', error: 'Created mission identity is unreadable.' }; }
  if (!raw.missionCreationId || raw.missionCreationId !== receipts[0][9]) {
    return { status: 'conflict', error: 'Created mission has been replaced or altered.' };
  }
  return { status: 'persisted', operationId: op.id, missionId, flightLegId: op.flightLegId,
    missionCreationId: raw.missionCreationId, revision: receipts[0][4], duplicate: true };
}

function _offlineSyncCreateFlight_(ss, actor, op) {
  const reject = (status, error) => ({ status, error });
  if (!op || !/^[a-zA-Z0-9_-]{16,100}$/.test(op.id || '') || op.method !== 'createOfflineFlight' ||
      !Array.isArray(op.args) || op.args.length !== 1 || !Number.isFinite(new Date(op.queuedAt).getTime()) ||
      op.missionCreationId || op.actorKey !== _offlineSyncDigest_([ss.getId(), actor.email])) {
    return reject('rejected', 'Invalid creation operation or account binding.');
  }
  const request = op.args[0], data = request?.mission, acknowledgements = request?.acknowledgements;
  const id = String(op.flightLegId || '');
  const match = id.match(/^(OFL\d{6}-(?:[a-f0-9]{32}|\d{5}))-(01)$/);
  if (!match || !data || !Array.isArray(data.legs) || data.legs.length !== 1 ||
      data.legs[0]?.flightLegId !== id || String(data.type || '') !== 'Offline Flight' ||
      !acknowledgements || acknowledgements.license !== true ||
      acknowledgements.duty !== true || acknowledgements.runwayAuthorization !== true) {
    return reject('rejected', 'Invalid offline flight identity, mission, or required acknowledgements.');
  }
  const missionId = match[1];
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return reject('retry', 'Another update is in progress.');
  try {
    const ledger = _offlineSyncLedger_(ss);
    const receipts = ledger.rows.filter(row => row[0] === op.id);
    const columns = ['FLIGHT_ID', 'MISSION_ID', 'DATE', 'AIRCRAFT', 'PILOT', 'COPILOT',
      'ROUTE', 'FLIGHT_TIME', 'TYPE', 'RAW_DATA', 'NOTES', 'STATUS'];
    const dispatch = _offlinePackageTable_(ss, APP_SHEETS.DISPATCH, columns);
    columns.forEach(key => {
      if (dispatch.headers[DISPATCH_COL[key]] !== key) throw new Error('Unexpected Dispatch column for ' + key);
    });
    const matching = dispatch.rows.filter(row => String(row[DISPATCH_COL.MISSION_ID] || '').trim().toUpperCase() === missionId.toUpperCase());
    if (receipts.length) {
      return _offlineSyncCreationReceipt_(ss, actor, op, receipts);
    }
    const flightLog = ss.getSheetByName(APP_SHEETS.LOG_FLIGHTS);
    if (!flightLog || String(flightLog.getDataRange().getValues()[0]?.[LOG_FLIGHT_COL.FLIGHT_ID] || '').trim().toUpperCase() !== 'FLIGHT_ID') {
      return reject('rejected', 'Missing or invalid flight-log identity column.');
    }
    if (matching.length || dispatch.rows.some(row => String(row[DISPATCH_COL.FLIGHT_ID] || '').trim().toUpperCase() === id.toUpperCase()) ||
        [..._missionIdsInUse_(ss)].some(existing => existing.toUpperCase() === missionId.toUpperCase())) {
      return reject('conflict', 'Offline flight identity is already in use.');
    }
    try {
      validateMissionPayload_(data);
      const date = String(data.date || '');
      const parsedDate = new Date(date + 'T00:00:00Z');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !Number.isFinite(parsedDate.getTime()) ||
          parsedDate.toISOString().slice(0, 10) !== date ||
          String(data.date).replace(/-/g, '').slice(2) !== missionId.slice(3, 9)) {
        throw new Error('Offline flight date does not match its identity.');
      }
      const crew = _flightCrewResolve_(ss, { pilot: data.pilot, copilot: data.copilot || '' }, data.pilot);
      if (crew.members.some(member => !member.registered || !(member.plannedWeight > 0)) ||
          !crew.members.some(member => [actor.staffName, actor.email].some(name => _flightCrewSame_(member.name, name) ||
            _flightCrewSame_(member.email, name)))) throw new Error('Assigned registered crew and the authenticated account must match.');
      const type = _supervisorAircraftTypeFromRegistration_(data.acft, ss);
      if (!type) throw new Error('Aircraft type is unavailable.');
      const authSheet = ss.getSheetByName(APP_SHEETS.PILOT_AUTHORIZATIONS || 'DB_Pilot_Authorizations');
      if (!authSheet) throw new Error('Pilot aircraft authorizations are unavailable.');
      const rows = authSheet.getDataRange().getValues(), headers = rows[0] || [];
      const authorized = rows.slice(1).some((row, i) => {
        const record = _pilotAuthorizationRecordFromRow_(headers, row, i + 2);
        return _pilotAuthMatchesPerson_(record, '', crew.pic.toUpperCase()) &&
          _toolsCanonicalAircraftType_(record.aircraftType).toUpperCase() === _toolsCanonicalAircraftType_(type).toUpperCase() &&
          ['OPERATIONAL', 'INSTRUCTOR'].includes(String(record.role || '').trim().toUpperCase()) &&
          record.isActive && (!record.expiryDate || record.expiryDate >= data.date);
      });
      if (!authorized) throw new Error('Pilot is not authorized for this aircraft.');
      const cvaPolicy = _enforceMissionCvaSchedulingPolicy_(ss,
        { acft: data.acft, date: data.date, pilot: crew.pic, copilot: crew.copilot }, missionId, data);
      const leg = { ...data.legs[0], crew };
      const from = String(leg.from || '').trim().toUpperCase(), to = String(leg.to || '').trim().toUpperCase();
      const route = Array.isArray(leg.waypoints) && leg.waypoints.length ? leg.waypoints
        : String(leg.route || '').replace(/[→>]/g, ',').split(/[\n\r,;\/|]+/);
      let tokens = route.map(value => String(value || '').trim().toUpperCase()).filter(Boolean);
      if (!tokens.length || tokens[0] !== from) tokens.unshift(from);
      if (tokens[tokens.length - 1] !== to) tokens.push(to);
      tokens = tokens.filter((value, index) => !index || value !== tokens[index - 1]);
      const creationId = Utilities.getUuid();
      const normalizedLeg = { ...leg, from, to, route: tokens.join(','), waypoints: tokens,
        pax: (Array.isArray(leg.pax) ? leg.pax : []).filter(person =>
          !crew.members.some(member => _flightCrewSame_(member.name, person.name))) };
      const raw = { missionCreationId: creationId, offlineCreationOperationId: op.id,
        offlineAcknowledgements: acknowledgements, legs: [{ ...normalizedLeg, missionTime: data.time || '08:00',
          meta: { time: data.time || '08:00', type: data.type, training: data.training || null, cvaPolicy } }],
        time: data.time || '08:00', type: data.type, training: data.training || null, cvaPolicy,
        missionMeta: { cvaPolicy } };
      const sync = _offlineSyncStage_(ss, null, new Date(op.queuedAt));
      const sheet = sync.ss.getSheetByName(APP_SHEETS.DISPATCH);
      if (!sheet) throw new Error('Missing DB_Dispatch.');
      sheet.appendRow([id, missionId, data.date, data.acft, crew.pic, crew.copilot, tokens.join(','),
        leg.time, data.type, JSON.stringify(raw), String(data.notes || ''), 'DRAFT_OFFLINE']);
      const revision = 'creation:' + _offlineSyncRequestDigest_(op);
      const values = [op.id, id, actor.email, _offlineSyncRequestDigest_(op), revision,
        new Date().toISOString(), op.method, '', '', creationId];
      _offlineSyncAddMetadata_(sync.requests, op.id);
      sync.requests.push({ appendCells: { sheetId: ledger.sheet.getSheetId(),
        rows: [{ values: values.map(value => _offlineSyncCell_(value)) }], fields: 'userEnteredValue' } });
      try { Sheets.Spreadsheets.batchUpdate({ requests: sync.requests }, ss.getId()); }
      catch (error) { return reject('retry', 'Creation was not confirmed. Retry the identical operation.'); }
      try { invalidateScheduledMissionsCache_(); }
      catch (error) { console.warn('Flight created; Dispatch cache invalidation failed:', error.message); }
      return { status: 'persisted', operationId: op.id, missionId, flightLegId: id,
        missionCreationId: creationId, revision, duplicate: false };
    } catch (error) { return reject('rejected', error.message); }
  } finally { lock.releaseLock(); }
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
    .filter(row => row[2] === actor.email && row[7])
    .map(row => ({ operationId: row[0], flightLegId: row[1], method: row[6], status: row[7],
      effects: _offlineSyncEffectReport_(JSON.parse(row[8])) }));
}

function _offlineSyncEffectReport_(saved) {
  if (saved && saved.version === 1) return saved;
  const keys = {
    'Aircraft maintenance and tach': ['aircraft_tach', 'maintenance_discrepancies'],
    'Duty records': ['student_duty'],
    'Training records and lesson evaluation': ['training_checkouts', 'training_evaluation'],
    'Runway approval': ['runway_approval_request'], 'Fuel inventory': ['fuel_inventory']
  };
  return { version: 0, items: (Array.isArray(saved) ? saved : []).flatMap(label =>
    (keys[label] || ['external_notifications']).map(key => ({
      key, status: key === 'external_notifications' ? 'review_required' : 'pending',
      detail: key === 'external_notifications' ? 'Deferred external delivery is outside Phase 4A.' : 'Original receipt and flight verification required.'
    }))) };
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
  const tables = new Map();
  if (leg) {
    tables.set(APP_SHEETS.LOG_FLIGHTS, { sheet: leg.sheet, grid: leg.grid });
    tables.set(APP_SHEETS.DISPATCH, { sheet: ss.getSheetByName(APP_SHEETS.DISPATCH), grid: leg.dispatchGrid });
  }
  const requests = [];
  const zone = ss.getSpreadsheetTimeZone();
  const allowed = [APP_SHEETS.LOG_FLIGHTS, APP_SHEETS.DISPATCH, APP_SHEETS.AIRCRAFT, APP_SHEETS.AUDIT,
    APP_SHEETS.DUTY_LOG, APP_SHEETS.PILOTS, APP_SHEETS.CHECKS, APP_SHEETS.FLIGHT_LESSON_EVALS || 'DB_Flight_Lesson_Evals',
    APP_SHEETS.FUEL_LOGS, APP_SHEETS.FUEL_CACHES, APP_SHEETS.TRANSACTIONS, 'RUNWAY_WALKTHROUGH_LOG'];
  const ensureSize = (sheet, rows, columns) => {
    [['ROWS', rows, sheet.getMaxRows ? sheet.getMaxRows() : Infinity],
      ['COLUMNS', columns, sheet.getMaxColumns ? sheet.getMaxColumns() : Infinity]].forEach(([dimension, required, size]) => {
      const staged = requests.reduce((sum, request) => sum + (request.appendDimension?.sheetId === sheet.getSheetId() &&
        request.appendDimension.dimension === dimension ? request.appendDimension.length : 0), 0);
      if (required > size + staged) requests.push({ appendDimension: {
        sheetId: sheet.getSheetId(), dimension, length: required - size - staged } });
    });
  };
  const stage = ({ sheet, grid }) => ({
    getSheetId: () => sheet.getSheetId(),
    getLastRow: () => grid.length,
    getLastColumn: () => Math.max(0, ...grid.map(row => row.length)),
    setFrozenRows() {},
    getDataRange: () => ({ getValues: () => grid.map(row => row.slice()) }),
    appendRow(row) {
      if (leg && sheet === leg.sheet && leg.index >= 0) throw new Error('Unexpected flight-log append.');
      const padded = Array.from({ length: Math.max(grid[0]?.length || 0, row.length) }, (_, index) => row[index] ?? '');
      ensureSize(sheet, grid.length + 1, padded.length);
      const cells = padded.map(value => _offlineSyncCell_(value, zone));
      requests.push({ appendCells: { sheetId: sheet.getSheetId(), rows: [{ values: cells }],
        fields: 'userEnteredValue,userEnteredFormat.numberFormat' } });
      grid.push(padded);
      if (leg && sheet === leg.sheet) leg.index = grid.length - 1;
    },
    getRange(row, col, height = 1, width = 1) {
      const put = (r, c, value) => {
        ensureSize(sheet, r, c);
        while (grid.length < r) grid.push([]);
        while (grid[r - 1].length < c) grid[r - 1].push('');
        if (JSON.stringify(grid[r - 1][c - 1]) === JSON.stringify(value)) return;
        const cell = _offlineSyncCell_(value, zone);
        grid[r - 1][c - 1] = value;
        requests.push({ updateCells: { start: { sheetId: sheet.getSheetId(), rowIndex: r - 1, columnIndex: c - 1 },
          rows: [{ values: [cell] }],
          fields: cell.userEnteredFormat ? 'userEnteredValue,userEnteredFormat.numberFormat' : 'userEnteredValue' } });
      };
      const range = { getValue: () => grid[row - 1]?.[col - 1] ?? '',
        getValues: () => Array.from({ length: height }, (_, r) =>
          Array.from({ length: width }, (_, c) => grid[row + r - 1]?.[col + c - 1] ?? '')),
        setValue: value => put(row, col, value),
        setValues: values => values.forEach((line, r) => line.forEach((value, c) => put(row + r, col + c, value))) };
      ['setFontWeight', 'setBackground', 'setFontColor'].forEach(name => { range[name] = () => range; });
      return range;
    }
  });
  return { at, requests,
    savepoint() {
      const count = requests.length;
      const saved = new Map([...tables].map(([name, entry]) => [name, entry.grid.map(row => row.slice())]));
      return () => {
        requests.splice(count);
        for (const [name, entry] of tables) {
          if (!saved.has(name)) tables.delete(name);
          else entry.grid.splice(0, entry.grid.length, ...saved.get(name));
        }
      };
    },
    ss: { getId: () => ss.getId(), getSpreadsheetTimeZone: () => zone,
      getSheetByName(name) {
        if ([APP_SHEETS.AIRFRAMES, APP_SHEETS.ENVELOPES].includes(name)) {
          const reference = ss.getSheetByName(name);
          return reference ? { getDataRange: () => ({ getValues: () => reference.getDataRange().getValues() }) } : null;
        }
        if (!allowed.includes(name)) throw new Error('Unexpected synchronization sheet: ' + name);
        if (!tables.has(name)) {
          const sheet = ss.getSheetByName(name);
          if (!sheet) return null;
          tables.set(name, { sheet, grid: sheet.getDataRange().getValues() });
        }
        return stage(tables.get(name));
      },
      insertSheet(name) {
        if (![APP_SHEETS.CHECKS, APP_SHEETS.FLIGHT_LESSON_EVALS || 'DB_Flight_Lesson_Evals'].includes(name)) {
          throw new Error('Provision the required development sheet: ' + name);
        }
        if (this.getSheetByName(name)) throw new Error('Sheet already exists: ' + name);
        const sheetId = Math.floor(Math.random() * 1000000000) + 1;
        requests.push({ addSheet: { properties: { sheetId, title: name } } });
        tables.set(name, { sheet: { getSheetId: () => sheetId, getMaxRows: () => 1000, getMaxColumns: () => 26 }, grid: [] });
        return stage(tables.get(name));
      } } };
}

function _offlineSyncEffects_(sync, actor, op, previous) {
  const old = previous && previous.version === 1 ? previous : null;
  const state = { version: 1, eventAt: sync.at.toISOString(),
    sourceQueuedAt: previous?.sourceQueuedAt || op.queuedAt, missionCreationId: op.missionCreationId || '', items: [] };
  if (!previous || previous.notificationPlanVersion === 1) state.notificationPlanVersion = 1;
  const context = { ss: sync.ss, at: sync.at, actor: actor.email, suppressNotifications: true, operationId: op.id };
  const effect = (key, applicable, run) => {
    const saved = old && old.items.find(item => item.key === key);
    if (saved && ['completed', 'not_applicable'].includes(saved.status)) { state.items.push(saved); return; }
    if (!applicable) { state.items.push({ key, status: 'not_applicable' }); return; }
    const rollback = sync.savepoint();
    try {
      const result = run();
      if (result?.success === false || result?.error) throw new Error(result.error || 'Business effect was rejected.');
      state.items.push({ key, status: result?.status || 'completed', ...(result?.detail ? { detail: result.detail } : {}) });
    } catch (error) {
      rollback();
      console.warn('Offline database effect failed:', op.id, key, error.message);
      state.items.push({ key, status: 'failed', detail: error.message });
    }
  };
  const body = op.args[0];
  let maintenanceResult;
  if (op.method === 'recordDebriefLog') {
    const row = sync.debrief.flightRow;
    const flightId = op.flightLegId;
    const training = body.trainingDebrief;
    effect('aircraft_tach', true, () => _debriefUpdateAircraftTach_(sync.ss, row));
    effect('maintenance_discrepancies', !!String(row[LOG_FLIGHT_COL.SQUAWKS] || '').trim(), () => {
      maintenanceResult = _toolsAddDebriefSquawksToAircraft_({ aircraftReg: row[LOG_FLIGHT_COL.ACFT], squawks: row[LOG_FLIGHT_COL.SQUAWKS],
        reportDate: row[LOG_FLIGHT_COL.DATE], tachAtReport: row[LOG_FLIGHT_COL.END_TACH],
        reportedBy: row[LOG_FLIGHT_COL.PILOT], sourceFlightLegId: flightId }, context);
      return maintenanceResult;
    });
    effect('student_duty', true, () => {
      const result = _dutyPersistOnboardAlunoRowsFromFlight_(sync.ss, row, flightId, context);
      if (result.some(item => item?.success === false || item?.error)) throw new Error('Student duty save failed.');
      return { status: result.length ? 'completed' : 'not_applicable' };
    });
    effect('training_checkouts', !!training?.flightResult &&
      !!training?.runwayChecks?.some(item => item?.successful && item?.icao && Number(item?.landings) > 0), () => {
      const identity = _debriefTrainingIdentity_(sync.ss, body, row);
      return _debr8AppendTrainingCheckouts_(sync.ss, flightId, identity.traineeName, identity,
        { ...context, flightDate: safeDateStr(row[LOG_FLIGHT_COL.DATE]) });
    });
    effect('training_evaluation', !!training?.flightResult, () => {
      const identity = _debriefTrainingIdentity_(sync.ss, body, row);
      if (!safeDateStr(row[LOG_FLIGHT_COL.DATE])) throw new Error('Original flight date is required for lesson results.');
      return savePilotLessonEvaluation({ missionId: body.missionId || missionIdFromFlightLeg_(flightId),
        trainingCode: training.trainingCode, pilot: identity.traineeName, aircraft: row[LOG_FLIGHT_COL.ACFT],
        missionDate: safeDateStr(row[LOG_FLIGHT_COL.DATE]), sourceTab: 'TAB8_DEBRIEF',
        result: String(training.flightResult).trim().toUpperCase(), resultAt: sync.at.toISOString() },
      { ...context, preserveNewer: true });
    });
  }
  if (op.method === 'submitRunwayApprovalRequest') {
    effect('runway_approval_request', true, () => submitRunwayApprovalRequest(body, context));
  }
  if (op.method === 'logFuelChange') {
    effect('fuel_inventory', true, () => {
      const result = logFuelChange(op.args[0], op.args[1], op.args[2], op.args[3], op.args[4] || '', context);
      if (result !== true) throw new Error('Fuel inventory did not confirm the change.');
    });
  }
  if (previous) {
    const savedNotifications = _offlineSyncEffectReport_(previous).items.filter(item =>
      item.key === 'external_notifications' || item.key.startsWith('notification_'));
    const unresolvedMaintenance = savedNotifications.find(item => item.key === 'notification_maintenance_email' &&
      item.unavailable && item.autoEligibleAtCreation && item.status === 'review_required');
    if (previous.notificationPlanVersion === 1 && unresolvedMaintenance && maintenanceResult?.added > 0) {
      const replanned = _offlineNotificationPlan_(op, maintenanceResult).find(item => item.key === unresolvedMaintenance.key);
      if (replanned) savedNotifications.splice(savedNotifications.indexOf(unresolvedMaintenance), 1, replanned);
    }
    state.items.push(...savedNotifications);
  } else {
    state.items.push(..._offlineNotificationPlan_(op, maintenanceResult));
  }
  return state;
}

function _offlineSyncEffectStatus_(state) {
  return state.items.some(item => !['completed', 'not_applicable', 'accepted', 'delivered'].includes(item.status)) ? 'NEEDS_REVIEW' : 'COMPLETED';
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
  const effectMethods = ['submitRunwayApprovalRequest', 'sendFlightFollowMessage',
    'sendEnroutePositionReport', 'sendDispatchEmail', 'logFuelChange'];
  const method = Object.prototype.hasOwnProperty.call(methods, op.method) ? methods[op.method] : null;
  const effectMethod = effectMethods.includes(op.method);
  if (!method && !effectMethod) return reject('rejected', 'Action is not supported by flight synchronization.');
  const body = method && op.args[method[0] - 1];
  const id = op.flightLegId;
  const standaloneFuel = op.method === 'logFuelChange' && !id && !op.args[4];
  const at = new Date(op.queuedAt);
  if ((method && (!body || typeof body !== 'object' || Array.isArray(body) || op.args.length !== method[0] ||
      (method[0] === 2 ? op.args[0] : body.flightLegId) !== id)) || !Number.isFinite(at.getTime())) {
    return reject('rejected', 'Invalid flight operation arguments.');
  }
  if (op.method === 'logFuelChange' && (op.args.length < 4 || op.args.length > 5 ||
      typeof op.args[0] !== 'string' || typeof op.args[1] !== 'number' || !Number.isFinite(op.args[1]) || op.args[1] === 0 ||
      !op.args[2] || !op.args[3] || String(op.args[4] || '') !== String(id || ''))) {
    return reject('rejected', 'Invalid fuel transaction arguments.');
  }
  if (op.method === 'submitRunwayApprovalRequest' && (op.args.length !== 1 || !op.args[0] ||
      op.args[0].flightLegId !== id)) return reject('rejected', 'Runway request must identify its flight leg.');
  const hasEffects = effectMethod || op.method === 'recordDebriefLog' ||
    op.method === 'releaseBrakes' && (body.chatMessage || body.webhookUrl);
  const reviewPayload = hasEffects ? JSON.stringify(op.args, (key, value) => key === 'webhookUrl' ? undefined : value) : '';
  if (reviewPayload.length > 49000) return reject('rejected', 'Deferred review payload exceeds the ledger cell limit.');
  const digest = _offlineSyncRequestDigest_(op);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return reject('retry', 'Another update is in progress.');
  try {
    const ledger = _offlineSyncLedger_(ss);
    const existing = ledger.rows.filter(row => row[0] === op.id);
    let leg;
    try { if (!standaloneFuel) leg = _offlineSyncLeg_(ss, actor, id); }
    catch (error) { return reject('conflict', error.message); }
    if (leg && String(op.missionCreationId || '') !== leg.missionCreationId) {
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
    if (!standaloneFuel && (!op.revision || op.revision !== _offlineSyncRevision_(actor, leg))) {
      return reject('conflict', 'Missing baseline or the flight log/assignment changed. Review before resubmitting.');
    }
    if (leg && leg.index < 0 && !['saveMissionToLog', 'submitRunwayApprovalRequest', 'logFuelChange'].includes(op.method)) {
      return reject('conflict', 'The flight log must be created by the original Briefing save first.');
    }
    if (body?.missionId && body.missionId !== leg.missionId) return reject('rejected', 'Mission does not match the flight leg.');
    const sync = _offlineSyncStage_(ss, leg, at);
    sync.missionCreationId = leg ? leg.missionCreationId : '';
    let revision;
    try {
      if (method) {
        const result = method[1](...op.args, sync);
        if (!(result === true || result?.success === true) || result?.missionStatus?.success === false) {
          return reject('rejected', 'Flight log or Dispatch update was rejected.');
        }
      }
      revision = standaloneFuel ? 'fuel:' + digest : _offlineSyncRevision_(actor, leg);
    } catch (error) { return reject('rejected', error.message); }
    const effects = _offlineSyncEffects_(sync, actor, op);
    const values = [op.id, id || '', actor.email, digest, revision, new Date().toISOString(), op.method,
      effects.items.length ? _offlineSyncEffectStatus_(effects) : '', JSON.stringify(effects), reviewPayload];
    // The spreadsheet enforces metadata ID uniqueness even if a timed-out batch later commits.
    _offlineSyncAddMetadata_(sync.requests, op.id);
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
    return { ...acknowledge(revision, false), effects };
  } finally { lock.releaseLock(); }
}
