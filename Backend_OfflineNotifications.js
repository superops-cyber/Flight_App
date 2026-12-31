function _offlineNotificationSettings_() {
  const props = PropertiesService.getScriptProperties();
  const start = String(props.getProperty('OFFLINE_NOTIFICATION_START_AT') || '').trim();
  const startMs = Date.parse(start);
  return {
    enabled: props.getProperty('ENABLE_OFFLINE_NOTIFICATIONS') === '1' &&
      /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{3})?Z$/.test(start) && Number.isFinite(startMs),
    startMs
  };
}

function _offlineNotificationPlan_(op, maintenanceResult) {
  const plans = [];
  const add = (key, sensitive, extra) => plans.push({ key, sensitive, ...(extra || {}) });
  const payload = op.args[0] || {};
  if (op.method === 'sendDispatchEmail') {
    add('notification_dispatch_email', /station passage/i.test(String(payload.subject || '')));
  } else if (op.method === 'sendFlightFollowMessage') {
    add('notification_flight_follow', true);
  } else if (op.method === 'sendEnroutePositionReport') {
    add('notification_enroute_chat', true);
  } else if (op.method === 'releaseBrakes' && (payload.chatMessage || payload.webhookUrl)) {
    add('notification_release_chat', false);
  } else if (op.method === 'recordDebriefLog') {
    add('notification_postflight_email', false);
    if (maintenanceResult && maintenanceResult.added > 0) {
      add('notification_maintenance_email', false, { discrepancyIds: maintenanceResult.ids });
    } else if (maintenanceResult && maintenanceResult.error) {
      add('notification_maintenance_email', false, { unavailable: true });
    }
  }
  const settings = _offlineNotificationSettings_();
  const eventMs = Date.parse(payload.eventAt || op.queuedAt);
  const redacted = JSON.parse(JSON.stringify(op.args, (key, value) => key === 'webhookUrl' ? undefined : value));
  const receiptRecoverable = _offlineSyncCanonical_(redacted) === _offlineSyncCanonical_(op.args);
  return plans.map(plan => {
    let reason = '';
    if (plan.unavailable) reason = 'Maintenance effect failed; verify before notification.';
    else if (!receiptRecoverable) reason = 'Notification contains redacted request fields; manual review required.';
    else if (!settings.enabled) reason = 'Offline notification delivery is not configured; historical review required.';
    else if (!Number.isFinite(eventMs) || eventMs < settings.startMs) reason = 'Event predates notification activation; historical review required.';
    else if (eventMs > Date.now() + 300000) reason = 'Event timestamp is in the future; review required.';
    return { ...plan, eventAt: Number.isFinite(eventMs) ? new Date(eventMs).toISOString() : '',
      autoEligibleAtCreation: settings.enabled && Number.isFinite(eventMs) && eventMs >= settings.startMs && receiptRecoverable,
      status: reason ? 'review_required' : 'pending', attempts: 0, ...(reason ? { detail: reason } : {}) };
  });
}

function _offlineNotificationEntry_(ss, actor, request) {
  if (!request || !/^[a-zA-Z0-9_-]{16,100}$/.test(request.operationId || '') ||
      !/^notification_[a-z_]+$/.test(request.key || '')) throw new Error('Invalid notification identity.');
  const ledger = _offlineSyncLedger_(ss);
  const matches = ledger.rows.map((row, i) => ({ row, i })).filter(entry => entry.row[0] === request.operationId);
  if (matches.length !== 1 || matches[0].row[2] !== actor.email) throw new Error('Exactly one receipt for this actor is required.');
  const entry = matches[0];
  if (!entry.row[3] || !entry.row[4] || !entry.row[5] || !entry.row[9]) throw new Error('Committed receipt evidence is incomplete.');
  const state = JSON.parse(entry.row[8]);
  if (state.version !== 1 || !Array.isArray(state.items)) throw new Error('Notification ledger state is invalid.');
  const items = state.items.filter(item => item.key === request.key);
  if (items.length !== 1) throw new Error('Exactly one tracked notification is required.');
  const args = JSON.parse(entry.row[9]);
  if (!Array.isArray(args)) throw new Error('Original notification arguments are unavailable.');
  const leg = _offlineSyncLeg_(ss, actor, entry.row[1]);
  if (!state.missionCreationId || state.missionCreationId !== leg.missionCreationId || leg.index < 0) {
    throw new Error('Committed flight and original mission identity are required.');
  }
  const op = { id: entry.row[0], flightLegId: entry.row[1], method: entry.row[6],
    args, queuedAt: state.sourceQueuedAt, missionCreationId: state.missionCreationId };
  if (!state.sourceQueuedAt || Date.parse(state.sourceQueuedAt) !== Date.parse(state.eventAt) ||
      !_offlineSyncReceiptMatches_(entry.row, op, actor)) {
    throw new Error('Original operation fingerprint and event timestamp could not be verified.');
  }
  return { ...entry, ledger, state, item: items[0], args, leg };
}

function _offlineNotificationSave_(entry) {
  const values = [_offlineSyncEffectStatus_(entry.state), JSON.stringify(entry.state)];
  entry.ledger.sheet.getRange(entry.i + 2, 8, 1, 2).setValues([values]);
  SpreadsheetApp.flush();
  const saved = entry.ledger.sheet.getRange(entry.i + 2, 8, 1, 2).getValues()[0];
  if (saved[0] !== values[0] || saved[1] !== values[1]) throw new Error('Notification state was not confirmed.');
}

function _offlineNotificationInvoke_(ss, entry) {
  const { row, state, item, args, leg } = entry;
  const payload = args[0] || {};
  const at = new Date(item.eventAt);
  const note = 'Recorded event time (UTC): ' + at.toISOString() + ' (delayed offline notification)\n\n';
  if (item.key === 'notification_dispatch_email' && row[6] === 'sendDispatchEmail') {
    return sendDispatchEmail({ ...payload, message: note + String(payload.message || '') });
  }
  if (item.key === 'notification_flight_follow' && row[6] === 'sendFlightFollowMessage') {
    if (!ss.getSheetByName(APP_SHEETS.SCHED_CONFIG || 'SCHED_Config')) throw new Error('Flight-follow configuration is unavailable.');
    return sendFlightFollowMessage(payload, { ss, at });
  }
  if (item.key === 'notification_enroute_chat' && row[6] === 'sendEnroutePositionReport') {
    return sendEnroutePositionReport({ ...payload, webhookUrl: '', text: note + String(payload.text || '') });
  }
  if (item.key === 'notification_release_chat' && row[6] === 'releaseBrakes') {
    const result = _sendDispatchPreviewToChat(note + String(payload.chatMessage || ''), '');
    if (!result.sent) throw new Error('Chat delivery was not confirmed.');
    return { success: true };
  }
  if (item.key === 'notification_postflight_email' && row[6] === 'recordDebriefLog') {
    const result = _sendPostFlightReportToStudent_(ss, row[1], payload, payload.trainingDebrief, { at });
    if (result.skipped) return { skipped: true, reason: result.reason };
    if (!result.sent) throw new Error('Post-flight email delivery was not confirmed.');
    return { success: true, ...(result.missingCrewEmails?.length
      ? { warning: 'Missing crew email addresses: ' + result.missingCrewEmails.join(', ') } : {}) };
  }
  if (item.key === 'notification_maintenance_email' && row[6] === 'recordDebriefLog') {
    const flight = leg.grid[leg.index];
    const aircraftReg = String(flight[LOG_FLIGHT_COL.ACFT] || '').trim().toUpperCase();
    const sheet = ss.getSheetByName(APP_SHEETS.AIRCRAFT);
    if (!sheet) throw new Error('Aircraft sheet is unavailable.');
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(value => _toolsNormHeader_(value));
    const regCol = headers.indexOf('REGISTRATION'), squawkCol = headers.indexOf('OPEN_SQUAWKS');
    const matches = data.slice(1).filter(row => String(row[regCol] || '').trim().toUpperCase() === aircraftReg);
    if (regCol < 0 || squawkCol < 0 || matches.length !== 1) throw new Error('Aircraft discrepancies could not be verified.');
    const ids = item.discrepancyIds;
    const squawks = JSON.parse(matches[0][squawkCol] || '[]');
    if (!Array.isArray(ids) || !ids.length || !Array.isArray(squawks)) throw new Error('Discrepancy evidence is incomplete.');
    const selected = squawks.filter(s => ids.includes(s.id) && s.sourceFlightLegId === row[1]);
    if (selected.length !== ids.length) throw new Error('Committed discrepancy evidence changed.');
    _toolsSendDebriefDiscrepancyEmail_(aircraftReg, {
      reportedBy: flight[LOG_FLIGHT_COL.PILOT], sourceFlightLegId: row[1]
    }, safeDateStr(flight[LOG_FLIGHT_COL.DATE]), selected, at.toISOString());
    return { success: true };
  }
  throw new Error('Notification type does not match the committed operation.');
}

function _offlineNotificationDeliver_(ss, actor, request) {
  const settings = _offlineNotificationSettings_();
  if (!settings.enabled) return { status: 'disabled', error: 'Offline notification delivery is not configured.' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { status: 'retry', error: 'Another update is in progress.' };
  let token, entry;
  try {
    entry = _offlineNotificationEntry_(ss, actor, request);
    const item = entry.item;
    if (item.status !== 'pending') return { status: item.status, operationId: entry.row[0], key: item.key };
    const at = Date.parse(item.eventAt);
    const originalEvent = Date.parse(entry.args[0]?.eventAt || entry.state.sourceQueuedAt);
    const age = Date.now() - at;
    if (!Number.isFinite(at) || at !== originalEvent || at < settings.startMs || age < -300000 ||
        age > (item.sensitive ? 24 : 72) * 3600000) {
      item.status = 'review_required';
      item.detail = 'Event is outside the automatic delivery window; no notification was sent.';
      _offlineNotificationSave_(entry);
      return { status: item.status, operationId: entry.row[0], key: item.key };
    }
    token = Utilities.getUuid();
    item.status = 'sending';
    item.attemptId = token;
    item.attemptedAt = new Date().toISOString();
    item.attempts = Number(item.attempts || 0) + 1;
    delete item.detail;
    _offlineNotificationSave_(entry);
  } catch (error) {
    console.warn('Notification claim failed:', error.message);
    return { status: 'review_required', error: 'Notification could not be safely claimed. No delivery was attempted.' };
  } finally { lock.releaseLock(); }

  let outcome, detail;
  try {
    const result = _offlineNotificationInvoke_(ss, entry);
    if (result && result.success === true) { outcome = 'accepted'; detail = result.warning || ''; }
    else if (result && result.skipped) { outcome = 'failed'; detail = result.reason || 'No eligible recipient.'; }
    else { outcome = 'uncertain'; detail = 'External service did not confirm delivery.'; }
  } catch (error) {
    console.warn('Offline notification outcome uncertain:', entry.row[0], entry.item.key, error.message);
    outcome = 'uncertain';
    detail = 'Delivery could not be confirmed. Verify externally before any retry.';
  }
  if (!lock.tryLock(5000)) return { status: 'uncertain', error: 'Delivery finished but ledger outcome could not be recorded.' };
  try {
    const current = _offlineNotificationEntry_(ss, actor, request);
    if (current.item.status !== 'sending' || current.item.attemptId !== token) {
      return { status: 'uncertain', error: 'Notification state changed during delivery; review required.' };
    }
    current.item.status = outcome;
    current.item.finishedAt = new Date().toISOString();
    if (detail) current.item.detail = detail;
    _offlineNotificationSave_(current);
    return { status: outcome, operationId: current.row[0], key: current.item.key, ...(detail ? { error: detail } : {}) };
  } finally { lock.releaseLock(); }
}

function _offlineNotificationResolve_(ss, actor, request) {
  if (!request || request.authorized !== true || !['confirmed_delivered', 'confirmed_not_delivered'].includes(request.resolution)) {
    return { status: 'rejected', error: 'Explicit verified delivery resolution is required.' };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { status: 'retry', error: 'Another update is in progress.' };
  try {
    const entry = _offlineNotificationEntry_(ss, actor, request);
    const item = entry.item;
    if (item.attemptId !== request.attemptId || !['sending', 'uncertain', 'failed'].includes(item.status)) {
      return { status: 'conflict', error: 'The notification attempt has changed or cannot be resolved.' };
    }
    if (item.status === 'sending' && Date.now() - Date.parse(item.attemptedAt) < 35 * 60000) {
      return { status: 'retry', error: 'The delivery attempt may still be running; wait before resolving it.' };
    }
    item.status = request.resolution === 'confirmed_delivered' ? 'delivered' : 'pending';
    item.resolvedAt = new Date().toISOString();
    item.resolvedBy = actor.email;
    item.detail = request.resolution === 'confirmed_delivered'
      ? 'Delivery manually verified.' : 'Non-delivery manually verified; retry is authorized within the freshness window.';
    _offlineNotificationSave_(entry);
    return { status: item.status, operationId: entry.row[0], key: item.key };
  } catch (error) {
    return { status: 'review_required', error: error.message };
  } finally { lock.releaseLock(); }
}
