function pwaOfflineSyncSpreadsheetTest(nonce, flightLegId) {
  if (typeof nonce !== 'string' || !/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/.test(nonce) ||
      typeof flightLegId !== 'string' || !/^[A-Za-z0-9][A-Za-z0-9_-]{0,99}$/.test(flightLegId)) {
    throw new Error('Invalid spreadsheet probe arguments.');
  }
  const writesEnabled = PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_FLIGHT_SYNC') === '1';
  const result = { probe: 'offline-sync-spreadsheet-v1', nonce, flightLegId, writesEnabled,
    success: false, checks: { authenticatedIdentity: false, developmentSpreadsheet: false,
      activeStaff: false, authorizedLeg: false, flightLog: false } };
  if (writesEnabled) return { ...result, stage: 'writes-enabled', error: 'Disable offline synchronization before testing.' };
  if (!String(Session.getActiveUser().getEmail() || '').trim()) {
    return { ...result, stage: 'identity', error: 'No authenticated active user identity is available.' };
  }
  result.checks.authenticatedIdentity = true;
  let context;
  try {
    context = _offlineSyncStaffContext_();
  } catch (error) {
    console.warn('Read-only spreadsheet probe context failed:', error.message);
    return { ...result, stage: 'spreadsheet-or-staff', error: error.message };
  }
  result.checks.developmentSpreadsheet = true;
  result.checks.activeStaff = true;
  try {
    const leg = _offlineSyncLeg_(context.ss, context.actor, flightLegId);
    if (leg.index < 0) throw new Error('The selected test leg has no existing flight-log record.');
  } catch (error) {
    console.warn('Read-only spreadsheet probe leg validation failed:', error.message);
    return { ...result, stage: 'leg-or-flight-log', error: error.message };
  }
  result.checks.authorizedLeg = true;
  result.checks.flightLog = true;
  return { ...result, stage: 'validated', success: true };
}
