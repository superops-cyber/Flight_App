function _toolSyncEnabled_() {
  return PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_TOOL_SYNC') === '1';
}

function pwaOfflineSyncAPI(action, args) {
  const reads = ['flightSyncReady', 'getFlightSyncBaseline', 'getFlightSyncReview', 'exportOfflineMissionPackage', 'reconcileFlightSyncOperation', 'recoverLegacyBriefingReceipt', 'reconcileFlightSyncEffects', 'deliverFlightNotification', 'resolveFlightNotification', 'getOfflineManualsMetadata'];
  if (!reads.includes(action) && !['applyFlightSyncOperation', 'createOfflineFlight', 'submitCompletedOfflineFlight', 'applyToolSyncOperation', 'reconcileToolSyncOperation'].includes(action)) throw new Error('Unsupported offline synchronization action.');
  const expected = ['flightSyncReady', 'getFlightSyncReview', 'getOfflineManualsMetadata'].includes(action) ? 0 : 1;
  if (!Array.isArray(args) || args.length !== expected) throw new Error('Invalid synchronization argument count.');
  const { ss, actor } = ['applyFlightSyncOperation', 'createOfflineFlight', 'submitCompletedOfflineFlight', 'deliverFlightNotification', 'resolveFlightNotification'].includes(action)
    ? _offlineSyncContext_() : _offlineSyncStaffContext_();
  const actorKey = _offlineSyncDigest_([ss.getId(), actor.email]);
  if (action === 'exportOfflineMissionPackage') {
    const started = Date.now();
    const pack = _exportOfflineMissionPackageFromSpreadsheet_(ss, args[0], actor);
    pack.syncActorKey = actorKey;
    const json = JSON.stringify(pack);
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, json, Utilities.Charset.UTF_8)
      .map(value => ('0' + (value & 255).toString(16)).slice(-2)).join('');
    return { json, bytes: Utilities.newBlob(json).getBytes().length, digest,
      actorKey, generationMs: Date.now() - started };
  }
  if (action === 'flightSyncReady') {
    const writesEnabled = PropertiesService.getScriptProperties().getProperty('ENABLE_OFFLINE_FLIGHT_SYNC') === '1';
    if (writesEnabled) _offlineSyncLedger_(ss);
    return { authenticated: true, protocol: 1, actorKey, writesEnabled,
      notificationsEnabled: writesEnabled && _offlineNotificationSettings_().enabled,
      capabilities: { completedOfflineFlight: 1, toolSync: 1, offlineManuals: 1, toolPassenger: 1, toolRunwaySurvey: 1 }, toolSyncWritesEnabled: _toolSyncEnabled_(),
      backendVersion: 'offline-api-2027.01.01.3' };
  }
  if (action === 'getOfflineManualsMetadata') {
    const result = getAircraftDocsForTools('', { ss });
    if (!result.success) throw new Error(result.error || 'Aircraft documents could not be read.');
    return { ...result, actorKey };
  }
  if (action === 'getFlightSyncBaseline') {
    return { ..._offlineSyncBaseline_(ss, actor, args[0]), actorKey };
  }
  if (action === 'getFlightSyncReview') return _offlineSyncReview_(ss, actor);
  if (action === 'deliverFlightNotification') return _offlineNotificationDeliver_(ss, actor, args[0]);
  if (action === 'resolveFlightNotification') return _offlineNotificationResolve_(ss, actor, args[0]);
  if (action === 'recoverLegacyBriefingReceipt') return _offlineSyncRecoverLegacyBriefing_(ss, actor, args[0]);
  if (action === 'reconcileFlightSyncEffects') return _offlineSyncReconcileEffects_(ss, actor, args[0]);
  if (action === 'applyToolSyncOperation' || action === 'reconcileToolSyncOperation') {
    return _toolSyncOperation_(ss, actor, args[0], action === 'reconcileToolSyncOperation');
  }
  if (args[0]?.actorKey !== actorKey) {
    return { status: 'conflict', error: 'Queued operation has no matching authenticated account and spreadsheet binding. Review before resubmitting.' };
  }
  if (action === 'createOfflineFlight') return _offlineSyncRetiredCreation_(ss, actor, args[0]);
  if (action === 'submitCompletedOfflineFlight') return _offlineSyncSubmitCompleted_(ss, actor, args[0]);
  return action === 'reconcileFlightSyncOperation'
    ? _offlineSyncReconcile_(ss, actor, args[0]) : _offlineSyncApply_(ss, actor, args[0]);
}
