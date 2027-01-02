function _surveyPhotoDriveRequest_(url, options) {
  try {
    const token = ScriptApp.getOAuthToken();
    if (!token) return { status: 'unavailable', error: 'Drive authorization is unavailable.' };
    const response = UrlFetchApp.fetch(url, Object.assign({}, options, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    }));
    return { status: 'response', code: response.getResponseCode(), body: response.getContentText() };
  } catch (error) {
    console.warn('Survey photo Drive request unavailable:', error.message);
    return { status: 'unavailable', error: 'Drive service or authorization is unavailable.' };
  }
}

function _surveyPhotoAllocateDriveId_() {
  const result = _surveyPhotoDriveRequest_('https://www.googleapis.com/drive/v3/files/generateIds?count=1&space=drive&type=files', {
    method: 'get'
  });
  if (result.status !== 'response') return result;
  if (result.code !== 200) return { status: 'unavailable', error: 'Drive could not allocate a file ID.' };
  try {
    const ids = JSON.parse(result.body).ids;
    if (Array.isArray(ids) && ids.length === 1 && typeof ids[0] === 'string' && /^[A-Za-z0-9_-]+$/.test(ids[0])) {
      return { status: 'allocated', fileId: ids[0] };
    }
  } catch (error) {
    console.warn('Invalid Drive file ID allocation response:', error.message);
  }
  return { status: 'unavailable', error: 'Drive returned an invalid file ID.' };
}

function _surveyPhotoExpectedValid_(expected) {
  return !!expected && typeof expected === 'object' &&
    typeof expected.fileId === 'string' && /^[A-Za-z0-9_-]+$/.test(expected.fileId) &&
    typeof expected.folderId === 'string' && /^[A-Za-z0-9_-]+$/.test(expected.folderId) &&
    typeof expected.mimeType === 'string' && /^image\/[a-z0-9.+-]+$/.test(expected.mimeType) &&
    Number.isSafeInteger(expected.size) && expected.size > 0 &&
    typeof expected.sha256 === 'string' && /^[a-f0-9]{64}$/.test(expected.sha256);
}

function _surveyPhotoLookupDriveFile_(expected) {
  if (!_surveyPhotoExpectedValid_(expected)) return { status: 'invalid', error: 'Invalid expected photo metadata.' };
  const url = 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(expected.fileId) +
    '?fields=id,parents,mimeType,size,sha256Checksum,trashed,webViewLink&supportsAllDrives=true';
  const result = _surveyPhotoDriveRequest_(url, { method: 'get' });
  if (result.status !== 'response') return result;
  if (result.code === 404) return { status: 'not-found', error: 'File not found or inaccessible to this Drive identity.' };
  if (result.code !== 200) return { status: 'unavailable', error: 'Drive file lookup is unavailable or unauthorized.' };
  let file;
  try { file = JSON.parse(result.body); }
  catch (error) { return { status: 'unavailable', error: 'Drive returned invalid file metadata.' }; }
  if (!file || file.id !== expected.fileId || file.trashed !== false ||
      !Array.isArray(file.parents) || file.parents.length !== 1 || file.parents[0] !== expected.folderId ||
      file.mimeType !== expected.mimeType || String(file.size) !== String(expected.size)) {
    return { status: 'conflict', error: 'Drive file metadata or checksum does not match the reserved photo.' };
  }
  if (!file.sha256Checksum) return { status: 'retry', error: 'Drive has not provided a SHA-256 checksum; verify the same file later.' };
  if (String(file.sha256Checksum).toLowerCase() !== expected.sha256) {
    return { status: 'conflict', error: 'Drive file metadata or checksum does not match the reserved photo.' };
  }
  return { status: 'verified', fileId: file.id, folderId: expected.folderId,
    mimeType: expected.mimeType, size: expected.size, sha256: expected.sha256,
    url: typeof file.webViewLink === 'string' ? file.webViewLink : '' };
}

function _surveyPhotoCreateDriveFile_(expected, fileName, bytes) {
  if (!_surveyPhotoExpectedValid_(expected) || typeof fileName !== 'string' || !fileName.trim() ||
      !Array.isArray(bytes) || bytes.length !== expected.size ||
      !bytes.every(value => Number.isInteger(value) && value >= -128 && value <= 255)) {
    return { status: 'invalid', error: 'Invalid photo metadata or bytes.' };
  }
  const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes)
    .map(value => ('0' + (value & 255).toString(16)).slice(-2)).join('');
  if (hash !== expected.sha256) return { status: 'invalid', error: 'Photo bytes do not match the expected checksum.' };
  const existing = _surveyPhotoLookupDriveFile_(expected);
  if (existing.status !== 'not-found') return existing;

  const boundary = 'flightdeck_' + Utilities.getUuid().replace(/-/g, '');
  const metadata = JSON.stringify({ id: expected.fileId, name: fileName, mimeType: expected.mimeType,
    parents: [expected.folderId] });
  const prefix = '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    metadata + '\r\n--' + boundary + '\r\nContent-Type: ' + expected.mimeType + '\r\n\r\n';
  const suffix = '\r\n--' + boundary + '--\r\n';
  const payload = Utilities.newBlob(prefix).getBytes().concat(bytes, Utilities.newBlob(suffix).getBytes());
  const result = _surveyPhotoDriveRequest_('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true', {
    method: 'post', contentType: 'multipart/related; boundary=' + boundary, payload: payload
  });

  if (result.status === 'response' && result.code >= 400 && result.code < 500 &&
      result.code !== 408 && result.code !== 409 && result.code !== 429) {
    return { status: 'unavailable', error: 'Drive rejected photo creation or authorization.' };
  }
  const checked = _surveyPhotoLookupDriveFile_(expected);
  if (checked.status === 'verified' || checked.status === 'conflict') return checked;
  return { status: 'retry', error: 'Photo creation was not confirmed. Preserve and reconcile the same reserved ID.' };
}
