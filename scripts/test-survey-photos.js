const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

function fixture() {
  const contents = Buffer.from([255, 216, 255, 0, 100, 255, 217]);
  const bytes = [...contents].map(value => value > 127 ? value - 256 : value);
  const expected = { fileId: 'reserved_123', folderId: 'folder_123', mimeType: 'image/jpeg',
    size: bytes.length, sha256: crypto.createHash('sha256').update(contents).digest('hex') };
  const state = { files: new Map(), allocated: 0, creates: 0, lookups: 0, requests: [],
    lookupCode: 0, allocationCode: 0, createCode: 0, lost: false, lookupThrows: false };
  const response = (code, body = {}) => ({ getResponseCode: () => code, getContentText: () => JSON.stringify(body) });
  const context = {
    ScriptApp: { getOAuthToken: () => 'mock-token' },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' },
      getUuid: () => '00000000-0000-4000-8000-000000000001',
      newBlob: text => ({ getBytes: () => [...Buffer.from(text)].map(value => value > 127 ? value - 256 : value) }),
      computeDigest: (algorithm, input) => [...crypto.createHash(algorithm).update(Buffer.from(input)).digest()]
    },
    UrlFetchApp: { fetch(url, options) {
      state.requests.push({ url, options });
      assert.equal(options.headers.Authorization, 'Bearer mock-token');
      assert.equal(options.muteHttpExceptions, true);
      if (url.includes('generateIds')) {
        state.allocated++;
        if (state.allocationCode) return response(state.allocationCode);
        return response(200, { ids: ['reserved_123'] });
      }
      if (options.method === 'get') {
        state.lookups++;
        if (state.lookupThrows) throw Error('network unavailable');
        if (state.lookupCode) return response(state.lookupCode);
        const id = decodeURIComponent(url.match(/\/files\/([^?]+)/)[1]);
        return state.files.has(id) ? response(200, state.files.get(id)) : response(404);
      }
      state.creates++;
      if (state.createCode) return response(state.createCode);
      const payload = Buffer.from(options.payload);
      const boundary = options.contentType.split('boundary=')[1];
      const parts = payload.toString('latin1').split('--' + boundary);
      const metadata = JSON.parse(parts[1].split('\r\n\r\n')[1].trim());
      const image = Buffer.from(parts[2].split('\r\n\r\n')[1].slice(0, -2), 'latin1');
      assert.deepEqual(image, contents);
      if (state.files.has(metadata.id)) return response(409);
      state.files.set(metadata.id, {
        id: metadata.id, parents: metadata.parents, mimeType: metadata.mimeType, size: String(image.length),
        sha256Checksum: crypto.createHash('sha256').update(image).digest('hex'),
        trashed: false, webViewLink: 'https://drive.google.com/file/d/' + metadata.id + '/view'
      });
      if (state.lost) { state.lost = false; throw Error('connection lost'); }
      return response(200);
    } },
    console: { warn() {} }
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Backend_SurveyPhotos.js'), 'utf8'), context);
  return { context, expected, bytes, state };
}

test('allocates exactly one reserved Drive ID', () => {
  const f = fixture();
  const result = f.context._surveyPhotoAllocateDriveId_();
  assert.equal(result.status, 'allocated');
  assert.equal(result.fileId, f.expected.fileId);
  assert.equal(f.state.allocated, 1);
});

test('creates and verifies the reserved image and retries without another create', () => {
  const f = fixture();
  const first = f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes);
  assert.equal(first.status, 'verified');
  assert.equal(first.fileId, f.expected.fileId);
  assert.equal(first.sha256, f.expected.sha256);
  assert.equal(first.url, 'https://drive.google.com/file/d/reserved_123/view');
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
  assert.equal(f.state.creates, 1);
  assert.equal(f.state.allocated, 0);
});

test('recovers after a lost create response using the identical ID', () => {
  const f = fixture();
  f.state.lost = true;
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'verified');
  assert.equal(f.state.creates, 1);
  assert.equal(f.state.allocated, 0);
});

test('uncertain creation is retained for later reconciliation and never allocates a replacement', () => {
  const f = fixture();
  f.state.createCode = 503;
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'retry');
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'not-found');
  assert.equal(f.state.allocated, 0);
  f.state.createCode = 0;
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
});

test('a created file is recovered later if the verification service is unavailable', () => {
  const f = fixture();
  const originalFetch = f.context.UrlFetchApp.fetch;
  f.context.UrlFetchApp.fetch = (url, options) => {
    const result = originalFetch(url, options);
    if (options.method === 'post') f.state.lookupCode = 503;
    return result;
  };
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'retry');
  assert.equal(f.state.files.size, 1);
  f.state.lookupCode = 0;
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'verified');
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
  assert.equal(f.state.creates, 1);
  assert.equal(f.state.allocated, 0);
});

test('rejects mismatched checksum, bytes, size, parent and MIME without a duplicate', () => {
  const f = fixture();
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
  for (const change of [
    { sha256: '0'.repeat(64) }, { folderId: 'wrong_parent' }, { size: 99 }, { mimeType: 'image/png' }
  ]) {
    assert.equal(f.context._surveyPhotoLookupDriveFile_({ ...f.expected, ...change }).status, 'conflict');
  }
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', [...f.bytes.slice(0, -1), 0]).status, 'invalid');
  assert.equal(f.state.creates, 1);
});

test('a file without a Drive checksum remains unverified and is never recreated', () => {
  const f = fixture();
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
  delete f.state.files.get(f.expected.fileId).sha256Checksum;
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'retry');
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'retry');
  assert.equal(f.state.creates, 1);
});

test('distinguishes a 404 from Drive permission and connectivity failures', () => {
  const f = fixture();
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'not-found');
  f.state.lookupCode = 403;
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'unavailable');
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'unavailable');
  assert.equal(f.state.creates, 0);
  f.state.lookupCode = 0;
  f.state.lookupThrows = true;
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'unavailable');
  f.state.allocationCode = 403;
  assert.equal(f.context._surveyPhotoAllocateDriveId_().status, 'unavailable');
  f.context.ScriptApp.getOAuthToken = () => { throw Error('authorization needed'); };
  assert.equal(f.context._surveyPhotoLookupDriveFile_(f.expected).status, 'unavailable');
});

test('rejects create permissions and resolves a concurrent 409 via lookup', () => {
  const f = fixture();
  f.state.createCode = 403;
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'unavailable');
  assert.equal(f.state.files.size, 0);
  const originalFetch = f.context.UrlFetchApp.fetch;
  f.state.createCode = 0;
  f.context.UrlFetchApp.fetch = (url, options) => {
    if (options.method === 'post') {
      originalFetch(url, options);
      return { getResponseCode: () => 409, getContentText: () => '{}' };
    }
    return originalFetch(url, options);
  };
  assert.equal(f.context._surveyPhotoCreateDriveFile_(f.expected, 'photo.jpg', f.bytes).status, 'verified');
  assert.equal(f.state.files.size, 1);
});
