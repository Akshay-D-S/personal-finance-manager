const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const policy = require('../src/drive-policy.js');

test('fileId reads a Drive link, an id query, and a raw id', () => {
  assert.equal(policy.fileId('https://drive.google.com/file/d/abcDEF-1234567890/view'), 'abcDEF-1234567890');
  assert.equal(policy.fileId('https://drive.google.com/open?id=xyz_FILE-123456'), 'xyz_FILE-123456');
  assert.equal(policy.fileId('  raw-file-id-10  '), 'raw-file-id-10');
  assert.equal(policy.fileId('not a file'), '');
  assert.equal(policy.fileId(''), '');
});

test('drive scope is limited to files the user chooses', () => {
  assert.equal(policy.DRIVE_SCOPE, 'https://www.googleapis.com/auth/drive.file');
});

test('driveErrorMessage maps status codes and does not throw on junk bodies', () => {
  assert.match(policy.driveErrorMessage(401, ''), /sign-in expired/i);
  assert.match(policy.driveErrorMessage(404, '{"error":{"message":"not found"}}'), /not available/i);
  assert.match(policy.driveErrorMessage(412, ''), /changed while saving/i);
  assert.match(policy.driveErrorMessage(409, ''), /changed while saving/i);
  assert.match(policy.driveErrorMessage(429, ''), /slow down/i);
  const messy = policy.driveErrorMessage(500, '<html>nope</html>');
  assert.match(messy, /Drive error 500/);
  assert.doesNotThrow(() => policy.driveErrorMessage(403, '{not json'));
});

test('backupStamp is a sortable local timestamp', () => {
  assert.equal(policy.backupStamp(new Date(2026, 11, 11, 9, 5)), '2026-12-11-0905');
});

test('the page does not build History or Setup from HTML strings or request full Drive access', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const app = html.split('src/drive-policy.js')[1];
  assert.ok(app, 'app script should follow the policy file');
  assert.equal(app.includes('innerHTML'), false);
  assert.equal(app.includes('https://www.googleapis.com/auth/drive\''), false);
  assert.equal(app.includes('sessionStorage.setItem'), false);
  assert.match(html, /drive\.file/);
  assert.match(html, /id="btnBackup"/);
  assert.match(html, /id="syncConflict"/);
});

test('needsCopyChoice blocks silent overwrite of unsynced local work', () => {
  const base = { hasLocal: true, offlineEdits: false, syncedFileId: 'file-a', targetFileId: 'file-a', choice: '' };
  assert.equal(policy.needsCopyChoice({ ...base, hasLocal: false, offlineEdits: true }), false);
  assert.equal(policy.needsCopyChoice(base), false);
  assert.equal(policy.needsCopyChoice({ ...base, offlineEdits: true }), true);
  assert.equal(policy.needsCopyChoice({ ...base, offlineEdits: true, choice: 'upload-local' }), false);
  assert.equal(policy.needsCopyChoice({ ...base, offlineEdits: true, choice: 'use-remote' }), false);
  assert.equal(policy.needsCopyChoice({ ...base, targetFileId: 'file-b' }), true);
  assert.equal(policy.needsCopyChoice({ ...base, syncedFileId: '' }), true);
});
