/* Pure sync and backup decisions. No DOM, no network.
   The page loads this as a classic script (window.PFMPolicy). Node tests require it. */
(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.PFMPolicy = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.file';

  function fileId(raw) {
    const text = String(raw || '').trim();
    const fromUrl = text.match(/\/file\/d\/([-\w]+)/) || text.match(/[?&]id=([-\w]+)/) || text.match(/\/d\/([-\w]+)/);
    if (fromUrl) return fromUrl[1];
    if (/^[-\w]{10,}$/.test(text)) return text;
    return '';
  }

  function driveErrorMessage(status, body) {
    let msg = '';
    const text = String(body || '');
    try {
      const parsed = JSON.parse(text);
      msg = (parsed.error && (parsed.error.message || parsed.error.status)) || '';
    } catch (e) {
      msg = text.replace(/\s+/g, ' ').trim().slice(0, 160);
    }
    if (status === 401) return 'Google sign-in expired. Tap Sync to sign in again.';
    if (status === 403) return 'Google refused access to this file. Disconnect, then choose the workbook again so this app is allowed to open that one file. ' + msg;
    if (status === 404) return 'That Drive file is not available with this app’s permission. Choose the workbook in Drive. Pasting a link only works after Google has granted access to that file.';
    if (status === 412 || status === 409) return 'The Drive file changed while saving.';
    if (status === 429) return 'Google Drive asked this app to slow down. Wait a minute, then tap Sync.';
    return 'Drive error ' + status + (msg ? ': ' + msg : '');
  }

  function backupStamp(date) {
    const p = n => String(n).padStart(2, '0');
    return date.getFullYear() + '-' + p(date.getMonth() + 1) + '-' + p(date.getDate()) + '-' + p(date.getHours()) + p(date.getMinutes());
  }

  /* True when the device holds workbook edits that must not be merged onto Drive automatically. */
  function needsCopyChoice(state) {
    if (!state.hasLocal) return false;
    if (state.choice === 'upload-local' || state.choice === 'use-remote') return false;
    if (state.offlineEdits) return true;
    return String(state.syncedFileId || '') !== String(state.targetFileId || '');
  }

  return { DRIVE_SCOPE, fileId, driveErrorMessage, backupStamp, needsCopyChoice };
});
