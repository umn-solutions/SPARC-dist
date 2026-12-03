// ---------------------------------------------------------------------------
// filePicker.js
//
// Utilities for opening the native file picker and reading selected files.
// Independent of SPARC components -- uses only the DOM FileReader API.
//
// nofbiz.excelparser's loadFromFile is CSV/XLSX specific and is not usable
// for image selection. These utilities serve image upload workflows.
// ---------------------------------------------------------------------------

import { SystemError } from '../libs/nofbiz/nofbiz.base.js';

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------

/**
 * Comma-separated list of file extensions accepted for image uploads.
 * Pass directly to the `accept` option of pickFile() or to an <input accept>.
 *
 * @type {string}
 */
export const IMAGE_ACCEPT = '.jpg,.jpeg,.png,.webp,.gif,.svg';

/**
 * Maximum file size (in bytes) accepted for image uploads: 5 MB.
 *
 * @type {number}
 */
export const MAX_IMAGE_BYTES = 5 * 1024 * 1024;

// ---------------------------------------------------------------------------
// Internal helpers
// ---------------------------------------------------------------------------

// MIME types that correspond to the IMAGE_ACCEPT extensions.
// SVG is intentionally absent from the strict set -- browsers report it
// inconsistently (image/svg+xml, text/xml, text/plain, or empty string).
// The extension check is the definitive guard for SVG files.
const _STRICT_IMAGE_MIMES = new Set([
  'image/jpeg',
  'image/png',
  'image/webp',
  'image/gif',
]);

/**
 * Returns true when the file's extension appears in the accept string.
 * Accept tokens are compared after lowercasing. A missing/empty accept string
 * always returns true (no restriction).
 *
 * @param {string} accept - Comma-separated extension list (e.g. '.jpg,.png').
 * @param {File} file
 * @returns {boolean}
 */
function _extensionOk(accept, file) {
  if (!accept) return true;
  const lastDot = file.name.lastIndexOf('.');
  const ext = lastDot !== -1 ? file.name.slice(lastDot).toLowerCase() : '';
  return accept.split(',').map((s) => s.trim().toLowerCase()).includes(ext);
}

/**
 * Checks whether the file's MIME type is consistent with an image accept
 * string. Only called when the accept string contains image extensions.
 * Returns true (no rejection) for:
 *   - Empty MIME (browser did not report one).
 *   - SVG files (MIME varies too widely for a reliable MIME check).
 *   - Any MIME in the strict image set.
 *
 * @param {File} file
 * @returns {boolean}
 */
function _mimeOkForImage(file) {
  if (!file.type) return true;
  const lastDot = file.name.lastIndexOf('.');
  const ext = lastDot !== -1 ? file.name.slice(lastDot).toLowerCase() : '';
  if (ext === '.svg') return true; // MIME too variable for SVG
  return _STRICT_IMAGE_MIMES.has(file.type);
}

/**
 * Returns true when the accept string contains at least one image extension
 * from IMAGE_ACCEPT, meaning the MIME check is relevant.
 *
 * @param {string} accept
 * @returns {boolean}
 */
function _acceptIsForImages(accept) {
  if (!accept) return false;
  const imageExts = new Set(IMAGE_ACCEPT.split(',').map((s) => s.trim().toLowerCase()));
  return accept.split(',').some((t) => imageExts.has(t.trim().toLowerCase()));
}

/**
 * Validates a selected File against the caller's constraints. Throws a
 * SystemError('FilePickerError', ..., { breaksFlow: false }) on violation.
 *
 * @param {File} file
 * @param {string} accept
 * @param {number|undefined} maxSizeBytes
 */
function _validateFile(file, accept, maxSizeBytes) {
  if (maxSizeBytes != null && file.size > maxSizeBytes) {
    const limitMB = (maxSizeBytes / 1024 / 1024).toFixed(0);
    throw new SystemError(
      'FilePickerError',
      `"${file.name}" exceeds the ${limitMB} MB size limit.`,
      { breaksFlow: false },
    );
  }

  if (accept && !_extensionOk(accept, file)) {
    throw new SystemError(
      'FilePickerError',
      `"${file.name}" is not an accepted file type. Accepted: ${accept}.`,
      { breaksFlow: false },
    );
  }

  if (accept && _acceptIsForImages(accept) && !_mimeOkForImage(file)) {
    throw new SystemError(
      'FilePickerError',
      `"${file.name}" has an unexpected MIME type "${file.type}" for an image file.`,
      { breaksFlow: false },
    );
  }
}

// ---------------------------------------------------------------------------
// Public exports
// ---------------------------------------------------------------------------

/**
 * Opens the native file picker dialog and resolves with the selected File, or
 * null when the user cancels without selecting a file.
 *
 * The input element is created via document.createElement and is never
 * attached to the DOM, so it does not interact with any SPARC component tree.
 *
 * Cancel detection:
 *   - Uses the native 'cancel' event where supported (Chrome/Edge 113+).
 *   - Falls back to a window 'focus' listener that waits 300ms before
 *     resolving null, giving a concurrent 'change' event time to arrive first.
 *
 * @param {{ accept?: string, maxSizeBytes?: number }} [options]
 *   - accept: comma-separated extension string (e.g. IMAGE_ACCEPT). Default ''.
 *   - maxSizeBytes: maximum file size in bytes. Undefined = no limit.
 * @returns {Promise<File|null>}
 *   Resolves with the File on selection, null on cancel.
 *   Rejects with SystemError('FilePickerError', ...) when the file fails
 *   size or type validation.
 */
export function pickFile({ accept = '', maxSizeBytes } = {}) {
  return new Promise(function (resolve, reject) {
    const input = document.createElement('input');
    input.type = 'file';
    if (accept) input.accept = accept;

    let settled = false;

    function cleanup() {
      window.removeEventListener('focus', onWindowFocus);
    }

    function settle(value) {
      if (settled) return;
      settled = true;
      cleanup();
      resolve(value);
    }

    function onWindowFocus() {
      // The window regained focus after the picker closed. Delay briefly so a
      // 'change' event that arrives on the same tick can fire first.
      setTimeout(function () {
        settle(null);
      }, 300);
    }

    input.addEventListener('change', function () {
      if (settled) return;
      settled = true;
      cleanup();

      const file = input.files && input.files[0];
      if (!file) {
        resolve(null);
        return;
      }

      try {
        _validateFile(file, accept, maxSizeBytes);
      } catch (err) {
        reject(err);
        return;
      }

      resolve(file);
    });

    // Use the native cancel event where supported (Chrome/Edge 113+).
    // Fall back to the window focus heuristic on older browsers.
    if ('cancel' in HTMLInputElement.prototype) {
      input.addEventListener('cancel', function () {
        settle(null);
      });
    } else {
      window.addEventListener('focus', onWindowFocus);
    }

    input.click();
  });
}

/**
 * Reads a File as a data URL string suitable for use as an instant preview
 * src (e.g. <img src={dataUrl}>) without requiring a server round-trip.
 *
 * @param {File} file - The File to read (e.g. returned by pickFile()).
 * @returns {Promise<string>} Resolves with a data URL string.
 */
export function readAsDataUrl(file) {
  return new Promise(function (resolve, reject) {
    const reader = new FileReader();
    reader.onload = function (e) {
      resolve(e.target.result);
    };
    reader.onerror = function () {
      console.error('[filePicker.readAsDataUrl] FileReader error', reader.error);
      reject(
        new SystemError(
          'FilePickerError',
          `Failed to read "${file.name}" as a data URL.`,
          { breaksFlow: false, cause: reader.error },
        ),
      );
    };
    reader.readAsDataURL(file);
  });
}
