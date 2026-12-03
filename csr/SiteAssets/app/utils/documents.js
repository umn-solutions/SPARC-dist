// ---------------------------------------------------------------------------
// documents.js
//
// SharePoint document library access utilities.
//
// Errors propagate to the caller. The caller is responsible for distinguishing
// an empty folder (resolved []) from a fetch failure (thrown error).
// ---------------------------------------------------------------------------

import { spGET, spPOST, spDELETE, refreshRequestDigest, SystemError } from '../libs/nofbiz/nofbiz.base.js';

// Module-level memoisation: one in-flight Promise per library title.
// A failed promise is evicted so a retry starts fresh.
const _rootCache = new Map();

// Module-level memoisation for ensureFolder: one in-flight Promise per full
// server-relative folder path. Evict on failure so a retry starts fresh.
const _folderCache = new Map();

// ---------------------------------------------------------------------------
// Internal helpers
// ---------------------------------------------------------------------------

/**
 * Encodes a server-relative path for use as an OData @p or @f alias value.
 *
 * SharePoint URL-decodes the alias value before interpreting the OData literal,
 * so the encoding steps are:
 *   1. OData-escape single quotes (each ' becomes '') so the alias is valid
 *      inside the surrounding '...' wrapper.
 *   2. percent-encode the entire string so '#', '&', '%', and spaces in path
 *      segments cannot corrupt the query string.
 *
 * Usage:
 *   const p = _encodeODataParam('/site/Shared Documents/media');
 *   const url = `${base}/_api/web/GetFolderByServerRelativeUrl(@p)/Files?@p='${p}'`;
 *
 * @param {string} serverRelativePath - Decoded server-relative path string.
 * @returns {string} Percent-encoded OData alias value (without the surrounding quotes).
 */
function _encodeODataParam(serverRelativePath) {
  return encodeURIComponent(serverRelativePath.replace(/'/g, "''"));
}

/**
 * Resolves the server-relative root folder URL for a document library by its display title.
 * Result is memoised per title for the lifetime of the page.
 *
 * @param {string} libraryTitle - The SharePoint display title of the library (e.g. 'Team Documents').
 * @returns {Promise<string>} Server-relative URL, e.g. '/site/Shared Documents'.
 */
function _resolveLibraryRoot(libraryTitle) {
  const cached = _rootCache.get(libraryTitle);
  if (cached) return cached;

  const escaped = libraryTitle.replace(/'/g, "''");
  const base = _spPageContextInfo.webAbsoluteUrl;
  const url = `${base}/_api/web/lists/getbytitle('${escaped}')/RootFolder?$select=ServerRelativeUrl`;

  const promise = spGET(url).then((data) => {
    // Single-entity response: { ServerRelativeUrl: '...' }
    // Guard against unexpected shapes.
    const root = data.ServerRelativeUrl
      ?? data.d?.ServerRelativeUrl
      ?? (data.value && data.value[0]?.ServerRelativeUrl);
    if (!root) {
      throw new SystemError(
        'DocumentsError',
        `ServerRelativeUrl missing in response for library "${libraryTitle}"`,
        { breaksFlow: false },
      );
    }
    return root;
  });

  _rootCache.set(libraryTitle, promise);

  // Evict on failure so a later retry goes to the network.
  promise.catch((err) => {
    console.warn('[documents._resolveLibraryRoot] root resolution failed, evicting cache', { libraryTitle, err });
    _rootCache.delete(libraryTitle);
  });

  return promise;
}

/**
 * Checks whether a single server-relative folder path exists and creates it if
 * not. Used by ensureFolder to process one segment at a time.
 *
 * @param {string} folderPath - Full server-relative folder path.
 * @returns {Promise<void>}
 */
async function _ensureOneFolder(folderPath) {
  const base = _spPageContextInfo.webAbsoluteUrl;
  const encoded = _encodeODataParam(folderPath);
  const checkUrl =
    `${base}/_api/web/GetFolderByServerRelativeUrl(@p)` +
    `?@p='${encoded}'&$select=Exists`;

  let exists = false;
  try {
    const data = await spGET(checkUrl);
    exists = !!(data.Exists ?? data.d?.Exists ?? false);
  } catch (err) {
    // A 404 or any network error means the folder does not exist; fall through
    // to the creation step (expected path, not an error).
    console.warn('[documents._ensureOneFolder] existence check failed (treating as not found)', { folderPath, err });
    exists = false;
  }

  if (exists) return;

  const createUrl = `${base}/_api/web/folders`;
  try {
    await spPOST(createUrl, {
      data: {
        __metadata: { type: 'SP.Folder' },
        ServerRelativeUrl: folderPath,
      },
    });
  } catch (err) {
    console.error('[documents._ensureOneFolder] folder creation failed', { folderPath, err });
    throw new SystemError(
      'DocumentsError',
      `Failed to create folder "${folderPath}"`,
      { breaksFlow: false, cause: err },
    );
  }
}

/**
 * Performs a binary file upload to SharePoint via jQuery $.ajax directly.
 * spPOST cannot be used here because it always JSON.stringify's the data body.
 *
 * Rejects with the raw jqXHR object so the caller can inspect status codes
 * (e.g. 403 for digest expiry).
 *
 * @param {string} url - Full upload URL including @p and @f alias parameters.
 * @param {ArrayBuffer} buffer - File bytes.
 * @param {string} digest - X-RequestDigest token.
 * @returns {Promise<object>} Resolves with the SharePoint file metadata response.
 */
function _doUpload(url, buffer, digest) {
  return new Promise(function (resolve, reject) {
    $.ajax({
      url: url,
      type: 'POST',
      processData: false,
      data: buffer,
      contentType: 'application/octet-stream',
      headers: {
        accept: 'application/json;odata=nometadata',
        'X-RequestDigest': digest,
      },
      dataType: 'json',
    }).done(resolve).fail(reject);
  });
}

/**
 * Returns the current X-RequestDigest value from the hidden DOM field, or an
 * empty string if the field is absent (e.g. during local dev with no SharePoint
 * page shell). The caller should call refreshRequestDigest() when this returns
 * empty.
 *
 * @returns {string}
 */
function _readDomDigest() {
  return String($('#__REQUESTDIGEST').val() ?? '');
}

// ---------------------------------------------------------------------------
// Public exports
// ---------------------------------------------------------------------------

/**
 * Returns the files inside a subfolder of a document library.
 * Files are sorted by Name (ascending). Errors propagate.
 *
 * @param {string} libraryTitle - Display title of the library.
 * @param {string} subPath - Subfolder path relative to the library root (e.g. 'public/homepage/resources').
 * @returns {Promise<Array<{name:string, url:string, ext:string, size:number, modified:string}>>}
 */
export async function listFolderFiles(libraryTitle, subPath) {
  let root;
  try {
    root = await _resolveLibraryRoot(libraryTitle);
  } catch (err) {
    console.error('[documents.listFolderFiles] library root resolution failed', { libraryTitle, err });
    throw err;
  }

  const folderPath = root + '/' + subPath;
  const spSafePath = _encodeODataParam(folderPath);

  const base = _spPageContextInfo.webAbsoluteUrl;
  const url =
    `${base}/_api/web/GetFolderByServerRelativeUrl(@p)/Files` +
    `?@p='${spSafePath}'` +
    `&$select=Name,ServerRelativeUrl,TimeLastModified,Length`;

  let data;
  try {
    data = await spGET(url);
  } catch (err) {
    console.error('[documents.listFolderFiles] file listing failed', { libraryTitle, subPath, err });
    throw err;
  }

  const files = data.value ?? (data.d ? data.d.results : []);

  return files
    .map((f) => ({
      name: f.Name,
      url: f.ServerRelativeUrl,
      ext: f.Name.includes('.') ? f.Name.split('.').pop().toLowerCase() : '',
      size: parseInt(f.Length, 10) || 0,
      modified: f.TimeLastModified,
    }))
    .sort((a, b) => a.name.localeCompare(b.name));
}

/**
 * Builds the full server-relative URL to a named file inside a library subfolder.
 * Uses the same library root resolution as listFolderFiles (memoised).
 * Errors propagate.
 *
 * @param {string} libraryTitle - Display title of the library.
 * @param {string} subPath - Subfolder path relative to the library root (may be empty).
 * @param {string} fileName - The file name, URL-encoded via encodeURIComponent.
 * @returns {Promise<string>} Server-relative URL to the file.
 */
export async function buildFileUrl(libraryTitle, subPath, fileName) {
  let root;
  try {
    root = await _resolveLibraryRoot(libraryTitle);
  } catch (err) {
    console.error('[documents.buildFileUrl] library root resolution failed', { libraryTitle, err });
    throw err;
  }

  // SP returns ServerRelativeUrl decoded (e.g. '/site/Shared Documents').
  // Encode every segment so the resulting href/src is a valid URL.
  const encodedRoot = root.split('/').map(encodeURIComponent).join('/');
  const parts = [encodedRoot];
  if (subPath) {
    parts.push(
      subPath
        .split('/')
        .map((seg) => encodeURIComponent(seg))
        .join('/'),
    );
  }
  parts.push(encodeURIComponent(fileName));
  return parts.join('/');
}

/**
 * Guarantees that every segment of subPath exists as a folder under the library
 * root, creating any missing segments in order (shallowest first).
 *
 * Each full folder path is memoised for the page lifetime. A failed promise is
 * evicted so a subsequent call can retry. If a segment already exists on the
 * server the existence check resolves quickly and no creation POST is made.
 *
 * @param {string} libraryTitle - Display title of the library.
 * @param {string} subPath - Slash-separated sub-path relative to the library root
 *   (e.g. 'media/missions'). Leading and trailing slashes are ignored.
 * @returns {Promise<void>} Resolves when every segment is confirmed to exist.
 */
export async function ensureFolder(libraryTitle, subPath) {
  let root;
  try {
    root = await _resolveLibraryRoot(libraryTitle);
  } catch (err) {
    console.error('[documents.ensureFolder] library root resolution failed', { libraryTitle, err });
    throw err;
  }

  const segments = subPath.split('/').filter(Boolean);
  for (let i = 0; i < segments.length; i++) {
    const folderPath = root + '/' + segments.slice(0, i + 1).join('/');

    const cached = _folderCache.get(folderPath);
    if (cached) {
      try {
        await cached;
      } catch (err) {
        // Cached promise failed; eviction was already handled by the original
        // caller. Fall through so this call creates a fresh promise.
        console.warn('[documents.ensureFolder] cached folder promise failed, will retry', { folderPath, err });
      }
      if (_folderCache.has(folderPath)) {
        // Still in cache means it resolved successfully; skip to next segment.
        continue;
      }
    }

    const promise = _ensureOneFolder(folderPath);
    _folderCache.set(folderPath, promise);

    // Evict on failure so the next call retries from the network.
    promise.catch(() => {
      _folderCache.delete(folderPath);
    });

    try {
      await promise;
    } catch (err) {
      console.error('[documents.ensureFolder] failed to ensure folder segment', { folderPath, err });
      throw err;
    }
  }
}

/**
 * Uploads a File object into a subfolder of a document library.
 *
 * Ensures the target folder exists (creating missing segments) before
 * uploading. Uses jQuery $.ajax directly for binary upload because spPOST
 * always JSON-serialises its data body. Automatically retries once on a 403
 * digest-expired response, mirroring the SPARC framework's baseRequest logic.
 *
 * @param {string} libraryTitle - Display title of the library.
 * @param {string} subPath - Subfolder path relative to the library root.
 * @param {File} file - The File object to upload (e.g. from pickFile()).
 * @param {{ fileName?: string, overwrite?: boolean }} [options]
 *   - fileName: override the stored filename; defaults to file.name.
 *   - overwrite: whether to overwrite an existing file. Default true.
 * @returns {Promise<{ name: string, url: string }>}
 *   Resolves with the stored file name and its encoded server-relative URL.
 */
export async function uploadFile(libraryTitle, subPath, file, { fileName, overwrite = true } = {}) {
  const name = fileName ?? file.name;

  try {
    await ensureFolder(libraryTitle, subPath);
  } catch (err) {
    console.error('[documents.uploadFile] ensureFolder failed', { libraryTitle, subPath, err });
    throw err;
  }

  let root;
  try {
    root = await _resolveLibraryRoot(libraryTitle);
  } catch (err) {
    console.error('[documents.uploadFile] library root resolution failed', { libraryTitle, err });
    throw err;
  }

  const folderPath = root + '/' + subPath;
  const base = _spPageContextInfo.webAbsoluteUrl;
  const encodedFolder = _encodeODataParam(folderPath);
  const encodedName = _encodeODataParam(name);
  const uploadUrl =
    `${base}/_api/web/GetFolderByServerRelativeUrl(@p)/Files/add(url=@f,overwrite=${overwrite})` +
    `?@p='${encodedFolder}'&@f='${encodedName}'`;

  let buffer;
  try {
    buffer = await file.arrayBuffer();
  } catch (err) {
    console.error('[documents.uploadFile] arrayBuffer read failed', { name, err });
    throw new SystemError(
      'DocumentsError',
      `Failed to read file data for "${name}"`,
      { breaksFlow: false, cause: err },
    );
  }

  // Prefer the DOM digest (instant, no network call). Fetch fresh if absent.
  const domDigest = _readDomDigest();
  let digest = domDigest.length > 0 ? domDigest : null;
  if (!digest) {
    try {
      digest = await refreshRequestDigest();
    } catch (err) {
      console.error('[documents.uploadFile] initial digest fetch failed', err);
      throw new SystemError(
        'DocumentsError',
        'Failed to obtain a request digest before upload',
        { breaksFlow: false, cause: err },
      );
    }
  }

  let result;
  try {
    result = await _doUpload(uploadUrl, buffer, digest);
  } catch (jqXHR) {
    // On a 403 digest-expired response, refresh once and retry.
    if (jqXHR && jqXHR.status === 403 && /security validation/i.test(jqXHR.responseText ?? '')) {
      let freshDigest;
      try {
        freshDigest = await refreshRequestDigest();
      } catch (digestErr) {
        console.error('[documents.uploadFile] digest refresh failed', digestErr);
        throw new SystemError(
          'DocumentsError',
          'Session expired and digest refresh failed during upload',
          { breaksFlow: false, cause: digestErr },
        );
      }
      try {
        result = await _doUpload(uploadUrl, buffer, freshDigest);
      } catch (retryErr) {
        console.error('[documents.uploadFile] upload retry failed', { name }, retryErr);
        throw new SystemError(
          'DocumentsError',
          `Failed to upload "${name}" (retry after digest refresh)`,
          { breaksFlow: false, cause: retryErr },
        );
      }
    } else {
      console.error('[documents.uploadFile] upload failed', { name }, jqXHR);
      throw new SystemError(
        'DocumentsError',
        `Failed to upload "${name}"`,
        { breaksFlow: false, cause: jqXHR },
      );
    }
  }

  // Build the encoded server-relative URL for the uploaded file.
  // buildFileUrl reuses the memoised root -- no extra network call.
  const url = await buildFileUrl(libraryTitle, subPath, name);
  void result; // SP response not needed beyond confirming success
  return { name, url };
}

/**
 * Deletes a file from a subfolder of a document library.
 * A 404 response (file already absent) is treated as a success.
 *
 * @param {string} libraryTitle - Display title of the library.
 * @param {string} subPath - Subfolder path relative to the library root.
 * @param {string} fileName - Exact file name to delete.
 * @returns {Promise<void>}
 */
export async function deleteFile(libraryTitle, subPath, fileName) {
  let root;
  try {
    root = await _resolveLibraryRoot(libraryTitle);
  } catch (err) {
    console.error('[documents.deleteFile] library root resolution failed', { libraryTitle, err });
    throw err;
  }

  const pathParts = [root];
  if (subPath) pathParts.push(subPath);
  pathParts.push(fileName);
  const filePath = pathParts.join('/');

  const base = _spPageContextInfo.webAbsoluteUrl;
  const encodedPath = _encodeODataParam(filePath);
  const url = `${base}/_api/web/GetFileByServerRelativeUrl(@p)?@p='${encodedPath}'`;

  try {
    await spDELETE(url, { headers: { 'IF-MATCH': '*' } });
  } catch (err) {
    if (err && typeof err.message === 'string' && err.message.startsWith('HTTP 404')) {
      console.warn('[documents.deleteFile] file not found, treating as success', { filePath });
      return;
    }
    console.error('[documents.deleteFile] failed', { filePath, err });
    throw new SystemError(
      'DocumentsError',
      `Failed to delete "${fileName}"`,
      { breaksFlow: false, cause: err },
    );
  }
}

/**
 * Produces a safe, lowercase ASCII filename suitable for SharePoint storage.
 *
 * Rules applied:
 * - Extension is preserved and lowercased; non-ASCII extension chars are stripped.
 * - The base name is replaced by prefix + compact timestamp to guarantee
 *   collision-resistance and avoid any SharePoint-forbidden characters.
 * - Forbidden chars (~ " # % & * : < > ? / \ { | } and control chars) are
 *   never present because only [a-z0-9-] are used in the prefix slug.
 * - No leading or trailing dots; no consecutive dots.
 *
 * @param {string} originalName - The original file name (e.g. 'My Photo.JPG').
 * @param {string} prefix - A short identifier for the asset category
 *   (e.g. 'mission', 'banner'). Non-lowercase-ASCII chars are converted to '-'.
 * @returns {string} A safe filename, e.g. 'mission-20261203t104501.jpg'.
 */
export function toSafeFileName(originalName, prefix) {
  // Extract and sanitize extension.
  const lastDot = originalName.lastIndexOf('.');
  const rawExt = lastDot !== -1 ? originalName.slice(lastDot + 1) : '';
  const safeExt = rawExt.toLowerCase().replace(/[^a-z0-9]/g, '');
  const ext = safeExt ? '.' + safeExt : '';

  // Compact timestamp: YYYYMMDDtHHMMSS (no colons, no dashes).
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const ts =
    String(now.getFullYear()) +
    pad(now.getMonth() + 1) +
    pad(now.getDate()) +
    't' +
    pad(now.getHours()) +
    pad(now.getMinutes()) +
    pad(now.getSeconds());

  // Sanitize prefix: lowercase, keep only [a-z0-9-], collapse and trim dashes.
  const safePrefix = (prefix || 'file')
    .toLowerCase()
    .replace(/[^a-z0-9-]/g, '-')
    .replace(/-+/g, '-')
    .replace(/^-|-$/g, '') || 'file';

  return safePrefix + '-' + ts + ext;
}
