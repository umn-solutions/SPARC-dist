/**
 * Local-dev mock handlers for SharePoint REST endpoints not covered by
 * spInterceptor.js. Registered via SPInterceptor.register().
 *
 * Load order: jquery.js -> sharepointContext.js -> spInterceptor.js
 *             -> spMockHandlers.js -> app
 *
 * Response format: return a jQuery Deferred promise that resolves with the
 * data object. SPInterceptor's internal _ok() helper uses a setTimeout delay;
 * these handlers resolve immediately (acceptable for local dev).
 *
 * NOTE -- runtime-uploaded files vs. physically present files:
 *   Files uploaded via uploadFile() during the current page session are stored
 *   in the in-memory _uploadedFiles map below. They are returned by the
 *   file-listing handler so the UI can list them, but they cannot be served as
 *   <img src> by the static dev server because they were never written to disk.
 *   The app should display an instant preview using readAsDataUrl() on the
 *   original File object instead.
 *
 *   Files physically present under site/SiteAssets/setup/mock-library/... ARE served by
 *   Live Server at their server-relative URL and can be used as <img src>.
 *   The 8 sample SVG illustrations under site/SiteAssets/setup/mock-library/media/missions/
 *   fall into this category: the file-listing handler returns them as if they
 *   were retrieved from SharePoint, and Live Server serves the actual bytes.
 *
 * HOW TO TEST THE ABOUT IMAGE LOCALLY:
 *   1. Place any image in site/SiteAssets/media/ (e.g. about.svg).
 *   2. After the page loads, open the browser console and run:
 *        SPInterceptor.store.lists.SiteContent.items.push({
 *          Id: 99, Title: 'home.about.image', Content: 'about.svg', Placement: ''
 *        });
 *   3. Navigate away from / and back to / to reload the route.
 *   The route will call buildFileUrl('Site Assets', 'media', 'about.svg'),
 *   which resolves the library root via the mock, then builds:
 *     /site/SiteAssets/media/about.svg
 *   Live Server serves that path as: http://localhost:<port>/site/SiteAssets/media/about.svg
 */

(function () {
  'use strict';

  // -------------------------------------------------------------------------
  // Local helpers -- mirrors SPInterceptor's internal _ok/_fail pattern.
  // -------------------------------------------------------------------------

  function ok(data) {
    var d = $.Deferred();
    d.resolve(data);
    return d.promise();
  }

  function fail(status, message) {
    var d = $.Deferred();
    d.reject({ status: status, responseText: message });
    return d.promise();
  }

  // -------------------------------------------------------------------------
  // Shared fixture data
  // -------------------------------------------------------------------------

  var sitePath = new URL(_spPageContextInfo.webAbsoluteUrl).pathname; // e.g. '/site'

  // The library root URL is deliberately different from the display title
  // ("Team Documents" -> "/site/SiteAssets/setup/mock-library") to prove the app resolves
  // it at runtime rather than hardcoding the URL segment.
  var teamDocsRoot = sitePath + '/SiteAssets/setup/mock-library';

  // Site Assets library maps to the real SiteAssets directory served by Live Server.
  var siteAssetsRoot = sitePath + '/SiteAssets';

  var resourcesPath = siteAssetsRoot + '/public/homepage/resources';
  var missionsPath  = teamDocsRoot + '/media/missions';
  var now = new Date().toISOString();

  // Sample resources returned for the public/homepage/resources folder.
  var sampleResources = [
    {
      Name: 'Volunteer handbook.pdf',
      ServerRelativeUrl: resourcesPath + '/Volunteer handbook.pdf',
      Length: '2456789',
      TimeLastModified: now,
    },
    {
      Name: 'Things to know before volunteering.pdf',
      ServerRelativeUrl: resourcesPath + '/Things to know before volunteering.pdf',
      Length: '1234567',
      TimeLastModified: now,
    },
    {
      Name: 'Frequently asked questions.pdf',
      ServerRelativeUrl: resourcesPath + '/Frequently asked questions.pdf',
      Length: '987654',
      TimeLastModified: now,
    },
    {
      Name: 'Event planning checklist.xlsx',
      ServerRelativeUrl: resourcesPath + '/Event planning checklist.xlsx',
      Length: '45321',
      TimeLastModified: now,
    },
  ];

  // Physical sample SVG files for media/missions (served by Live Server).
  // These reflect the files at site/SiteAssets/setup/mock-library/media/missions/sample-N.svg.
  var sampleMissions = (function () {
    var names = [
      'sample-1.svg',
      'sample-2.svg',
      'sample-3.svg',
      'sample-4.svg',
      'sample-5.svg',
      'sample-6.svg',
      'sample-7.svg',
      'sample-8.svg',
    ];
    return names.map(function (name) {
      return {
        Name: name,
        ServerRelativeUrl: missionsPath + '/' + name,
        Length: '2048',
        TimeLastModified: now,
      };
    });
  }());

  // -------------------------------------------------------------------------
  // In-memory store for files uploaded via uploadFile() during this session.
  //
  // Key: normalised server-relative folder path (trailing slash stripped).
  // Value: array of { Name, ServerRelativeUrl, Length, TimeLastModified }.
  //
  // These records are merged into file-listing responses but the bytes are
  // never written to disk, so <img src> previews must use readAsDataUrl().
  // -------------------------------------------------------------------------

  var _uploadedFiles = {};

  // Set of server-relative folder paths known to exist (pre-existing or
  // created this session via ensureFolder).
  var _knownFolders = (function () {
    var s = new (typeof Set !== 'undefined' ? Set : function FakeSet() {
      var items = [];
      this.has = function (v) { return items.indexOf(v) !== -1; };
      this.add = function (v) { if (!this.has(v)) items.push(v); return this; };
    })();
    // Pre-populate with folders that physically exist in the dev fixture.
    s.add(teamDocsRoot);
    s.add(teamDocsRoot + '/media');
    s.add(teamDocsRoot + '/media/missions');
    // Site Assets -- homepage media and resources live here.
    s.add(siteAssetsRoot);
    s.add(siteAssetsRoot + '/media');
    s.add(siteAssetsRoot + '/public');
    s.add(siteAssetsRoot + '/public/homepage');
    s.add(siteAssetsRoot + '/public/homepage/resources');
    return s;
  }());

  // -------------------------------------------------------------------------
  // Handler 1: Resolve library root by display title.
  //   GET .../_api/web/lists/getbytitle('<title>')/RootFolder?$select=...
  //
  // Returns the server-relative root URL for 'Team Documents' and 'Site Assets'.
  // Returns a 404-style error for any other title so the failure path is
  // testable.
  // -------------------------------------------------------------------------

  SPInterceptor.register(
    'GET',
    function (url) {
      return url.includes('/RootFolder') && /lists\/getbytitle\(/i.test(url);
    },
    function (settings) {
      var url = settings.url || '';
      var m = url.match(/getbytitle\('([^']+)'\)/i);
      var title = m ? decodeURIComponent(m[1]).replace(/''/g, "'") : '';

      if (title === 'Team Documents') {
        return ok({ ServerRelativeUrl: teamDocsRoot });
      }

      if (title === 'Site Assets') {
        return ok({ ServerRelativeUrl: siteAssetsRoot });
      }

      // Unknown library: reject so documents.js surfaces the failure path.
      return fail(404, 'List not found: ' + title);
    },
  );

  // -------------------------------------------------------------------------
  // Handler 2: Folder existence check (used by ensureFolder).
  //   GET .../_api/web/GetFolderByServerRelativeUrl(@p)?@p='<path>'&$select=Exists
  //
  // Returns { Exists: true } for known folders, 404 for unknown ones so
  // ensureFolder proceeds to create them.
  // -------------------------------------------------------------------------

  SPInterceptor.register(
    'GET',
    function (url) {
      return url.includes('GetFolderByServerRelativeUrl') && !url.includes('/Files');
    },
    function (settings) {
      var url = settings.url || '';
      var pMatch = url.match(/@p='([^']+)'/);
      var folderPath = pMatch
        ? decodeURIComponent(pMatch[1]).replace(/''/g, "'")
        : '';
      var normalised = folderPath.replace(/\/$/, '');

      if (_knownFolders.has(normalised)) {
        return ok({ Exists: true });
      }

      // Unknown folder: return 404 so ensureFolder creates it.
      return fail(404, 'Folder not found: ' + normalised);
    },
  );

  // -------------------------------------------------------------------------
  // Handler 3: File listing inside a folder.
  //   GET .../_api/web/GetFolderByServerRelativeUrl(@p)/Files?@p='<path>'&...
  //
  // Returns sample resources for the resources folder.
  // Returns sample SVG missions for the media/missions folder (physical files
  // served by Live Server) plus any runtime-uploaded files for that folder.
  // Returns an empty list for other known folders.
  // Returns a 404 for completely unknown folders.
  // -------------------------------------------------------------------------

  SPInterceptor.register(
    'GET',
    function (url) {
      return url.includes('GetFolderByServerRelativeUrl') && url.includes('/Files');
    },
    function (settings) {
      var url = settings.url || '';
      var pMatch = url.match(/@p='([^']+)'/);
      var folderPath = pMatch
        ? decodeURIComponent(pMatch[1]).replace(/''/g, "'")
        : '';
      var normalised = folderPath.replace(/\/$/, '');

      // Collect runtime-uploaded files for this folder.
      var uploaded = _uploadedFiles[normalised] || [];

      if (normalised === resourcesPath.replace(/\/$/, '')) {
        return ok({ value: sampleResources.concat(uploaded) });
      }

      if (normalised === missionsPath.replace(/\/$/, '')) {
        return ok({ value: sampleMissions.concat(uploaded) });
      }

      if (_knownFolders.has(normalised)) {
        // Known folder with no pre-seeded files -- return only runtime uploads.
        return ok({ value: uploaded });
      }

      // Unknown folder: return 404 to surface the failure path.
      return fail(404, 'Folder not found: ' + normalised);
    },
  );

  // -------------------------------------------------------------------------
  // Handler 4: Folder creation (used by ensureFolder).
  //   POST .../_api/web/folders
  //   Body: { __metadata: { type: 'SP.Folder' }, ServerRelativeUrl: '<path>' }
  //
  // Adds the new path to _knownFolders so subsequent existence checks pass.
  // -------------------------------------------------------------------------

  SPInterceptor.register(
    'POST',
    function (url) {
      return /\/_api\/web\/folders$/.test(url);
    },
    function (settings) {
      var body = typeof settings.data === 'string'
        ? JSON.parse(settings.data)
        : (settings.data || {});
      var folderPath = (body.ServerRelativeUrl || '').replace(/\/$/, '');

      if (!folderPath) {
        return fail(400, 'Missing ServerRelativeUrl in folder creation request');
      }

      _knownFolders.add(folderPath);
      return ok({ ServerRelativeUrl: folderPath });
    },
  );

  // -------------------------------------------------------------------------
  // Handler 5: Binary file upload (used by uploadFile).
  //   POST .../_api/web/GetFolderByServerRelativeUrl(@p)/Files/add(url=@f,...)?
  //          @p='<folder>'&@f='<filename>'
  //
  // Stores an in-memory record (name, size, timestamp, server-relative URL).
  // Returns SharePoint-style file metadata. The bytes in settings.data are an
  // ArrayBuffer; byteLength is used for the Length field.
  // -------------------------------------------------------------------------

  SPInterceptor.register(
    'POST',
    function (url) {
      return url.includes('/Files/add(');
    },
    function (settings) {
      var url = settings.url || '';

      var pMatch = url.match(/@p='([^']+)'/);
      var fMatch = url.match(/@f='([^']+)'/);

      var folderPath = pMatch
        ? decodeURIComponent(pMatch[1]).replace(/''/g, "'")
        : '';
      var fileName = fMatch
        ? decodeURIComponent(fMatch[1]).replace(/''/g, "'")
        : 'unknown';

      var normFolder = folderPath.replace(/\/$/, '');
      var byteLength = (settings.data instanceof ArrayBuffer)
        ? settings.data.byteLength
        : (typeof settings.data === 'string' ? settings.data.length : 0);

      var serverRelativeUrl = normFolder + '/' + fileName;
      var modified = new Date().toISOString();

      // Update or insert the in-memory record for this file.
      var folderFiles = _uploadedFiles[normFolder] = _uploadedFiles[normFolder] || [];
      var idx = -1;
      for (var i = 0; i < folderFiles.length; i++) {
        if (folderFiles[i].Name === fileName) { idx = i; break; }
      }
      var record = {
        Name: fileName,
        ServerRelativeUrl: serverRelativeUrl,
        Length: String(byteLength),
        TimeLastModified: modified,
      };
      if (idx !== -1) {
        folderFiles[idx] = record;
      } else {
        folderFiles.push(record);
      }

      // Return SP-like file metadata (odata=nometadata shape).
      return ok({
        Name: fileName,
        ServerRelativeUrl: serverRelativeUrl,
        Length: String(byteLength),
        TimeLastModified: modified,
      });
    },
  );

  // -------------------------------------------------------------------------
  // Handler 6: File deletion (used by deleteFile).
  //   DELETE .../_api/web/GetFileByServerRelativeUrl(@p)?@p='<full-file-path>'
  //
  // Removes the in-memory record if present. Always returns success (404 is
  // also treated as success per deleteFile's contract).
  // -------------------------------------------------------------------------

  SPInterceptor.register(
    'DELETE',
    function (url) {
      return url.includes('GetFileByServerRelativeUrl');
    },
    function (settings) {
      var url = settings.url || '';
      var pMatch = url.match(/@p='([^']+)'/);
      var filePath = pMatch
        ? decodeURIComponent(pMatch[1]).replace(/''/g, "'")
        : '';

      var lastSlash = filePath.lastIndexOf('/');
      var folderPath = filePath.slice(0, lastSlash);
      var fileName = filePath.slice(lastSlash + 1);

      var folderFiles = _uploadedFiles[folderPath];
      if (folderFiles) {
        _uploadedFiles[folderPath] = folderFiles.filter(function (f) {
          return f.Name !== fileName;
        });
      }

      // Always succeed; physical sample files are not deleted from the fixture.
      return ok(undefined);
    },
  );
}());
