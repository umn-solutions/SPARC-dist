// ---------------------------------------------------------------------------
// routerFixes.js
//
// App-level workaround for a framework bug where Router._navigateTo builds
// browserUrl as queryString + '#/' + route. When no query is provided the
// URL is a bare '#/route', so the browser RETAINS the previous page's search
// (e.g. after deleting mission 10 the URL is '?id=10#/admin/missions' and
// clicking 'New mission' opens 'Mission not found').
//
// Fix: wrap history.pushState and history.replaceState so that a string url
// that starts with '#' is prefixed with location.pathname (which drops the
// stale search). All other calls pass through unchanged.
//
// This module must be imported and installQueryResetOnNavigate() called BEFORE
// `new Router(...)` in index.js.
//
// REMOVE this file once the framework clears window.location.search before
// calling pushState/replaceState for query-less navigations.
// ---------------------------------------------------------------------------

/**
 * Installs the pushState/replaceState wrappers that clear stale query strings
 * on hash-only navigations. Safe to call multiple times (idempotent).
 */
export function installQueryResetOnNavigate() {
  if (history.__queryResetInstalled) return;
  history.__queryResetInstalled = true;

  const _orig_pushState = history.pushState.bind(history);
  const _orig_replaceState = history.replaceState.bind(history);

  /**
   * If `url` starts with '#', the browser keeps the current search string.
   * Prepend location.pathname so the stale ?search is discarded.
   * Everything else passes through unchanged.
   *
   * @param {string|URL|null|undefined} url
   * @returns {string|URL|null|undefined}
   */
  function _normalise(url) {
    if (typeof url === 'string' && url.startsWith('#')) {
      return location.pathname + url;
    }
    return url;
  }

  history.pushState = function (state, unused, url) {
    return _orig_pushState(state, unused, _normalise(url));
  };

  history.replaceState = function (state, unused, url) {
    return _orig_replaceState(state, unused, _normalise(url));
  };
}
