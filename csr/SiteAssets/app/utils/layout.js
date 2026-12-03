import { buildNavbar } from './nav.js';
import { buildFooter } from './footer.js';

/**
 * Wraps page content in the standard shell: navbar + bands + footer.
 *
 * @param {object} user - Initialized CurrentUser instance.
 * @param {string} activeKey - Active nav link key ('admin', 'missions', 'profile', '').
 * @param {Array} bands - Page content bands to place between nav and footer.
 * @returns {Array} Children to return from defineRoute.
 */
export function pageShell(user, activeKey, bands) {
  return [buildNavbar(user, activeKey), ...bands, buildFooter()];
}

/**
 * Sets both the Router route metadata title AND document.title immediately.
 *
 * Router._applyRoute sets document.title from route.title BEFORE render() runs the
 * defineRoute callback, so config.setRouteTitle() inside a callback only takes effect
 * on the NEXT navigation (framework limitation). Calling document.title directly here
 * ensures the browser tab shows the correct title without the one-step lag.
 * TODO: framework should set document.title after render() completes.
 *
 * @param {object} config - The defineRoute config object.
 * @param {string} title  - Page title to apply.
 */
export function setPageTitle(config, title) {
  config.setRouteTitle(title);
  document.title = title;
}
