import { Router } from '../libs/nofbiz/nofbiz.base.js';
import { ADMIN_GROUP, ADMIN_ACCESS_LEVEL } from './constants.js';

export { ADMIN_GROUP };

/**
 * Returns true if the user is a member of ADMIN_GROUP.
 *
 * Primary check: user.accessLevel === ADMIN_ACCESS_LEVEL.
 * This relies on CurrentUser being initialized with the group hierarchy
 * (see index.js). It correctly unions groups across duplicate on-prem
 * principals, which user.get('groups') alone does not.
 *
 * Fallback: direct groups array check for contexts where the hierarchy
 * was not passed to initialize().
 *
 * Never throws -- returns false on any error.
 *
 * @param {object} user - Initialized CurrentUser instance.
 * @returns {boolean}
 */
export function isAdmin(user) {
  try {
    if (user.accessLevel === ADMIN_ACCESS_LEVEL) return true;
  } catch (_e) {
    // accessLevel throws CurrentUserNotInitialized; fall through to fallback
  }
  try {
    const groups = user.get('groups');
    if (!groups || !Array.isArray(groups)) return false;
    return groups.some((g) => {
      if (!g) return false;
      if (typeof g === 'string') return g === ADMIN_GROUP;
      const title = g.Title || g.title || '';
      return title === ADMIN_GROUP;
    });
  } catch (_e) {
    return false;
  }
}

/**
 * Guards a route to admin-only access.
 *
 * Calls Router.unauthorized() for non-admin users and returns false so the
 * route callback can bail out early. Returns true for admins.
 *
 * Usage inside any admin route:
 *   if (!requireAdmin(user)) return [];
 *
 * @param {object} user - Initialized CurrentUser instance.
 * @returns {boolean}
 */
export function requireAdmin(user) {
  if (!isAdmin(user)) {
    Router.unauthorized();
    return false;
  }
  return true;
}
