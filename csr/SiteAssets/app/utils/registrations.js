// ---------------------------------------------------------------------------
// registrations.js
//
// Shared data-access utilities for the Registrations list.
//
// READ helpers always catch errors: they log to console and return a safe
// default so that calling pages can still render on partial failure.
//
// WRITE helpers do NOT catch: callers wrap them in try/catch to show Toast
// feedback and handle ConcurrencyConflict (HTTP 412 from stale etag).
// ---------------------------------------------------------------------------

// -- Domain constants -------------------------------------------------------

export const REG_STATUSES = {
  PENDING: 'Pending',
  ACCEPTED: 'Accepted',
};

export const REGISTRATION_MODES = {
  AUTO: 'Auto',
  VALIDATION: 'Validation',
};

// Dietary preference options -- shared by the volunteer registration form and
// the admin volunteer management route. The detail route previously defined
// this locally; it will switch to importing from here.
export const DIETARY_OPTIONS = [
  'No restrictions',
  'Vegetarian',
  'Vegan',
  'Pescatarian',
  'Halal',
  'Kosher',
  'Lactose-free',
  'Gluten-free',
  'Nut allergy',
];

// -- READ helpers ------------------------------------------------------------

/**
 * Returns the user's registration row for the given mission, or null.
 * Includes `odata.etag` on the returned item (auto-provided by ListApi).
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {string|number} missionId
 * @param {string} email - The user's email (UserEmail field, join key).
 * @returns {Promise<object|null>}
 */
export async function getUserRegistration(list, missionId, email) {
  try {
    const items = await list.getItems({
      MissionId: String(missionId),
      UserEmail: email,
    });
    return items && items.length > 0 ? items[0] : null;
  } catch (err) {
    console.error('[registrations.getUserRegistration] getItems failed', { missionId, email, err });
    return null;
  }
}

/**
 * Returns the number of current registrations for the given mission.
 * When `status` is provided, counts only registrations with that status.
 *
 * Returns Infinity on error rather than 0. Returning 0 would allow a new
 * registration to proceed even when the real count is at or above capacity,
 * which could silently breach the cap. Infinity causes `isMissionFull`
 * to block when a capacity limit is configured (fail-safe).
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {string|number} missionId
 * @param {string} [status] - Optional status to filter by (e.g. REG_STATUSES.ACCEPTED).
 * @returns {Promise<number>}
 */
export async function countRegistrations(list, missionId, status) {
  const query = status != null
    ? { MissionId: String(missionId), Status: status }
    : { MissionId: String(missionId) };
  try {
    const items = await list.getItems(query, { viewFields: ['Id'] });
    return items.length;
  } catch (err) {
    console.error('[registrations.countRegistrations] getItems failed', { missionId, status, err });
    // Infinity is intentional: see function comment above.
    return Infinity;
  }
}

/**
 * Returns all registration rows for the given user email (across all
 * missions). Used by the profile page to build "My missions".
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {string} email - The user's email.
 * @returns {Promise<object[]>}
 */
export async function getUserRegistrations(list, email) {
  try {
    const items = await list.getItems({ UserEmail: email });
    return items || [];
  } catch (err) {
    console.error('[registrations.getUserRegistrations] getItems failed', { email, err });
    return [];
  }
}

/**
 * Returns all registration rows for the given mission (full rows, including
 * odata.etag). Used by the admin Manage tab to list registered volunteers.
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {string|number} missionId
 * @returns {Promise<object[]>}
 */
export async function getMissionRegistrations(list, missionId) {
  try {
    const items = await list.getItems({ MissionId: String(missionId) });
    return items || [];
  } catch (err) {
    console.error('[registrations.getMissionRegistrations] getItems failed', { missionId, err });
    return [];
  }
}

// -- WRITE helpers -----------------------------------------------------------

/**
 * Creates a new registration row in the Registrations list.
 * Does NOT catch -- callers must wrap in try/catch.
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {{ missionId, missionTitle, email, name, transportNeeded, dietaryPreferences, notes, status? }} data
 *   `status` defaults to REG_STATUSES.ACCEPTED when omitted (backward-compatible).
 * @returns {Promise<void>}
 */
export async function createRegistration(list, data) {
  const { missionId, missionTitle, email, name, transportNeeded, dietaryPreferences, notes, status } = data;
  return list.createItem({
    Title: `${name} - ${missionTitle}`,
    MissionId: String(missionId),
    MissionTitle: missionTitle,
    UserEmail: email,
    UserName: name,
    TransportNeeded: transportNeeded ? 'true' : 'false',
    DietaryPreferences: dietaryPreferences || '',
    Notes: notes || '',
    Status: status != null ? status : REG_STATUSES.ACCEPTED,
  });
}

/**
 * Updates a registration's Status to Accepted.
 * Does NOT catch -- callers must wrap in try/catch to handle
 * ConcurrencyConflict (HTTP 412 on stale etag).
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {number} registrationId - The SP integer Id of the registration item.
 * @param {string} etag - The ETag for optimistic concurrency.
 * @returns {Promise<void>}
 */
export async function acceptRegistration(list, registrationId, etag) {
  return list.updateItem(registrationId, { Status: REG_STATUSES.ACCEPTED }, etag);
}

/**
 * Hard-deletes a registration row. Does NOT catch -- callers must wrap in
 * try/catch to handle ConcurrencyConflict (HTTP 412 on stale etag).
 *
 * @param {object} list - ListApi instance for the Registrations list.
 * @param {number} registrationId - The SP integer Id of the registration item.
 * @param {string} etag - The ETag for optimistic concurrency.
 * @returns {Promise<void>}
 */
export async function cancelRegistration(list, registrationId, etag) {
  return list.deleteItem(registrationId, etag);
}

// -- Pure helper -------------------------------------------------------------

/**
 * Returns true when the mission has reached its volunteer cap.
 *
 * No cap is enforced when `volunteersNeeded` is absent, empty, zero, or
 * non-numeric -- those cases return false.
 *
 * @param {string|number|null|undefined} volunteersNeeded - Value from the
 *   Missions list (stored as a string in SP).
 * @param {number} currentCount - Current number of registrations.
 * @returns {boolean}
 */
export function isMissionFull(volunteersNeeded, currentCount) {
  const cap = parseInt(volunteersNeeded, 10);
  if (!Number.isFinite(cap) || cap <= 0) return false;
  return currentCount >= cap;
}
