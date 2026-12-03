// ---------------------------------------------------------------------------
// profiles.js
//
// Global utility for the UserProfiles list.
// Used by the profile route, the mission detail route, and the admin
// volunteers page.
//
// READ helpers catch errors internally and return a safe default.
// WRITE helpers do NOT catch -- callers wrap in try/catch.
// ---------------------------------------------------------------------------

// ---------------------------------------------------------------------------
// Field registry
//
// Single source of truth for displayable UserProfiles field labels.
//   field - SP internal field name.
//   label - Human-readable label shown in view mode and admin displays.
//   kind  - 'text' for scalars (string, boolean, number), 'list' for arrays.
// ---------------------------------------------------------------------------

export const PROFILE_FIELDS = [
  { field: 'WorkLocation',         label: 'Work location',          kind: 'text' },
  { field: 'Entity',               label: 'Group entity',           kind: 'text' },
  { field: 'FullRemote',           label: 'Full remote',            kind: 'text' },
  { field: 'SkillsToDevelop',      label: 'Skills to develop',      kind: 'text' },
  { field: 'PreferredArea',        label: 'Preferred area',         kind: 'text' },
  { field: 'VolunteeringExperience', label: 'Volunteering experience', kind: 'text' },
  { field: 'PreferredMissionType', label: 'Preferred mission type', kind: 'text' },
  { field: 'Availability',         label: 'Availability',           kind: 'text' },
  { field: 'AreaOfImpact',         label: 'Area of impact',         kind: 'text' },
  { field: 'CSRPillar',            label: 'CSR pillar',             kind: 'text' },
  { field: 'SDGs',                 label: 'SDGs',                   kind: 'list' },
  { field: 'Languages',            label: 'Languages',              kind: 'list' },
  { field: 'Hobbies',              label: 'Hobbies',                kind: 'list' },
  { field: 'Certifications',       label: 'Certifications',         kind: 'list' },
  { field: 'Skills',               label: 'Skills',                 kind: 'list' },
  { field: 'Interests',            label: 'Interests',              kind: 'text' },
  { field: 'DietRequirements',     label: 'Diet requirements',      kind: 'text' },
  { field: 'MealsNeeded',          label: 'Meals needed',           kind: 'text' },
];

// ---------------------------------------------------------------------------
// Data access
// ---------------------------------------------------------------------------

/**
 * Loads the profile record for the given email (= Title field).
 * Returns the first matching item or null.
 * Never throws -- on failure it logs and returns null so the page still renders.
 *
 * @param {object} list - ListApi instance for the UserProfiles list.
 * @param {string} email - The current user's email (used as Title / upsert key).
 * @returns {Promise<object|null>}
 */
export async function loadProfile(list, email) {
  try {
    const items = await list.getItemByTitle(email);
    return items && items.length > 0 ? items[0] : null;
  } catch (err) {
    console.error('[profiles.loadProfile] getItemByTitle failed', err);
    return null;
  }
}

/**
 * Upsert the user profile.
 * - Update (MERGE) when existingRecord is provided.
 * - Create when existingRecord is null/undefined.
 *
 * Does NOT catch errors -- the caller wraps in try/catch to show Toast
 * feedback and handle ConcurrencyConflict (HTTP 412).
 *
 * @param {object}      list           - ListApi instance for the UserProfiles list.
 * @param {string}      email          - The current user's email (Title field value).
 * @param {object}      derived        - Derived read-only fields: { Name, UID }.
 * @param {object}      payload        - Form fields from schema.parseForList().
 * @param {object|null} existingRecord - The record loaded at route init, or null.
 */
export async function saveProfile(list, email, derived, payload, existingRecord) {
  const merged = { ...derived, ...payload };

  if (existingRecord) {
    const etag = existingRecord['odata.etag'];
    await list.updateItem(existingRecord.Id ?? existingRecord.ID, merged, etag);
  } else {
    await list.createItem({ Title: email, ...merged });
  }
}
