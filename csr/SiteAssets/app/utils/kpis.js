// ---------------------------------------------------------------------------
// kpis.js
//
// Pure KPI computation functions and a data-loader for the platform.
// Pure functions take pre-fetched arrays -- no network calls.
// loadPlatformKPIs() is the one place that fetches all three datasets.
//
// The Hours function accepts an optional hoursRows array.  When rows exist
// for a mission, their summed Hours replace the HoursPerVolunteer fallback.
// ---------------------------------------------------------------------------

import { SiteApi } from '../libs/nofbiz/nofbiz.base.js';
import { getMissionStatus, isMissionHidden, MISSION_STATUSES } from './status.js';
import { REG_STATUSES } from './registrations.js';
import { MISSIONS_LIST, REGISTRATIONS_LIST, VOLUNTEER_HOURS_LIST } from './constants.js';

/**
 * Computes total volunteering hours.
 *
 * Logic (per visible mission):
 *   - If any VolunteerHours rows reference this mission, use their Hours sum.
 *   - Otherwise (planned fallback): for FINISHED missions, multiply
 *     HoursPerVolunteer by the number of ACCEPTED registrations.
 *
 * @param {object[]} missions
 * @param {object[]} registrations
 * @param {object[]} [hoursRows=[]] - Rows from the VolunteerHours list.
 * @returns {number}
 */
export function computeHours(missions, registrations, hoursRows = []) {
  // Build a per-mission hours sum from the imported rows.
  const importedHours = new Map();
  for (const row of hoursRows) {
    const mId = String(row.MissionId || '').trim();
    if (!mId) continue;
    const h = Number(row.Hours);
    if (!Number.isFinite(h)) continue;
    importedHours.set(mId, (importedHours.get(mId) || 0) + h);
  }

  const visibleMissions = missions.filter((m) => !isMissionHidden(m));

  let total = 0;
  for (const m of visibleMissions) {
    const mId = String(m.Id ?? m.ID ?? '');
    if (importedHours.has(mId)) {
      total += importedHours.get(mId);
    } else if (getMissionStatus(m) === MISSION_STATUSES.FINISHED) {
      const h = Number(m.HoursPerVolunteer);
      if (!Number.isFinite(h)) continue;
      const accepted = registrations.filter(
        (r) => String(r.MissionId) === mId && String(r.Status) === REG_STATUSES.ACCEPTED,
      ).length;
      total += h * accepted;
    }
  }
  return total;
}

/**
 * Computes distinct volunteer count.
 *
 * Logic: distinct UserEmail (case-insensitive) with at least one ACCEPTED
 * registration across all missions.
 *
 * @param {object[]} registrations
 * @returns {number}
 */
export function computeVolunteers(registrations) {
  const seen = new Set();
  for (const reg of registrations) {
    if (String(reg.Status) !== REG_STATUSES.ACCEPTED) continue;
    const email = String(reg.UserEmail || '').toLowerCase().trim();
    if (email) seen.add(email);
  }
  return seen.size;
}

/**
 * Computes the platform mission count.
 *
 * Logic: count of non-hidden missions excluding those with status Cancelled.
 *
 * @param {object[]} missions
 * @returns {number}
 */
export function computeMissions(missions) {
  return missions.filter(
    (m) => !isMissionHidden(m) && getMissionStatus(m) !== MISSION_STATUSES.CANCELLED,
  ).length;
}

/**
 * Computes distinct organization count.
 *
 * Logic: distinct OrganizationName (trimmed, case-insensitive) across
 * non-hidden missions.
 *
 * @param {object[]} missions
 * @returns {number}
 */
export function computeOrganizations(missions) {
  const seen = new Set();
  for (const m of missions) {
    if (isMissionHidden(m)) continue;
    const name = String(m.OrganizationName || '').trim().toLowerCase();
    if (name) seen.add(name);
  }
  return seen.size;
}

/**
 * Computes all four platform KPIs in one call.
 *
 * @param {object[]} missions
 * @param {object[]} registrations
 * @param {object[]} [hoursRows=[]] - Optional VolunteerHours rows.
 * @returns {{ hours: number, volunteers: number, missions: number, organizations: number }}
 */
export function computeKPIs(missions, registrations, hoursRows = []) {
  return {
    hours: computeHours(missions, registrations, hoursRows),
    volunteers: computeVolunteers(registrations),
    missions: computeMissions(missions),
    organizations: computeOrganizations(missions),
  };
}

/**
 * Fetches Missions, Registrations, and VolunteerHours from SharePoint in
 * parallel, then computes KPIs.
 *
 * VolunteerHours is optional infrastructure -- if the list is missing or
 * inaccessible, the function logs a warning and falls back to an empty array
 * so the other KPIs are unaffected.
 *
 * IMPORTANT: getItems({}) throws "CAMLQuery: Empty query object" in SPARC.
 * Passing undefined (not {}) fetches all items with no filter.
 *
 * @returns {Promise<{
 *   kpis: { hours: number, volunteers: number, missions: number, organizations: number },
 *   missions: object[],
 *   registrations: object[],
 *   hoursRows: object[],
 * }>}
 */
export async function loadPlatformKPIs() {
  const siteApi = new SiteApi();
  const missionsList = siteApi.list(MISSIONS_LIST);
  const regList = siteApi.list(REGISTRATIONS_LIST);
  const hoursList = siteApi.list(VOLUNTEER_HOURS_LIST);

  const regViewFields = ['Id', 'MissionId', 'UserEmail', 'Status'];
  const hoursViewFields = ['Id', 'MissionId', 'UserEmail', 'Hours', 'ActivityDate', 'ImportBatch'];

  const [missions, registrations, hoursRows] = await Promise.all([
    missionsList.getItems(),
    regList.getItems(undefined, { viewFields: regViewFields }),
    hoursList.getItems(undefined, { viewFields: hoursViewFields }).catch((err) => {
      console.warn('[kpis.loadPlatformKPIs] VolunteerHours list not accessible; using []', err);
      return [];
    }),
  ]);

  const kpis = computeKPIs(missions, registrations, hoursRows);
  return { kpis, missions, registrations, hoursRows };
}
