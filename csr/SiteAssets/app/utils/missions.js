// ---------------------------------------------------------------------------
// missions.js
//
// Shared data-access and display utilities for the Missions list.
//
// READ helpers catch errors internally and return a safe default so calling
// pages can still render on partial failure.
//
// Image utilities depend on documents.js (buildFileUrl, uploadFile,
// toSafeFileName). uploadFile and toSafeFileName are added by the infra
// agent; they must be present before uploadMissionImage is called.
// ---------------------------------------------------------------------------

import { SiteApi, resolvePath, __dayjs } from '../libs/nofbiz/nofbiz.base.js';
import {
  MISSIONS_LIST,
  REGISTRATIONS_LIST,
  DOC_LIBRARY_TITLE,
  MISSION_IMAGES_FOLDER,
} from './constants.js';
import { isMissionHidden, getMissionStatus, MISSION_STATUSES } from './status.js';
import { buildFileUrl, uploadFile, toSafeFileName, deleteFile } from './documents.js';
import { getMissionRegistrations } from './registrations.js';

// ---------------------------------------------------------------------------
// Placeholder image URL (resolved once at module load)
// ---------------------------------------------------------------------------

export const MISSION_IMAGE_PLACEHOLDER = resolvePath('@/media/mission-placeholder.svg');

// ---------------------------------------------------------------------------
// Data access
// ---------------------------------------------------------------------------

/**
 * Fetches all missions, including hidden ones. Callers apply visibility
 * filtering with visibleMissions() as needed.
 *
 * @returns {Promise<object[]>}
 */
export async function getAllMissions() {
  try {
    const list = new SiteApi().list(MISSIONS_LIST);
    return (await list.getItems()) ?? [];
  } catch (err) {
    console.error('[missions.getAllMissions] getItems failed', err);
    return [];
  }
}

/**
 * Filters a missions array to those visible to volunteers (Hidden !== true).
 *
 * @param {object[]} list
 * @returns {object[]}
 */
export function visibleMissions(list) {
  return list.filter((m) => !isMissionHidden(m));
}

/**
 * Fetches a single mission by its SP integer Id.
 *
 * CAML filtering on the built-in ID/Counter field is unreliable across
 * SPARC versions, so this falls back to fetching all items and finding by Id.
 * Returns null when not found or on error.
 *
 * @param {string|number} id
 * @returns {Promise<object|null>}
 */
export async function getMissionById(id) {
  try {
    const all = await getAllMissions();
    const numId = parseInt(String(id), 10);
    return all.find((m) => Number(m.Id) === numId || Number(m.ID) === numId) ?? null;
  } catch (err) {
    console.error('[missions.getMissionById] failed', { id, err });
    return null;
  }
}

// ---------------------------------------------------------------------------
// Title helpers
// ---------------------------------------------------------------------------

/**
 * Builds the canonical SP Title from organization and mission name.
 * Both may be empty strings -- the result trims gracefully.
 *
 * @param {string} organizationName
 * @param {string} missionName
 * @returns {string}
 */
export function buildMissionTitle(organizationName, missionName) {
  const org = String(organizationName || '').trim();
  const name = String(missionName || '').trim();
  if (org && name) return `${org} - ${name}`;
  return org || name || '';
}

/**
 * Returns the display title for a mission: Title field if populated, else
 * a built title from OrganizationName + MissionName.
 *
 * @param {object} mission
 * @returns {string}
 */
export function missionDisplayTitle(mission) {
  const t = String(mission.Title || '').trim();
  if (t) return t;
  return buildMissionTitle(mission.OrganizationName, mission.MissionName);
}

// ---------------------------------------------------------------------------
// createItem response helpers
// ---------------------------------------------------------------------------

/**
 * Extracts the new item Id from a ListApi.createItem response.
 * Handles the mock interceptor format ({ Id, ... }) and the real
 * SharePoint verbose response format ({ d: { Id, ... } }).
 *
 * Returns null when the response is absent or the Id cannot be parsed
 * as a positive integer.
 *
 * @param {unknown} response - Return value of listApi.createItem().
 * @returns {number|null}
 */
export function getCreatedItemId(response) {
  if (!response) return null;
  const id = response.Id ?? response.ID ?? response.d?.Id ?? response.d?.ID ?? null;
  if (id == null) return null;
  const n = Number(id);
  return Number.isFinite(n) && n > 0 ? n : null;
}

// ---------------------------------------------------------------------------
// Date formatting
// ---------------------------------------------------------------------------

/**
 * Formats an ISO date string as 'D MMM YYYY' (e.g. '18 Jul 2026').
 * Returns '' for null/undefined/invalid inputs.
 *
 * Uses __dayjs core methods only.
 *
 * @param {string|null|undefined} value - ISO YYYY-MM-DD or datetime string.
 * @returns {string}
 */
export function formatDate(value) {
  if (!value) return '';
  const d = __dayjs(String(value).trim());
  if (!d.isValid()) return '';
  return d.format('D MMM YYYY');
}

/**
 * Formats a mission's date range for display.
 *
 * Rules (all using dayjs, no date arithmetic):
 *   - No StartDate: ''
 *   - Same day, or no EndDate: 'D MMM YYYY'
 *   - Same month+year: 'D - D MMM YYYY'  (e.g. '18 - 20 Jul 2026')
 *   - Same year: 'D MMM - D MMM YYYY'    (e.g. '28 Jul - 2 Aug 2026')
 *   - Different years: 'D MMM YYYY - D MMM YYYY'
 *
 * @param {object} mission
 * @returns {string}
 */
export function formatMissionDates(mission) {
  const start = mission.StartDate ? String(mission.StartDate).trim() : '';
  const end = mission.EndDate ? String(mission.EndDate).trim() : '';
  if (!start) return '';

  const startDjs = __dayjs(start);
  if (!startDjs.isValid()) return '';

  if (!end || start === end) return startDjs.format('D MMM YYYY');

  const endDjs = __dayjs(end);
  if (!endDjs.isValid()) return startDjs.format('D MMM YYYY');

  if (startDjs.year() === endDjs.year() && startDjs.month() === endDjs.month()) {
    return `${startDjs.format('D')} - ${endDjs.format('D MMM YYYY')}`;
  }
  if (startDjs.year() === endDjs.year()) {
    return `${startDjs.format('D MMM')} - ${endDjs.format('D MMM YYYY')}`;
  }
  return `${startDjs.format('D MMM YYYY')} - ${endDjs.format('D MMM YYYY')}`;
}

// ---------------------------------------------------------------------------
// Image utilities
// ---------------------------------------------------------------------------

/**
 * Resolves the display URL for a mission's image.
 *
 * Returns the placeholder URL when ImageFile is absent or when buildFileUrl
 * fails (logs a warn in that case).
 *
 * @param {object} mission
 * @returns {Promise<string>}
 */
export async function missionImageUrl(mission) {
  if (!mission.ImageFile) return MISSION_IMAGE_PLACEHOLDER;
  try {
    return await buildFileUrl(DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER, String(mission.ImageFile));
  } catch (err) {
    console.warn('[missions.missionImageUrl] buildFileUrl failed', { fileName: mission.ImageFile, err });
    return MISSION_IMAGE_PLACEHOLDER;
  }
}

/**
 * Uploads an image file to the mission images folder and returns the stored
 * file name.
 *
 * Depends on uploadFile and toSafeFileName from documents.js (added by the
 * infra agent). Does NOT catch -- callers wrap in try/catch.
 *
 * @param {File} file
 * @param {string|number} missionId
 * @returns {Promise<string>} Stored file name (e.g. 'mission-42-photo.jpg').
 */
export async function uploadMissionImage(file, missionId) {
  const fileName = toSafeFileName(file.name, `mission-${missionId}`);
  const result = await uploadFile(DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER, file, { fileName });
  return result.name;
}

// ---------------------------------------------------------------------------
// Capacity
// ---------------------------------------------------------------------------

/**
 * Returns the number of spots left based on the VolunteersNeeded cap.
 * Returns null when no cap is configured (no limit).
 *
 * @param {object} mission
 * @param {number} acceptedCount - Current accepted registrations.
 * @returns {number|null}
 */
export function spotsLeft(mission, acceptedCount) {
  const cap = parseInt(String(mission.VolunteersNeeded || ''), 10);
  if (!Number.isFinite(cap) || cap <= 0) return null;
  return Math.max(0, cap - acceptedCount);
}

// ---------------------------------------------------------------------------
// Sorting
// ---------------------------------------------------------------------------

/** Sort priority by status (lower = higher priority). */
export const STATUS_SORT_ORDER = {
  [MISSION_STATUSES.ONGOING]:     0,
  [MISSION_STATUSES.NOT_STARTED]: 1,
  [MISSION_STATUSES.PAUSED]:      2,
  [MISSION_STATUSES.FINISHED]:    3,
  [MISSION_STATUSES.CANCELLED]:   4,
};

// ---------------------------------------------------------------------------
// Cascade delete
// ---------------------------------------------------------------------------

/**
 * Hard-deletes a mission together with all its registrations and its uploaded
 * image file (when ImageFile is set). The image deletion is non-fatal so a
 * missing or already-deleted file does not block the cascade.
 *
 * Does NOT catch -- callers wrap in try/catch with Toast feedback.
 * On ConcurrencyConflict (HTTP 412) the caller should re-fetch and retry.
 *
 * @param {object} mission - Mission item from the Missions list (must have odata.etag).
 * @returns {Promise<void>}
 */
export async function deleteMissionCascade(mission) {
  const id = mission.Id ?? mission.ID;
  const etag = mission['odata.etag'];

  const registrationsList = new SiteApi().list(REGISTRATIONS_LIST);
  const missionsList = new SiteApi().list(MISSIONS_LIST);

  // 1. Fetch and delete all registrations for this mission.
  const regs = await getMissionRegistrations(registrationsList, id);
  for (const reg of regs) {
    const regId = reg.Id ?? reg.ID;
    const regEtag = reg['odata.etag'];
    await registrationsList.deleteItem(regId, regEtag);
  }

  // 2. Delete the mission item itself.
  await missionsList.deleteItem(id, etag);

  // 3. Delete the image file (non-fatal -- 404 already handled by deleteFile).
  if (mission.ImageFile) {
    try {
      await deleteFile(DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER, String(mission.ImageFile));
    } catch (err) {
      console.warn('[missions.deleteMissionCascade] image file delete failed (non-fatal)', {
        imageFile: mission.ImageFile,
        err,
      });
    }
  }
}

// ---------------------------------------------------------------------------
// Sorting
// ---------------------------------------------------------------------------

/**
 * Sorts a missions array by status priority, then by StartDate ascending
 * within each status group. Undated missions sort last within their group.
 * Does not mutate the original array.
 *
 * @param {object[]} list
 * @returns {object[]}
 */
export function sortMissions(list) {
  return [...list].sort((a, b) => {
    const orderA = STATUS_SORT_ORDER[getMissionStatus(a)] ?? 5;
    const orderB = STATUS_SORT_ORDER[getMissionStatus(b)] ?? 5;
    if (orderA !== orderB) return orderA - orderB;

    const dateA = a.StartDate ? String(a.StartDate).trim() : '';
    const dateB = b.StartDate ? String(b.StartDate).trim() : '';
    if (!dateA && !dateB) return 0;
    if (!dateA) return 1;
    if (!dateB) return -1;
    return dateA < dateB ? -1 : dateA > dateB ? 1 : 0;
  });
}
