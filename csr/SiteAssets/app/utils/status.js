import { Container, Text, __dayjs } from '../libs/nofbiz/nofbiz.base.js';
import { REG_STATUSES } from './registrations.js';

// ---------------------------------------------------------------------------
// Mission status constants
// ---------------------------------------------------------------------------

export const MISSION_STATUSES = {
  NOT_STARTED: 'Not started',
  ONGOING: 'Ongoing',
  PAUSED: 'Paused',
  CANCELLED: 'Cancelled',
  FINISHED: 'Finished',
};

/** Set of status values that are manually set by an admin override. */
export const MANUAL_OVERRIDE_STATUSES = new Set([
  MISSION_STATUSES.PAUSED,
  MISSION_STATUSES.CANCELLED,
]);

// ---------------------------------------------------------------------------
// Status engine
// ---------------------------------------------------------------------------

/**
 * Computes the display status of a mission at day granularity.
 *
 * Rules (in priority order):
 *   1. StatusOverride 'Paused' or 'Cancelled' wins unconditionally.
 *   2. No StartDate -> Not started.
 *   3. today is strictly before StartDate -> Not started.
 *   4. today is strictly after (EndDate if present, else StartDate) -> Finished.
 *   5. Otherwise -> Ongoing.
 *
 * Uses __dayjs core methods only (isBefore/isAfter with the 'day' unit, startOf).
 * isBefore(date, 'day'): this.endOf('day') < dayjs(date)  -- same day = false
 * isAfter(date, 'day'):  dayjs(date) < this.startOf('day') -- same day = false
 *
 * @param {object} mission - Mission item from the Missions SP list.
 * @param {Date|string} [today] - Override for "today" (defaults to new Date()).
 * @returns {string} One of MISSION_STATUSES values.
 */
export function getMissionStatus(mission, today) {
  const override = mission.StatusOverride ? String(mission.StatusOverride).trim() : '';

  if (override === MISSION_STATUSES.PAUSED) return MISSION_STATUSES.PAUSED;
  if (override === MISSION_STATUSES.CANCELLED) return MISSION_STATUSES.CANCELLED;

  const startDate = mission.StartDate ? String(mission.StartDate).trim() : '';
  if (!startDate) return MISSION_STATUSES.NOT_STARTED;

  const todayDjs = __dayjs(today !== undefined ? today : new Date());

  if (todayDjs.isBefore(startDate, 'day')) return MISSION_STATUSES.NOT_STARTED;

  const endDate = mission.EndDate ? String(mission.EndDate).trim() : '';
  const limitDate = endDate || startDate;

  if (todayDjs.isAfter(limitDate, 'day')) return MISSION_STATUSES.FINISHED;

  return MISSION_STATUSES.ONGOING;
}

/**
 * Returns true when a mission is hidden from volunteers.
 * ListApi auto-parses 'true' -> boolean, so handles both string and boolean.
 *
 * @param {object} mission
 * @returns {boolean}
 */
export function isMissionHidden(mission) {
  const h = mission.Hidden;
  return h === true || String(h).trim().toLowerCase() === 'true';
}

/**
 * Returns true when a mission is open for new registrations:
 *   - Not hidden
 *   - Computed status is Not started or Ongoing
 *   - No RegistrationDeadline, OR today is on or before the deadline
 *
 * Capacity is a separate async check (see isMissionFull in registrations.js).
 *
 * @param {object} mission
 * @param {Date|string} [today]
 * @returns {boolean}
 */
export function isRegistrationOpen(mission, today) {
  if (isMissionHidden(mission)) return false;

  const status = getMissionStatus(mission, today);
  if (status !== MISSION_STATUSES.NOT_STARTED && status !== MISSION_STATUSES.ONGOING) return false;

  const deadline = mission.RegistrationDeadline ? String(mission.RegistrationDeadline).trim() : '';
  if (!deadline) return true;

  const todayDjs = __dayjs(today !== undefined ? today : new Date());
  return !todayDjs.isAfter(deadline, 'day');
}

// ---------------------------------------------------------------------------
// Status badge component
// ---------------------------------------------------------------------------

const STATUS_META = {
  [MISSION_STATUSES.NOT_STARTED]: { label: 'Not started', kind: 'not-started' },
  [MISSION_STATUSES.ONGOING]:     { label: 'Ongoing',     kind: 'ongoing'     },
  [MISSION_STATUSES.PAUSED]:      { label: 'Paused',      kind: 'paused'      },
  [MISSION_STATUSES.CANCELLED]:   { label: 'Cancelled',   kind: 'cancelled'   },
  [MISSION_STATUSES.FINISHED]:    { label: 'Finished',    kind: 'finished'    },
  [REG_STATUSES.ACCEPTED]:        { label: 'Accepted',    kind: 'accepted'    },
  [REG_STATUSES.PENDING]:         { label: 'Pending',     kind: 'pending'     },
};

/**
 * Returns a Container with BEM modifier classes for badge styling.
 * Falls back to a neutral badge for unknown or empty status values.
 *
 * Covers all 5 mission statuses plus registration statuses Accepted/Pending.
 *
 * @param {string} status
 * @returns {Container}
 */
export function statusBadge(status) {
  const meta = STATUS_META[status];
  const label = meta ? meta.label : (status || 'Unknown');
  const kind = meta ? meta.kind : 'unknown';
  return new Container(
    [new Text(label, { type: 'span' })],
    { class: `status-badge status-badge--${kind}` },
  );
}
