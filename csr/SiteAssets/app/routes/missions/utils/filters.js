import { getMissionStatus } from '../../../utils/status.js';
import { str } from './card.js';

// ---------------------------------------------------------------------------
// distinctSortedOptions
//
// Builds a distinct, sorted { label, value }[] from an array of raw values.
// Prefixes the result with an { label: 'All', value: '' } sentinel.
// ---------------------------------------------------------------------------

export function distinctSortedOptions(values) {
  const seen = new Set();
  const unique = [];
  for (const v of values) {
    const s = v == null ? '' : String(v);
    if (s && !seen.has(s)) {
      seen.add(s);
      unique.push(s);
    }
  }
  unique.sort();
  return [{ label: 'All', value: '' }, ...unique.map((v) => ({ label: v, value: v }))];
}

// ---------------------------------------------------------------------------
// buildMissionFilterOptions
//
// Derives filter option arrays from a list of mission items.
// Status options are derived from computed status (getMissionStatus), not raw SP data.
// Returns { statusOptions, sdgOptions, locationOptions, organizationOptions }.
// ---------------------------------------------------------------------------

export function buildMissionFilterOptions(items) {
  const statusOptions = distinctSortedOptions(items.map((i) => getMissionStatus(i)));

  // SDG options: union of SDG1, SDG2, and SDG3 across all items.
  const sdgOptions = distinctSortedOptions([
    ...items.map((i) => i.SDG1),
    ...items.map((i) => i.SDG2),
    ...items.map((i) => i.SDG3),
  ]);

  const locationOptions = distinctSortedOptions(items.map((i) => i.MissionLocation));

  const organizationOptions = distinctSortedOptions(items.map((i) => i.OrganizationName));

  return { statusOptions, sdgOptions, locationOptions, organizationOptions };
}

// ---------------------------------------------------------------------------
// missionMatches
//
// Returns true when item satisfies all filter criteria.
// Empty/falsy criteria are no-ops so callers can pass '' or null to skip.
//
// search:       case-insensitive substring across Title, OrganizationName,
//               MissionName, and MissionLocation.
// status:       matches computed getMissionStatus result.
// sdg:          item matches if any of SDG1/SDG2/SDG3 equals the value.
// location:     exact match on MissionLocation.
// organization: exact match on OrganizationName.
// ---------------------------------------------------------------------------

export function missionMatches(item, { search, status, sdg, location, organization }) {
  const searchTerm = (search || '').toLowerCase().trim();
  if (searchTerm) {
    const haystack = [
      str(item.Title),
      str(item.OrganizationName),
      str(item.MissionName),
      str(item.MissionLocation),
    ]
      .join(' ')
      .toLowerCase();
    if (!haystack.includes(searchTerm)) return false;
  }
  if (status && getMissionStatus(item) !== status) return false;
  if (sdg && str(item.SDG1) !== sdg && str(item.SDG2) !== sdg && str(item.SDG3) !== sdg) return false;
  if (location && str(item.MissionLocation) !== location) return false;
  if (organization && str(item.OrganizationName) !== organization) return false;
  return true;
}
