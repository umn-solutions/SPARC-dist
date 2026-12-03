import {
  Text,
  Container,
  Card,
  Image,
  Router,
} from '../../../libs/nofbiz/nofbiz.base.js';
import { getMissionStatus, isRegistrationOpen, statusBadge } from '../../../utils/status.js';
import {
  missionDisplayTitle,
  formatDate,
  formatMissionDates,
  spotsLeft,
  MISSION_IMAGE_PLACEHOLDER,
} from '../../../utils/missions.js';

// ---------------------------------------------------------------------------
// str -- exported; used by filters.js
// ---------------------------------------------------------------------------

/** Coerces null/undefined to empty string. */
export function str(v) {
  return v == null ? '' : String(v);
}

// ---------------------------------------------------------------------------
// chip -- two-line key/value pill
// ---------------------------------------------------------------------------

/** Renders a two-line chip (label on top, value below). */
export function chip(label, value) {
  return new Container(
    [
      new Text(label, { type: 'span', class: 'chip-label' }),
      new Text(str(value) || '-', { type: 'span', class: 'chip-value' }),
    ],
    { class: 'chip' },
  );
}

// ---------------------------------------------------------------------------
// buildMissionCard
//
// Builds a clickable summary card for the missions catalog.
//
// @param {object}      item          - Mission item from the SP list.
// @param {string}      imageUrl      - Pre-resolved URL (missionImageUrl or placeholder).
// @param {number|null} acceptedCount - Number of accepted registrations (null = unknown).
// ---------------------------------------------------------------------------

export function buildMissionCard(item, imageUrl, acceptedCount) {
  const title = missionDisplayTitle(item);

  // SDG tags
  const tagSpans = [];
  if (item.SDG1) tagSpans.push(new Text(str(item.SDG1), { type: 'span', class: 'mission-tag' }));
  if (item.SDG2) tagSpans.push(new Text(str(item.SDG2), { type: 'span', class: 'mission-tag' }));
  if (item.SDG3) tagSpans.push(new Text(str(item.SDG3), { type: 'span', class: 'mission-tag' }));

  const computedStatus = getMissionStatus(item);

  // Spots label: 'N spots left' | 'Full' | 'Open to all'
  const left = acceptedCount != null ? spotsLeft(item, acceptedCount) : null;
  let spotsLabel;
  if (left === null) {
    spotsLabel = 'Open to all';
  } else if (left === 0) {
    spotsLabel = 'Full';
  } else {
    spotsLabel = `${left} spot${left === 1 ? '' : 's'} left`;
  }

  // 'Register by' line: show when a deadline exists and registration is open
  const deadline = str(item.RegistrationDeadline).trim();
  const regOpen = isRegistrationOpen(item);
  const registerByText = deadline && regOpen ? `Register by ${formatDate(deadline)}` : '';

  const img = new Image(imageUrl || MISSION_IMAGE_PLACEHOLDER, {
    class: 'mission-card-img',
    alt: title || 'Mission image',
  });

  const cardBody = new Container(
    [
      new Container(
        [
          statusBadge(computedStatus),
          new Text(title, { type: 'h3', class: 'mission-title' }),
          new Text(str(item.OrganizationName), { type: 'p', class: 'mission-organization' }),
          tagSpans.length > 0
            ? new Container(tagSpans, { class: 'mission-tags' })
            : new Container([], { class: 'mission-tags' }),
        ],
        { class: 'mission-header' },
      ),
      new Container(
        [
          chip('Location', item.MissionLocation || '-'),
          chip('Dates', formatMissionDates(item) || 'Dates to be announced'),
          chip('Spots', spotsLabel),
          ...(registerByText ? [chip('Registration', registerByText)] : []),
        ],
        { class: 'chip-row' },
      ),
    ],
    { class: 'mission-card-body' },
  );

  const card = new Card(
    [img, cardBody],
    { class: 'summary-card summary-card--clickable surface' },
  );
  card.onClickHandler = () => {
    Router.navigateTo('missions/detail', { query: { id: String(item.Id) } });
  };
  return card;
}
