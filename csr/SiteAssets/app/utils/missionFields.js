// ---------------------------------------------------------------------------
// missionFields.js
//
// Single registry of mission fields shared by the Excel import, the Mission
// editor, and the detail page.
//
// MISSION_SECTIONS:  ordered list of field groups (key + label).
// MISSION_FIELDS:    one entry per Missions schema field (excluding Title).
//
// Field kinds:
//   text | multiline | date | time | number | boolean | choice | url | image
//
// adminOnly fields: StatusOverride, Hidden, Highlighted, HighlightOrder,
//   ImageFile, RegistrationMode.
//
// Fields with cell !== null map to an Excel template cell address
// (column C, same addresses as the existing template). Fields with
// cell: null have no Excel equivalent and are managed via the admin UI.
// ---------------------------------------------------------------------------

import { SDG_GOALS } from './sdgs.js';

/**
 * Ordered list of field sections.
 * Key is used in MISSION_FIELDS.section to group fields.
 * Label is the human-readable heading.
 */
export const MISSION_SECTIONS = [
  { key: 'organization', label: 'Organization' },
  { key: 'overview',     label: 'Mission overview' },
  { key: 'logistics',    label: 'Location and logistics' },
  { key: 'volunteers',   label: 'Volunteer requirements' },
  { key: 'schedule',     label: 'Schedule and capacity' },
  { key: 'publishing',   label: 'Publishing and status' },
];

/**
 * Full field registry for the Missions list (every field except Title).
 *
 * Each entry:
 *   spField    - Internal SP field name (matches setup/schema.js).
 *   label      - Human-readable label for forms and previews.
 *   section    - Section key from MISSION_SECTIONS.
 *   kind       - Control hint: text | multiline | date | time | number |
 *                boolean | choice | url | image.
 *   cell       - Excel template cell address (column C), or null.
 *   options    - Allowed values for 'choice' kind fields.
 *   adminOnly  - True: only visible in the admin editor, not the import preview.
 *   required   - True: must be non-empty for a mission to be valid.
 *   help       - Short inline hint shown below the control.
 */
export const MISSION_FIELDS = [
  // Organization
  {
    spField: 'OrganizationName',
    label: 'Organization name',
    section: 'organization',
    kind: 'text',
    cell: 'C9',
    required: true,
  },
  {
    spField: 'OrganizationDescription',
    label: 'Organization description',
    section: 'organization',
    kind: 'multiline',
    cell: 'C10',
  },
  {
    spField: 'OrganizationWebsite',
    label: 'Organization website',
    section: 'organization',
    kind: 'url',
    cell: 'C11',
  },
  // C12 intentionally skipped per template layout
  {
    spField: 'PointOfContact',
    label: 'Point of contact',
    section: 'organization',
    kind: 'text',
    cell: 'C13',
  },

  // Mission overview
  {
    spField: 'MissionName',
    label: 'Mission name',
    section: 'overview',
    kind: 'text',
    cell: 'C16',
    required: true,
  },
  {
    spField: 'MissionDescription',
    label: 'Mission description',
    section: 'overview',
    kind: 'multiline',
    cell: 'C17',
  },
  // C18 intentionally skipped per template layout
  {
    spField: 'SDG1',
    label: 'SDG 1',
    section: 'overview',
    kind: 'choice',
    cell: 'C19',
    options: ['', ...SDG_GOALS],
  },
  {
    spField: 'SDG2',
    label: 'SDG 2',
    section: 'overview',
    kind: 'choice',
    cell: 'C20',
    options: ['', ...SDG_GOALS],
  },
  {
    spField: 'SDG3',
    label: 'SDG 3',
    section: 'overview',
    kind: 'choice',
    cell: 'C21',
    options: ['', ...SDG_GOALS],
  },
  {
    spField: 'SDGOther',
    label: 'SDG (other / free text)',
    section: 'overview',
    kind: 'text',
    cell: 'C22',
  },
  {
    spField: 'StrategicPriority',
    label: 'Strategic priority (impact area)',
    section: 'overview',
    kind: 'text',
    cell: 'C23',
  },

  // Location and logistics
  {
    spField: 'MissionLocation',
    label: 'Location / Address',
    section: 'logistics',
    kind: 'text',
    cell: 'C25',
  },
  {
    spField: 'TransportationIncluded',
    label: 'Transportation included',
    section: 'logistics',
    kind: 'choice',
    cell: 'C26',
    options: ['Yes', 'No'],
  },

  // Volunteer requirements
  {
    spField: 'VolunteerExpectations',
    label: 'Volunteer expectations',
    section: 'volunteers',
    kind: 'multiline',
    cell: 'C27',
  },
  {
    spField: 'PhysicalVolunteering',
    label: 'Physical / Hands-on volunteering',
    section: 'volunteers',
    kind: 'choice',
    cell: 'C28',
    options: ['Yes', 'No'],
  },
  // C29-C30 intentionally skipped per template layout
  {
    spField: 'Skill1',
    label: 'Skill 1',
    section: 'volunteers',
    kind: 'text',
    cell: 'C31',
  },
  {
    spField: 'Skill2',
    label: 'Skill 2',
    section: 'volunteers',
    kind: 'text',
    cell: 'C32',
  },
  {
    spField: 'Skill3',
    label: 'Skill 3',
    section: 'volunteers',
    kind: 'text',
    cell: 'C33',
  },
  {
    spField: 'LanguageRequirements',
    label: 'Language requirements',
    section: 'volunteers',
    kind: 'text',
    cell: 'C34',
  },
  {
    spField: 'SkillDev1',
    label: 'Skill to be developed 1',
    section: 'volunteers',
    kind: 'text',
    cell: 'C35',
  },
  {
    spField: 'SkillDev2',
    label: 'Skill to be developed 2',
    section: 'volunteers',
    kind: 'text',
    cell: 'C36',
  },
  {
    spField: 'SkillDev3',
    label: 'Skill to be developed 3',
    section: 'volunteers',
    kind: 'text',
    cell: 'C37',
  },
  {
    spField: 'SkillDev4',
    label: 'Skill to be developed 4',
    section: 'volunteers',
    kind: 'text',
    cell: 'C38',
  },

  // Schedule and capacity
  {
    spField: 'StartDate',
    label: 'Start date',
    section: 'schedule',
    kind: 'date',
    cell: null,
    help: 'YYYY-MM-DD. Drives computed status (Not started / Ongoing / Finished).',
  },
  {
    spField: 'EndDate',
    label: 'End date',
    section: 'schedule',
    kind: 'date',
    cell: null,
    help: 'YYYY-MM-DD. Leave blank for single-day missions.',
  },
  {
    spField: 'MissionDuration',
    label: 'Mission duration',
    section: 'schedule',
    kind: 'text',
    cell: 'C39',
  },
  {
    spField: 'DurationNotes',
    label: 'Duration notes',
    section: 'schedule',
    kind: 'text',
    cell: 'C40',
  },
  {
    spField: 'PlannedDays',
    label: 'Planned days',
    section: 'schedule',
    kind: 'date',
    cell: 'C41',
  },
  {
    spField: 'StartingTime',
    label: 'Starting time',
    section: 'schedule',
    kind: 'time',
    cell: 'C42',
  },
  {
    spField: 'EndingTime',
    label: 'Ending time',
    section: 'schedule',
    kind: 'time',
    cell: 'C43',
  },
  {
    spField: 'VolunteersNeeded',
    label: 'Volunteers needed',
    section: 'schedule',
    kind: 'number',
    cell: 'C44',
  },
  {
    spField: 'HoursPerVolunteer',
    label: 'Hours per volunteer',
    section: 'schedule',
    kind: 'number',
    cell: 'C45',
  },
  {
    spField: 'RegistrationDeadline',
    label: 'Registration deadline',
    section: 'schedule',
    kind: 'date',
    cell: 'C46',
  },
  {
    spField: 'RegistrationMode',
    label: 'Registration mode',
    section: 'schedule',
    kind: 'choice',
    cell: null,
    options: ['Auto', 'Validation'],
    adminOnly: true,
    help: 'Auto: volunteers are accepted immediately. Validation: requires admin approval.',
  },

  // Publishing and status
  {
    spField: 'StatusOverride',
    label: 'Status override',
    section: 'publishing',
    kind: 'choice',
    cell: null,
    options: ['', 'Paused', 'Cancelled'],
    adminOnly: true,
    help: 'Leave blank for automatic status computed from start and end dates.',
  },
  {
    spField: 'Hidden',
    label: 'Hidden',
    section: 'publishing',
    kind: 'boolean',
    cell: null,
    adminOnly: true,
    help: 'Hidden missions are invisible to volunteers and excluded from KPIs.',
  },
  {
    spField: 'Highlighted',
    label: 'Highlighted',
    section: 'publishing',
    kind: 'boolean',
    cell: null,
    adminOnly: true,
    help: 'Show this mission in the homepage carousel.',
  },
  {
    spField: 'HighlightOrder',
    label: 'Highlight order',
    section: 'publishing',
    kind: 'number',
    cell: null,
    adminOnly: true,
    help: 'Lower numbers appear first in the carousel.',
  },
  {
    spField: 'ImageFile',
    label: 'Mission image',
    section: 'publishing',
    kind: 'image',
    cell: null,
    adminOnly: true,
    help: 'Shown on the mission card, detail page and homepage carousel. JPG, PNG, WEBP, GIF or SVG, up to 5 MB.',
  },
];
