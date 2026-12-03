import {
  Text,
  Container,
  Image,
  Toast,
  SiteApi,
  CurrentUser,
  defineRoute,
  FieldLabel,
  FormField,
  TextInput,
  ComboBox,
  resolvePath,
} from '../../libs/nofbiz/nofbiz.base.js';
import { pageShell, setPageTitle } from '../../utils/layout.js';
import {
  getAllMissions,
  visibleMissions,
  sortMissions,
  missionImageUrl,
  MISSION_IMAGE_PLACEHOLDER,
} from '../../utils/missions.js';
import { REG_STATUSES } from '../../utils/registrations.js';
import { REGISTRATIONS_LIST } from '../../utils/constants.js';
import { buildMissionCard } from './utils/card.js';
import { buildMissionFilterOptions, missionMatches } from './utils/filters.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Missions');

  const user = new CurrentUser();
  const siteApi = new SiteApi();

  // -- hero image URL (resolved against app base path) -----------------------

  const heroImageUrl = resolvePath('@/media/missions-hero.svg');

  // -- hero band (always rendered, even on error) ----------------------------

  const heroBand = new Container(
    [
      new Container(
        [
          new Container(
            [
              new Text('Missions', { type: 'h1', class: 'hero__title' }),
              new Text(
                'Browse open volunteering missions and find one that fits your skills and schedule.',
                { type: 'p', class: 'hero__sub' },
              ),
            ],
            { class: 'hero__inner' },
          ),
          new Image(heroImageUrl, { class: 'hero__image', alt: 'Missions' }),
        ],
        { class: 'shell' },
      ),
    ],
    { class: 'hero' },
  );

  // -- fetch missions --------------------------------------------------------

  const allMissions = await getAllMissions();
  const items = sortMissions(visibleMissions(allMissions));

  if (items.length === 0) {
    return pageShell(user, 'missions', [
      heroBand,
      new Container(
        [
          new Text('No missions available.', { type: 'p' }),
          new Text(
            'Check back soon for new volunteering opportunities.',
            { type: 'p', class: 'empty-state-hint' },
          ),
        ],
        { class: 'empty-state shell' },
      ),
    ]);
  }

  // -- fetch accepted registrations (single call, aggregated per mission) ----

  let regRows = [];
  try {
    regRows = await siteApi.list(REGISTRATIONS_LIST).getItems(
      { Status: REG_STATUSES.ACCEPTED },
      { viewFields: ['MissionId', 'Status'] },
    );
  } catch (err) {
    console.warn('[missions.catalog] registrations fetch failed; spot counts unavailable', err);
  }

  // Build accepted count per mission ID string
  const acceptedByMission = new Map();
  for (const r of regRows) {
    const mid = String(r.MissionId || '').trim();
    if (!mid) continue;
    acceptedByMission.set(mid, (acceptedByMission.get(mid) || 0) + 1);
  }

  // -- pre-resolve all mission image URLs in parallel -----------------------

  const imageUrls = await Promise.all(items.map((m) => missionImageUrl(m)));
  const imageUrlByIndex = new Map(items.map((m, i) => [String(m.Id), imageUrls[i] || MISSION_IMAGE_PLACEHOLDER]));

  // -- filter state ----------------------------------------------------------

  const searchField = new FormField({ value: '' });
  const statusField = new FormField({ value: null });
  const sdgField = new FormField({ value: null });
  const locationField = new FormField({ value: null });
  const orgField = new FormField({ value: null });

  config.onCleanup(() => {
    searchField.dispose();
    statusField.dispose();
    sdgField.dispose();
    locationField.dispose();
    orgField.dispose();
  });

  // -- filter options --------------------------------------------------------

  const { statusOptions, sdgOptions, locationOptions, organizationOptions } =
    buildMissionFilterOptions(items);

  // -- count label (children replaced on each filter update) ----------------

  const countLabel = new Container(
    [new Text(`${items.length} mission${items.length === 1 ? '' : 's'}`, { type: 'p', class: 'section-lead' })],
    {},
  );

  // -- card builder helper ---------------------------------------------------

  const makeCard = (m) =>
    buildMissionCard(
      m,
      imageUrlByIndex.get(String(m.Id)) || MISSION_IMAGE_PLACEHOLDER,
      acceptedByMission.get(String(m.Id)) ?? 0,
    );

  // -- grid (children replaced by applyFilters) -----------------------------

  const catalogGrid = new Container(items.map(makeCard), { class: 'catalog-grid' });

  // -- filter logic ----------------------------------------------------------

  function applyFilters() {
    const filtered = items.filter((it) =>
      missionMatches(it, {
        search: searchField.value,
        status: statusField.value?.value ?? '',
        sdg: sdgField.value?.value ?? '',
        location: locationField.value?.value ?? '',
        organization: orgField.value?.value ?? '',
      })
    );

    const n = filtered.length;
    countLabel.children = [
      new Text(`${n} mission${n === 1 ? '' : 's'}`, { type: 'p', class: 'section-lead' }),
    ];

    catalogGrid.children =
      filtered.length === 0
        ? [
            new Container(
              [
                new Text('No missions match your filters.', { type: 'p' }),
                new Text('Try adjusting or clearing the filters above.', { type: 'p', class: 'empty-state-hint' }),
              ],
              { class: 'empty-state' },
            ),
          ]
        : filtered.map(makeCard);
  }

  searchField.subscribe(() => applyFilters());
  statusField.subscribe(() => applyFilters());
  sdgField.subscribe(() => applyFilters());
  locationField.subscribe(() => applyFilters());
  orgField.subscribe(() => applyFilters());

  // -- filter bar ------------------------------------------------------------

  const filterBar = new Container(
    [
      new FieldLabel(
        'Search',
        new TextInput(searchField, {
          placeholder: 'Search title, organization, mission, or location...',
          debounceMs: 250,
        }),
        { position: 'top', class: 'filter-search' },
      ),
      new FieldLabel('Status', new ComboBox(statusField, statusOptions, { placeholder: 'All statuses' }), { position: 'top' }),
      new FieldLabel('SDG', new ComboBox(sdgField, sdgOptions, { placeholder: 'All SDGs' }), { position: 'top' }),
      new FieldLabel('Location', new ComboBox(locationField, locationOptions, { placeholder: 'All locations' }), { position: 'top' }),
      new FieldLabel('Organization', new ComboBox(orgField, organizationOptions, { placeholder: 'All organizations' }), { position: 'top' }),
    ],
    { class: 'catalog-filters surface' },
  );

  const body = new Container([countLabel, filterBar, catalogGrid], { class: 'shell catalog-band' });

  return pageShell(user, 'missions', [heroBand, body]);
});
