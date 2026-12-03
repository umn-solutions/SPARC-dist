import {
  defineRoute,
  Container,
  Text,
  LinkButton,
  Toast,
  CurrentUser,
} from '../../libs/nofbiz/nofbiz.base.js';
import { requireAdmin } from '../../utils/auth.js';
import { ensureAdminStyles, adminPage, setPageTitle } from './utils/adminShell.js';
import { loadPlatformKPIs } from '../../utils/kpis.js';
import { getMissionStatus, isMissionHidden, MISSION_STATUSES } from '../../utils/status.js';
import { REG_STATUSES, REGISTRATION_MODES } from '../../utils/registrations.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Admin');

  const user = new CurrentUser();
  if (!requireAdmin(user)) return [];

  await ensureAdminStyles();

  // -------------------------------------------------------------------------
  // Local render helpers
  // -------------------------------------------------------------------------

  const kpiTile = (value, label) =>
    new Container(
      [
        new Text(String(value), { type: 'span', class: 'admin-kpi-tile__value' }),
        new Text(label, { type: 'span', class: 'admin-kpi-tile__label' }),
      ],
      { class: 'admin-kpi-tile' },
    );

  const statTile = (count, label) =>
    new Container(
      [
        new Text(String(count), { type: 'span', class: 'admin-stat-tile__count' }),
        new Text(label, { type: 'span', class: 'admin-stat-tile__label' }),
      ],
      { class: 'admin-stat-tile' },
    );

  const qualityItem = (message) =>
    new Container(
      [new Text(message, { type: 'span' })],
      { class: 'admin-quality-item' },
    );

  // -------------------------------------------------------------------------
  // Data load
  // -------------------------------------------------------------------------

  let missions = [];
  let registrations = [];
  let kpis = { hours: 0, volunteers: 0, missions: 0, organizations: 0 };

  const loading = Toast.loading('Loading dashboard...');
  try {
    ({ kpis, missions, registrations } = await loadPlatformKPIs());
    loading.dismiss();
  } catch (err) {
    console.error('[admin/overview] loadPlatformKPIs failed', err);
    loading.error('Some data failed to load. KPIs may be incomplete.');
  }

  // -------------------------------------------------------------------------
  // KPI tiles
  // -------------------------------------------------------------------------

  const kpiGrid = new Container(
    [
      kpiTile(kpis.hours, 'Hours contributed'),
      kpiTile(kpis.volunteers, 'Volunteers'),
      kpiTile(kpis.missions, 'Active missions'),
      kpiTile(kpis.organizations, 'Organizations'),
    ],
    { class: 'admin-kpi-grid' },
  );

  // -------------------------------------------------------------------------
  // Status breakdown tiles
  // -------------------------------------------------------------------------

  const statusCounts = {
    [MISSION_STATUSES.NOT_STARTED]: 0,
    [MISSION_STATUSES.ONGOING]:     0,
    [MISSION_STATUSES.PAUSED]:      0,
    [MISSION_STATUSES.FINISHED]:    0,
    [MISSION_STATUSES.CANCELLED]:   0,
  };
  for (const m of missions) {
    const s = getMissionStatus(m);
    if (s in statusCounts) statusCounts[s]++;
  }

  const statusStatGrid = new Container(
    [
      statTile(statusCounts[MISSION_STATUSES.NOT_STARTED], 'Not started'),
      statTile(statusCounts[MISSION_STATUSES.ONGOING], 'Ongoing'),
      statTile(statusCounts[MISSION_STATUSES.PAUSED], 'Paused'),
      statTile(statusCounts[MISSION_STATUSES.FINISHED], 'Finished'),
      statTile(statusCounts[MISSION_STATUSES.CANCELLED], 'Cancelled'),
    ],
    { class: 'admin-stat-grid' },
  );

  // -------------------------------------------------------------------------
  // Admin stats tiles
  // -------------------------------------------------------------------------

  const hiddenCount = missions.filter((m) => isMissionHidden(m)).length;
  const highlightedCount = missions.filter((m) => {
    const h = m.Highlighted;
    return h === true || String(h).trim().toLowerCase() === 'true';
  }).length;
  const pendingRegsCount = registrations.filter(
    (r) => String(r.Status) === REG_STATUSES.PENDING,
  ).length;
  const validationModeCount = missions.filter(
    (m) => String(m.RegistrationMode || '').trim() === REGISTRATION_MODES.VALIDATION,
  ).length;

  const adminStatGrid = new Container(
    [
      statTile(pendingRegsCount, 'Pending registrations'),
      statTile(hiddenCount, 'Hidden missions'),
      statTile(highlightedCount, 'Homepage highlights'),
      statTile(validationModeCount, 'Require approval'),
    ],
    { class: 'admin-stat-grid' },
  );

  // -------------------------------------------------------------------------
  // Data quality hints
  // -------------------------------------------------------------------------

  const qualityItems = [];

  const noImageCount = missions.filter(
    (m) => !isMissionHidden(m) && !String(m.ImageFile || '').trim(),
  ).length;
  if (noImageCount > 0) {
    qualityItems.push(qualityItem(`${noImageCount} visible mission(s) have no image.`));
  }

  const noOrgCount = missions.filter(
    (m) => !isMissionHidden(m) && !String(m.OrganizationName || '').trim(),
  ).length;
  if (noOrgCount > 0) {
    qualityItems.push(qualityItem(`${noOrgCount} visible mission(s) missing organization name.`));
  }

  const noDescCount = missions.filter(
    (m) => !isMissionHidden(m) && !String(m.MissionDescription || '').trim(),
  ).length;
  if (noDescCount > 0) {
    qualityItems.push(qualityItem(`${noDescCount} visible mission(s) missing a description.`));
  }

  const qualitySection = new Container(
    [
      new Text('Data quality', { type: 'h2', class: 'section-heading' }),
      qualityItems.length > 0
        ? new Container(qualityItems, { class: 'admin-quality-list' })
        : new Container(
            [new Text('No data quality issues found.', { type: 'p', class: 'empty-state-hint' })],
            { class: 'admin-quality-section' },
          ),
    ],
    { class: 'admin-quality-section' },
  );

  // -------------------------------------------------------------------------
  // Quick actions
  // -------------------------------------------------------------------------

  const quickActions = new Container(
    [
      new LinkButton('Manage missions', 'admin/missions', { variant: 'primary' }),
      new LinkButton('Import from Excel', 'admin/import', { variant: 'secondary' }),
      new LinkButton('Edit homepage', 'admin/homepage', { variant: 'secondary' }),
    ],
    { class: 'admin-quick-actions' },
  );

  // -------------------------------------------------------------------------
  // Page assembly
  // -------------------------------------------------------------------------

  const content = new Container(
    [
      new Text('KPIs', { type: 'h2', class: 'section-heading' }),
      kpiGrid,
      new Text('Mission status', { type: 'h2', class: 'section-heading' }),
      statusStatGrid,
      new Text('Administration', { type: 'h2', class: 'section-heading' }),
      adminStatGrid,
      new Text('Quick actions', { type: 'h2', class: 'section-heading' }),
      quickActions,
      qualitySection,
    ],
    { class: 'admin-overview-content' },
  );

  return adminPage(user, {
    section: 'overview',
    title: 'Overview',
    lead: 'Platform at a glance.',
    content,
  });
});
