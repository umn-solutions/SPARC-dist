import {
  Text,
  Container,
  Card,
  Image,
  Button,
  FormField,
  Toast,
  SiteApi,
  CurrentUser,
  defineRoute,
  FieldLabel,
  ComboBox,
  TextInput,
  TextArea,
  CheckBox,
  LinkButton,
} from '../../libs/nofbiz/nofbiz.base.js';
import { getMissionStatus, MISSION_STATUSES, statusBadge } from '../../utils/status.js';
import { pageShell, setPageTitle } from '../../utils/layout.js';
import {
  getAllMissions,
  visibleMissions as filterVisible,
  missionDisplayTitle,
  formatMissionDates,
  missionImageUrl,
  MISSION_IMAGE_PLACEHOLDER,
} from '../../utils/missions.js';
import { getUserRegistrations, REG_STATUSES } from '../../utils/registrations.js';
import { computeHours } from '../../utils/kpis.js';
import { REGISTRATIONS_LIST, VOLUNTEER_HOURS_LIST, PROFILES_LIST } from '../../utils/constants.js';
import { makeFigure } from '../../utils/figures.js';
import { loadProfile, saveProfile } from '../../utils/profiles.js';
import {
  buildProfileSchema,
  buildCappedCombo,
  WORK_LOCATIONS,
  SDG_GOALS,
  LANGUAGES,
  VOLUNTEERING_EXPERIENCE,
  MISSION_TYPES,
  AVAILABILITY,
  AREAS_OF_IMPACT,
  CSR_PILLARS,
} from './utils/profileSchema.js';
import { TagInput } from './utils/tagInput.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'My Profile');

  // Placeholder doc link URLs -- fill these in before deployment.
  const DATA_PROTECTION_URL = 'https://placeholder.example.com/data-protection';
  const TERMS_URL = 'https://placeholder.example.com/volunteering-terms';

  const user = new CurrentUser();
  const email = user.get('email') || '';
  const displayName = user.get('displayName') || '';
  const employeeId = user.get('employeeId') || '';

  const profileList = new SiteApi().list(PROFILES_LIST);

  // ---- helpers ----------------------------------------------------------------

  const getInitials = (name) => {
    if (!name) return '?';
    const parts = String(name).trim().split(/\s+/);
    if (parts.length === 1) return parts[0].charAt(0).toUpperCase();
    return (parts[0].charAt(0) + parts[parts.length - 1].charAt(0)).toUpperCase();
  };

  const buildAvatar = () => {
    const pictureUrl = user.get('pictureUrl');
    if (pictureUrl) {
      return new Image(pictureUrl, { class: 'profile-avatar', alt: 'Profile photo' });
    }
    return new Container(
      [new Text(getInitials(displayName), { type: 'span', class: 'profile-avatar-initials' })],
      { class: 'profile-avatar-placeholder' },
    );
  };

  // Sidebar read-only label + value row.
  const detailRow = (label, value) =>
    new Container(
      [
        new Text(label, { type: 'span', class: 'profile-detail-label' }),
        new Text(value || '-', { type: 'span', class: 'profile-detail-value' }),
      ],
      { class: 'profile-detail-item' },
    );


  // Renders a label + value row for the profile view section.
  const viewRow = (label, valueNode) =>
    new Container(
      [
        new Text(label, { type: 'span', class: 'profile-detail-label' }),
        valueNode,
      ],
      { class: 'profile-detail-item' },
    );

  // Renders an array of string tags as pills.
  const renderTagPills = (arr) => {
    if (!Array.isArray(arr) || arr.length === 0) {
      return new Text('-', { type: 'span', class: 'profile-detail-value' });
    }
    return new Container(
      arr.map((t) => new Text(String(t), { type: 'span', class: 'mission-tag' })),
      { class: 'mission-tags' },
    );
  };

  // ---- data loading -----------------------------------------------------------

  const allMissions = await getAllMissions();
  const allVisible = filterVisible(allMissions);

  if (allMissions.length === 0) {
    // non-fatal -- profile still renders, missions section shows empty state
  }

  // Load the persisted profile record (null if first visit).
  let record = await loadProfile(profileList, email);

  // Load user's registrations.
  const regList = new SiteApi().list(REGISTRATIONS_LIST);
  const myRegistrations = await getUserRegistrations(regList, email);

  // Load user's volunteer hours (optional -- fall back to [] on failure).
  const myHoursRows = await new SiteApi()
    .list(VOLUNTEER_HOURS_LIST)
    .getItems(
      { UserEmail: email },
      { viewFields: ['MissionId', 'UserEmail', 'Hours'] },
    )
    .catch((err) => {
      console.warn('[Profile] VolunteerHours fetch failed; hours will use HoursPerVolunteer fallback', err);
      return [];
    });

  // Build myMissions: non-hidden missions the user is registered for,
  // augmented with RegistrationStatus from their registration row.
  const involvedIds = new Set(myRegistrations.map((r) => Number(r.MissionId)));
  const statusById = new Map(myRegistrations.map((r) => [Number(r.MissionId), r.Status]));
  const myMissions = allVisible
    .filter((m) => involvedIds.has(Number(m.Id)))
    .map((m) => ({ ...m, RegistrationStatus: statusById.get(Number(m.Id)) || '' }));

  // ---- KPIs -------------------------------------------------------------------

  const missionsJoined = myRegistrations.filter(
    (r) => String(r.Status) === REG_STATUSES.ACCEPTED,
  ).length;

  const totalHours = computeHours(myMissions, myRegistrations, myHoursRows);

  const upcomingCount = myMissions.filter((m) => {
    const s = getMissionStatus(m);
    return s === MISSION_STATUSES.NOT_STARTED || s === MISSION_STATUSES.ONGOING;
  }).length;

  // ---- sidebar ----------------------------------------------------------------

  const groups = user.get('groups') || [];
  const groupItems = groups.map((g) => {
    const title = typeof g === 'string' ? g : (g && (g.Title || g.title)) || '';
    return new Text(title, { type: 'span', class: 'profile-group-tag' });
  });

  const groupsSection =
    groupItems.length > 0
      ? new Card(
          [
            new Text('Groups', { type: 'span', class: 'profile-groups-title' }),
            new Container(groupItems, { class: 'profile-groups' }),
          ],
          { class: 'profile-groups surface' },
        )
      : null;

  const docLinks = new Container(
    [
      new LinkButton('Data protection notice', DATA_PROTECTION_URL, {
        variant: 'secondary',
        target: '_blank',
      }),
      new LinkButton('Volunteering terms and conditions', TERMS_URL, {
        variant: 'secondary',
        target: '_blank',
      }),
    ],
    { class: 'profile-doc-links' },
  );

  // ---- profile section (view/edit toggle) -------------------------------------

  const profileSection = new Container([], { class: 'profile-section' });

  const avatarCard = new Card(
    [
      buildAvatar(),
      new Text(displayName || '-', { type: 'h2', class: 'profile-name' }),
      new Text(user.get('jobTitle') || '-', { type: 'p', class: 'profile-job-title' }),
      new Container(
        [detailRow('Email', email)],
        { class: 'profile-detail-list' },
      ),
    ],
    { class: 'profile-card surface' },
  );

  const noticesCard = new Card(
    [
      new Text('Legal & data protection', { type: 'span', class: 'profile-notices-title' }),
      docLinks,
    ],
    { class: 'profile-notices surface' },
  );

  const sidebarChildren = [avatarCard, profileSection];
  if (groupsSection) sidebarChildren.push(groupsSection);
  sidebarChildren.push(noticesCard);

  const sidebar = new Container(sidebarChildren, { class: 'profile-sidebar' });

  let editState = null;
  let saveBtn = null;

  // ---- view mode --------------------------------------------------------------

  const buildViewChildren = () => {
    const editButton = new Button('Edit profile', {
      variant: 'primary',
      onClickHandler: () => renderEdit(),
    });

    const sectionHeader = new Container(
      [
        new Text('Profile details', { type: 'h2', class: 'profile-section-title' }),
        editButton,
      ],
      { class: 'profile-section-header' },
    );

    const hasValue = (v) => {
      if (v === null || v === undefined) return false;
      if (typeof v === 'boolean' || typeof v === 'number') return true;
      if (typeof v === 'string') return v.length > 0;
      if (Array.isArray(v)) return v.length > 0;
      return false;
    };

    const textRow = (label, value) =>
      hasValue(value)
        ? viewRow(label, new Text(String(value), { type: 'span', class: 'profile-detail-value' }))
        : null;

    const pillsRow = (label, arr) =>
      Array.isArray(arr) && arr.length > 0
        ? viewRow(label, renderTagPills(arr))
        : null;

    const derivedRows = [
      textRow('Name', displayName),
      textRow('Email', email),
      textRow('Employee ID', employeeId),
    ].filter(Boolean);

    const derivedGroup =
      derivedRows.length > 0
        ? new Container(derivedRows, { class: 'profile-view-group surface' })
        : null;

    if (!record) {
      return [
        sectionHeader,
        derivedGroup,
        new Container(
          [
            new Text("You haven't added your preferences yet.", { type: 'p' }),
            new Text('Click Edit profile to add your work, volunteering, and dietary details.', {
              type: 'p',
              class: 'empty-state-hint',
            }),
          ],
          { class: 'empty-state' },
        ),
      ].filter(Boolean);
    }

    const workRows = [
      textRow('Work location', record.WorkLocation),
      textRow('Group entity', record.Entity),
      typeof record.FullRemote === 'boolean'
        ? viewRow('Full remote', new Text(record.FullRemote ? 'Yes' : 'No', { type: 'span', class: 'profile-detail-value' }))
        : null,
      textRow('Skills to develop', record.SkillsToDevelop),
      textRow('Preferred area', record.PreferredArea),
    ].filter(Boolean);

    const workGroup =
      workRows.length > 0
        ? new Card(
            [new Text('Work preferences', { type: 'h3', class: 'profile-form-section-title' }), ...workRows],
            { class: 'profile-view-card surface' },
          )
        : null;

    const volunteeringRows = [
      textRow('Volunteering experience', record.VolunteeringExperience),
      textRow('Preferred mission type', record.PreferredMissionType),
      textRow('Availability', record.Availability),
      textRow('Area of impact', record.AreaOfImpact),
      textRow('CSR pillar', record.CSRPillar),
    ].filter(Boolean);

    const volunteeringGroup =
      volunteeringRows.length > 0
        ? new Card(
            [new Text('Volunteering preferences', { type: 'h3', class: 'profile-form-section-title' }), ...volunteeringRows],
            { class: 'profile-view-card surface' },
          )
        : null;

    const skillsRows = [
      pillsRow('SDGs', record.SDGs),
      pillsRow('Languages', record.Languages),
      pillsRow('Hobbies', record.Hobbies),
      pillsRow('Certifications', record.Certifications),
      pillsRow('Skills', record.Skills),
      hasValue(record.Interests)
        ? viewRow('Interests', new Text(record.Interests, { type: 'p', class: 'profile-view-text' }))
        : null,
    ].filter(Boolean);

    const skillsGroup =
      skillsRows.length > 0
        ? new Card(
            [new Text('Skills and interests', { type: 'h3', class: 'profile-form-section-title' }), ...skillsRows],
            { class: 'profile-view-card surface' },
          )
        : null;

    const dietRows = [
      hasValue(record.DietRequirements)
        ? viewRow('Diet requirements', new Text(record.DietRequirements, { type: 'p', class: 'profile-view-text' }))
        : null,
      hasValue(record.MealsNeeded)
        ? viewRow('Meals needed', new Text(record.MealsNeeded, { type: 'p', class: 'profile-view-text' }))
        : null,
    ].filter(Boolean);

    const dietGroup =
      dietRows.length > 0
        ? new Card(
            [new Text('Dietary preferences', { type: 'h3', class: 'profile-form-section-title' }), ...dietRows],
            { class: 'profile-view-card surface' },
          )
        : null;

    const detailCards = [workGroup, volunteeringGroup, skillsGroup, dietGroup].filter(Boolean);
    const detailGrid =
      detailCards.length > 0 ? new Container(detailCards, { class: 'profile-view-grid' }) : null;

    return [sectionHeader, derivedGroup, detailGrid].filter(Boolean);
  };

  // ---- edit mode --------------------------------------------------------------

  const buildEditChildren = (schema, fields, tagInputs) => {
    const cancelButton = new Button('Cancel', {
      variant: 'secondary',
      onClickHandler: () => renderView(),
    });

    saveBtn = new Button('Save profile', {
      variant: 'primary',
      onClickHandler: () => handleSave(),
    });

    const derivedDisplay = new Container(
      [
        detailRow('Name', displayName),
        detailRow('Email', email),
        detailRow('Employee ID', employeeId),
      ],
      { class: 'profile-view-group surface' },
    );

    const workCard = new Card(
      [
        new Text('Work preferences', { type: 'h3', class: 'profile-form-section-title' }),
        new Container(
          [
            new FieldLabel('Work location', new ComboBox(fields.WorkLocation, WORK_LOCATIONS, { placeholder: 'Select location' }), { position: 'top' }),
            new FieldLabel('Group entity', new TextInput(fields.Entity, { placeholder: 'Enter your entity' }), { position: 'top' }),
            new FieldLabel('Full remote', new CheckBox(fields.FullRemote, {}), { position: 'top' }),
            new FieldLabel('Skills to develop', new TextInput(fields.SkillsToDevelop, { placeholder: 'Skills you want to develop' }), { position: 'top' }),
            new FieldLabel('Preferred area', new TextInput(fields.PreferredArea, { placeholder: 'City or area' }), { position: 'top' }),
          ],
          { class: 'profile-form-grid' },
        ),
      ],
      { class: 'profile-form-card surface' },
    );

    const volunteeringCard = new Card(
      [
        new Text('Volunteering preferences', { type: 'h3', class: 'profile-form-section-title' }),
        new Container(
          [
            new FieldLabel('Volunteering experience', new ComboBox(fields.VolunteeringExperience, VOLUNTEERING_EXPERIENCE, { placeholder: 'Select experience' }), { position: 'top' }),
            new FieldLabel('Preferred mission type', new ComboBox(fields.PreferredMissionType, MISSION_TYPES, { placeholder: 'Select mission type' }), { position: 'top' }),
            new FieldLabel('Availability', new ComboBox(fields.Availability, AVAILABILITY, { placeholder: 'Select availability' }), { position: 'top' }),
            new FieldLabel('Area of impact', new ComboBox(fields.AreaOfImpact, AREAS_OF_IMPACT, { placeholder: 'Select area' }), { position: 'top' }),
            new FieldLabel('CSR pillar', new ComboBox(fields.CSRPillar, CSR_PILLARS, { placeholder: 'Select pillar' }), { position: 'top' }),
          ],
          { class: 'profile-form-grid' },
        ),
      ],
      { class: 'profile-form-card surface' },
    );

    const skillsCard = new Card(
      [
        new Text('Skills and interests', { type: 'h3', class: 'profile-form-section-title' }),
        new Container(
          [
            new FieldLabel('Languages', new ComboBox(fields.Languages, LANGUAGES, { allowMultiple: true, allowCreate: true, allowFiltering: true, placeholder: 'Select or type languages' }), { position: 'top' }),
            new FieldLabel('SDGs (up to 3)', buildCappedCombo(fields.SDGs, SDG_GOALS, 3, { placeholder: 'Select SDGs' }), { position: 'top' }),
            new FieldLabel('Hobbies', tagInputs.Hobbies, { position: 'top' }),
            new FieldLabel('Certifications', tagInputs.Certifications, { position: 'top' }),
            new FieldLabel('Skills', tagInputs.Skills, { position: 'top' }),
            new FieldLabel('Interests', new TextArea(fields.Interests, { rows: 3, placeholder: 'Describe your interests...' }), { position: 'top' }),
          ],
          { class: 'profile-form-grid' },
        ),
      ],
      { class: 'profile-form-card surface' },
    );

    const dietCard = new Card(
      [
        new Text('Dietary preferences', { type: 'h3', class: 'profile-form-section-title' }),
        new Container(
          [
            new FieldLabel('Diet requirements', new TextArea(fields.DietRequirements, { rows: 2, placeholder: 'Any dietary requirements...' }), { position: 'top' }),
            new FieldLabel('Meals needed', new TextArea(fields.MealsNeeded, { rows: 2, placeholder: 'Meal preferences...' }), { position: 'top' }),
          ],
          { class: 'profile-form-grid' },
        ),
      ],
      { class: 'profile-form-card surface' },
    );

    const formActions = new Container(
      [cancelButton, saveBtn],
      { class: 'profile-form-actions' },
    );

    return [derivedDisplay, workCard, volunteeringCard, skillsCard, dietCard, formActions];
  };

  // ---- toggle functions -------------------------------------------------------

  const renderView = () => {
    if (editState) {
      for (const field of Object.values(editState.fields)) {
        field.dispose();
      }
      editState = null;
      saveBtn = null;
    }
    profileSection.children = buildViewChildren();
  };

  const renderEdit = () => {
    const { schema, fields } = buildProfileSchema(record);
    const tagInputs = {
      Hobbies: new TagInput(fields.Hobbies, { placeholder: 'Add hobbies...' }),
      Certifications: new TagInput(fields.Certifications, { placeholder: 'Add certifications...' }),
      Skills: new TagInput(fields.Skills, { placeholder: 'Add skills...' }),
    };
    editState = { schema, fields, tagInputs };
    profileSection.children = buildEditChildren(schema, fields, tagInputs);
  };

  // ---- save handler -----------------------------------------------------------

  const handleSave = async () => {
    if (!editState || !saveBtn) return;

    saveBtn.isLoading = true;

    const isValid = await editState.schema.validateAllAsync();
    if (!isValid) {
      editState.schema.focusOnFirstInvalid();
      Toast.error('Please fix the validation errors before saving.');
      saveBtn.isLoading = false;
      return;
    }

    const loading = Toast.loading('Saving profile...');
    try {
      const payload = editState.schema.parseForList();
      const derived = { Name: displayName, UID: employeeId };
      await saveProfile(profileList, email, derived, payload, record);

      loading.success('Profile saved.');
      record = await loadProfile(profileList, email);
      renderView();
    } catch (err) {
      console.error('[Profile] save failed', err);
      if (err && err.name === 'ConcurrencyConflict') {
        record = await loadProfile(profileList, email);
        loading.error('Profile was updated elsewhere. Please try again.');
      } else {
        loading.error('Could not save profile. Please try again.');
      }
    } finally {
      if (saveBtn) saveBtn.isLoading = false;
    }
  };

  // ---- initial render: view mode ----------------------------------------------

  renderView();

  // ---- KPI tiles --------------------------------------------------------------

  const kpiRow = new Container(
    [
      makeFigure(missionsJoined, 'Missions joined'),
      makeFigure(totalHours, 'Hours volunteered'),
      makeFigure(upcomingCount, 'Upcoming'),
    ],
    { class: 'profile-kpis' },
  );

  // ---- My missions: grouped lists ---------------------------------------------

  const missionsHeader = new Container(
    [
      new Text('My missions', { type: 'h2', class: 'profile-missions-title' }),
      new Text(
        `${myMissions.length} mission${myMissions.length === 1 ? '' : 's'}`,
        { type: 'span', class: 'profile-missions-count' },
      ),
    ],
    { class: 'profile-missions-header' },
  );

  let missionsMain;

  if (myMissions.length === 0) {
    missionsMain = new Container(
      [
        new Text('No missions yet.', { type: 'p' }),
        new LinkButton('Browse the catalog', 'missions', {
          variant: 'secondary',
          class: 'empty-state-link',
        }),
      ],
      { class: 'empty-state' },
    );
  } else {
    // Pre-resolve all thumbnails in parallel.
    const thumbUrls = await Promise.all(myMissions.map((m) => missionImageUrl(m)));
    const thumbById = new Map(
      myMissions.map((m, i) => [String(m.Id), thumbUrls[i] || MISSION_IMAGE_PLACEHOLDER]),
    );

    // Groups: Upcoming (Not started / Ongoing), Past (Finished), Other (Paused / Cancelled).
    const groups = {
      Upcoming: myMissions.filter((m) => {
        const s = getMissionStatus(m);
        return s === MISSION_STATUSES.NOT_STARTED || s === MISSION_STATUSES.ONGOING;
      }),
      Past: myMissions.filter((m) => getMissionStatus(m) === MISSION_STATUSES.FINISHED),
      Other: myMissions.filter((m) => {
        const s = getMissionStatus(m);
        return s === MISSION_STATUSES.PAUSED || s === MISSION_STATUSES.CANCELLED;
      }),
    };

    // Single mission list item: thumbnail + info + link.
    const missionListItem = (m) => {
      const thumb = thumbById.get(String(m.Id)) || MISSION_IMAGE_PLACEHOLDER;
      const datesText = formatMissionDates(m) || 'Dates to be announced';
      const mStatus = getMissionStatus(m);
      const regStatus = m.RegistrationStatus || '';

      const item = new Container(
        [
          new Image(thumb, { class: 'my-mission-thumb', alt: '' }),
          new Container(
            [
              new Container(
                [
                  statusBadge(mStatus),
                  ...(regStatus ? [statusBadge(regStatus)] : []),
                ],
                { class: 'my-mission-badges' },
              ),
              new Text(missionDisplayTitle(m), { type: 'h4', class: 'my-mission-title' }),
              new Text(datesText, { type: 'p', class: 'my-mission-dates' }),
            ],
            { class: 'my-mission-info' },
          ),
          new LinkButton('View details', 'missions/detail', {
            class: 'my-mission-link',
            variant: 'secondary',
            navigationOptions: { query: { id: String(m.Id) } },
          }),
        ],
        { class: 'my-mission-item surface' },
      );
      return item;
    };

    // Build group sections (only non-empty groups are shown).
    const groupSections = Object.entries(groups)
      .filter(([, items]) => items.length > 0)
      .map(([label, items]) =>
        new Container(
          [
            new Text(label, { type: 'h3', class: 'my-missions-group-title' }),
            new Container(items.map(missionListItem), { class: 'my-missions-list' }),
          ],
          { class: 'my-missions-group' },
        ),
      );

    missionsMain = new Container(groupSections, { class: 'my-missions-groups' });
  }

  // ---- main area --------------------------------------------------------------

  const main = new Container(
    [kpiRow, missionsHeader, missionsMain],
    { class: 'profile-main' },
  );

  // ---- page layout ------------------------------------------------------------

  const layout = new Container(
    [sidebar, main],
    { class: 'profile-layout shell' },
  );

  return pageShell(user, 'profile', [layout]);
});
