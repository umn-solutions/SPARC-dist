import {
  Text,
  Container,
  Image,
  Button,
  ComboBox,
  Modal,
  Dialog,
  Toast,
  SiteApi,
  CurrentUser,
  FormField,
  TextInput,
  TextArea,
  CheckBox,
  FieldLabel,
  extractComboBoxValue,
  defineRoute,
  Router,
  LinkButton,
} from '../../../libs/nofbiz/nofbiz.base.js';
import { getMissionStatus, MISSION_STATUSES, isMissionHidden, isRegistrationOpen, statusBadge } from '../../../utils/status.js';
import { pageShell, setPageTitle } from '../../../utils/layout.js';
import {
  missionDisplayTitle,
  formatDate,
  formatMissionDates,
  missionImageUrl,
  spotsLeft,
  MISSION_IMAGE_PLACEHOLDER,
  getAllMissions,
} from '../../../utils/missions.js';
import { MISSION_SECTIONS, MISSION_FIELDS } from '../../../utils/missionFields.js';
import {
  REG_STATUSES,
  REGISTRATION_MODES,
  DIETARY_OPTIONS,
  getUserRegistration,
  countRegistrations,
  createRegistration,
  cancelRegistration,
  isMissionFull,
} from '../../../utils/registrations.js';
import { loadProfile } from '../../../utils/profiles.js';
import { REGISTRATIONS_LIST, PROFILES_LIST } from '../../../utils/constants.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Mission Detail');

  const user = new CurrentUser();
  const email = user.get('email') || '';
  const name = user.get('displayName') || '';

  // -- not-found helper --

  const renderNotFound = (message) =>
    new Container(
      [
        new Text(message, { type: 'p', class: 'detail-not-found' }),
        new LinkButton('Back to missions', 'missions', {
          class: 'detail-back-link',
        }),
      ],
      { class: 'detail-not-found-shell shell' },
    );

  // -- read query param --

  const id = Router.queryParams.get('id');
  if (!id) {
    return pageShell(user, 'missions', [renderNotFound('No mission selected.')]);
  }

  // -- fetch mission --

  let item;
  try {
    // Id is a Counter field; getItems CAML filter on Id is unreliable.
    // Fetch all items and match in JS -- list is small.
    const all = await getAllMissions();
    item = all.find((m) => String(m.Id) === String(id));
  } catch (err) {
    console.error('[missions/detail] fetch failed', { id, err });
    Toast.error('Failed to load mission. Please try again.');
    return pageShell(user, 'missions', [renderNotFound('Could not load this mission.')]);
  }

  // Hidden missions and unknown ids are invisible to volunteers.
  if (!item || isMissionHidden(item)) {
    return pageShell(user, 'missions', [renderNotFound('Mission not found.')]);
  }

  // -- set dynamic title --

  const title = missionDisplayTitle(item);
  setPageTitle(config, title || 'Mission Detail');

  // -- computed status and registration mode --

  const computedStatus = getMissionStatus(item);

  const mode =
    String(item.RegistrationMode || '').trim() === REGISTRATION_MODES.VALIDATION
      ? REGISTRATION_MODES.VALIDATION
      : REGISTRATION_MODES.AUTO;

  // -- registration setup --

  const regList = new SiteApi().list(REGISTRATIONS_LIST);
  const profileList = new SiteApi().list(PROFILES_LIST);

  const transportField = new FormField({ value: false });
  const dietField = new FormField({ value: [] });
  const notesField = new FormField({ value: '' });

  config.onCleanup(() => {
    transportField.dispose();
    dietField.dispose();
    notesField.dispose();
  });

  let currentReg = null;
  let regCount = 0;

  const [fetchedReg, fetchedCount, profile] = await Promise.all([
    getUserRegistration(regList, id, email),
    countRegistrations(regList, id, REG_STATUSES.ACCEPTED),
    loadProfile(profileList, email),
  ]);

  currentReg = fetchedReg;
  regCount = fetchedCount;

  // The options actually passed to the dietary ComboBox.
  let dietOptions = DIETARY_OPTIONS;

  // Pre-fill dietary preferences from saved profile (if available).
  const savedDiet = profile && profile.DietRequirements
    ? String(profile.DietRequirements).trim()
    : '';
  if (savedDiet) {
    const toDietOption = (s) => (s ? { label: String(s), value: String(s) } : null);
    const known = DIETARY_OPTIONS.some((o) => o.toLowerCase() === savedDiet.toLowerCase());
    if (!known) dietOptions = [savedDiet, ...DIETARY_OPTIONS];
    dietField.value = [toDietOption(savedDiet)];
  }

  // -- registration modal (lazy-mounted) --

  const modal = new Modal([], {
    containerSelector: '#root',
    backdrop: true,
    closeOnFocusLoss: false,
  });

  // -- cancel-confirmation dialog --

  const dialogConfirmBtn = new Button('Yes, cancel', { variant: 'danger' });
  const dialogDismissBtn = new Button('Keep registration', { variant: 'secondary' });

  const cancelConfirmDialog = new Dialog({
    containerSelector: '#root',
    title: 'Cancel registration',
    content: new Text(
      'Are you sure you want to cancel your registration for this mission? This cannot be undone.',
      { type: 'p', class: 'dialog-body-text' },
    ),
    footer: new Container(
      [dialogConfirmBtn, dialogDismissBtn],
      { class: 'modal-footer' },
    ),
    variant: 'warning',
  });

  dialogDismissBtn.onClickHandler = () => cancelConfirmDialog.close();

  dialogConfirmBtn.onClickHandler = async () => {
    if (!currentReg) {
      cancelConfirmDialog.close();
      return;
    }
    const reg = currentReg;
    dialogConfirmBtn.isLoading = true;
    const loading = Toast.loading('Cancelling registration...');
    try {
      await cancelRegistration(regList, reg.Id, reg['odata.etag']);
      currentReg = null;
      const freshCount = await countRegistrations(regList, id, REG_STATUSES.ACCEPTED);
      regCount = freshCount;
      loading.success('Registration cancelled.');
      cancelConfirmDialog.close();
      const nowFull =
        mode === REGISTRATION_MODES.AUTO &&
        freshCount !== Infinity &&
        isMissionFull(item.VolunteersNeeded, freshCount);
      modal.children = nowFull ? buildFullPanel() : buildFormPanel();
      refreshCTA();
    } catch (err) {
      console.error('[detail/cancel] cancelRegistration failed', { id, err });
      if (err && err.name === 'ConcurrencyConflict') {
        currentReg = await getUserRegistration(regList, id, email);
        loading.error('Registration state changed. Please close and try again.');
      } else {
        loading.error('Could not cancel registration. Please try again.');
      }
    } finally {
      dialogConfirmBtn.isLoading = false;
    }
  };

  // -- panel builders --

  const buildFormPanel = () => {
    const submitBtn = new Button('Register', { variant: 'primary' });
    const closeBtn = new Button('Close', { variant: 'secondary' });

    submitBtn.onClickHandler = async () => {
      submitBtn.isLoading = true;
      const loading = Toast.loading('Registering...');
      try {
        const preCheck = await getUserRegistration(regList, id, email);
        if (preCheck) {
          Toast.info('You are already registered for this mission.');
          currentReg = preCheck;
          loading.dismiss();
          modal.children = buildRegisteredPanel();
          refreshCTA();
          return;
        }

        const regStatus =
          mode === REGISTRATION_MODES.VALIDATION
            ? REG_STATUSES.PENDING
            : REG_STATUSES.ACCEPTED;

        await createRegistration(regList, {
          missionId: id,
          missionTitle: title,
          email,
          name,
          transportNeeded: transportField.value,
          dietaryPreferences: extractComboBoxValue(dietField.value),
          notes: notesField.value,
          status: regStatus,
        });

        currentReg = await getUserRegistration(regList, id, email);

        if (mode === REGISTRATION_MODES.AUTO) {
          regCount += 1;
        }

        const successMsg =
          mode === REGISTRATION_MODES.VALIDATION
            ? 'Registration submitted - pending approval.'
            : 'You are registered.';
        loading.success(successMsg);

        if (currentReg) {
          modal.children = buildRegisteredPanel();
        } else {
          modal.close();
        }
        refreshCTA();
      } catch (err) {
        console.error('[detail/register] createRegistration failed', { id, err });
        if (err && err.name === 'ConcurrencyConflict') {
          loading.error('Registration conflict. Please try again.');
        } else {
          loading.error('Could not register. Please try again.');
        }
      } finally {
        submitBtn.isLoading = false;
      }
    };

    closeBtn.onClickHandler = () => modal.close();

    return [
      new Text('Register for this mission', { type: 'h2', class: 'modal-heading' }),
      new Text(
        `Registering as ${name} (${email})`,
        { type: 'p', class: 'modal-registering-as' },
      ),
      new Container(
        [
          new FieldLabel(
            'I need transportation arranged',
            new CheckBox(transportField, {}),
            { position: 'right', class: 'modal-transport-label' },
          ),
          new FieldLabel(
            'Dietary preferences',
            new ComboBox(dietField, dietOptions, {
              allowMultiple: true,
              allowFiltering: true,
              allowCreate: true,
              placeholder: 'Select or type preferences',
            }),
            { position: 'top', class: 'modal-field modal-field-combo' },
          ),
          new FieldLabel(
            'Notes',
            new TextArea(notesField, {
              placeholder: 'Anything else the organiser should know? (optional)',
              rows: 3,
            }),
            { position: 'top', class: 'modal-field' },
          ),
          new Container(
            [submitBtn, closeBtn],
            { class: 'modal-footer' },
          ),
        ],
        { class: 'modal-form' },
      ),
    ];
  };

  const buildRegisteredPanel = () => {
    const isPending = currentReg && String(currentReg.Status) === REG_STATUSES.PENDING;
    const headingText = isPending ? 'Registration pending approval' : 'You are registered';
    const subText = isPending
      ? `Application submitted as ${name} (${email})`
      : `Registered as ${name} (${email})`;

    const showTransport = currentReg && String(currentReg.TransportNeeded) === 'true';
    const dietaryRaw = currentReg ? currentReg.DietaryPreferences : null;
    const dietary = Array.isArray(dietaryRaw)
      ? dietaryRaw.join(', ')
      : String(dietaryRaw || '').trim();
    const notes = currentReg ? String(currentReg.Notes || '').trim() : '';

    const summaryItems = [
      new Container(
        [
          new Text('Transportation', { type: 'span', class: 'modal-reg-summary-label' }),
          new Text(
            showTransport ? 'Requested' : 'Not needed',
            { type: 'span', class: 'modal-reg-summary-value' },
          ),
        ],
        { class: 'modal-reg-summary-item' },
      ),
      isPending
        ? new Container(
            [
              new Text('Status', { type: 'span', class: 'modal-reg-summary-label' }),
              new Text('Pending approval', { type: 'span', class: 'modal-reg-summary-value' }),
            ],
            { class: 'modal-reg-summary-item' },
          )
        : null,
      dietary
        ? new Container(
            [
              new Text('Dietary preferences', { type: 'span', class: 'modal-reg-summary-label' }),
              new Text(dietary, { type: 'span', class: 'modal-reg-summary-value' }),
            ],
            { class: 'modal-reg-summary-item' },
          )
        : null,
      notes
        ? new Container(
            [
              new Text('Notes', { type: 'span', class: 'modal-reg-summary-label' }),
              new Text(notes, { type: 'span', class: 'modal-reg-summary-value' }),
            ],
            { class: 'modal-reg-summary-item' },
          )
        : null,
    ].filter(Boolean);

    const cancelRegBtn = new Button('Cancel registration', { variant: 'danger' });
    const closeBtn = new Button('Close', { variant: 'secondary' });

    cancelRegBtn.onClickHandler = () => {
      if (!cancelConfirmDialog.isAlive) cancelConfirmDialog.render();
      cancelConfirmDialog.open();
    };
    closeBtn.onClickHandler = () => modal.close();

    return [
      new Text(headingText, { type: 'h2', class: 'modal-heading' }),
      new Text(subText, { type: 'p', class: 'modal-registering-as' }),
      new Container(summaryItems, { class: 'modal-reg-summary' }),
      new Container(
        [cancelRegBtn, closeBtn],
        { class: 'modal-footer' },
      ),
    ];
  };

  const buildFullPanel = () => {
    const closeBtn = new Button('Close', { variant: 'secondary' });
    closeBtn.onClickHandler = () => modal.close();
    return [
      new Text('Mission full', { type: 'h2', class: 'modal-heading' }),
      new Text(
        'All volunteer spots for this mission have been filled. Check back later or explore other opportunities.',
        { type: 'p', class: 'modal-full-notice' },
      ),
      new Container([closeBtn], { class: 'modal-footer' }),
    ];
  };

  // -- open modal with correct state --

  const openModal = () => {
    if (currentReg) {
      modal.children = buildRegisteredPanel();
    } else if (
      mode === REGISTRATION_MODES.AUTO &&
      isMissionFull(item.VolunteersNeeded, regCount)
    ) {
      modal.children = buildFullPanel();
    } else {
      modal.children = buildFormPanel();
    }
    if (!modal.isAlive) modal.render();
    modal.open();
  };

  // -- CTA: determine register button label and state -----------------------

  // States with reasons (matches requirements):
  //   open          -> 'Register'
  //   registered    -> 'Manage registration'
  //   pending       -> 'Pending approval'
  //   full          -> 'This mission is full'
  //   deadline past -> 'Registrations closed on <date>'
  //   paused        -> 'This mission is paused'
  //   cancelled     -> 'This mission was cancelled'
  //   finished      -> 'This mission has ended'

  const { PAUSED, CANCELLED, FINISHED, NOT_STARTED, ONGOING } = MISSION_STATUSES;

  const regOpen = isRegistrationOpen(item);
  const deadline = String(item.RegistrationDeadline || '').trim();

  // Build a fresh CTA button reflecting the current registration/status state.
  // Called once on initial render and again after any state change (register /
  // cancel) so the variant (primary vs secondary) always resets correctly.
  const buildCTA = () => {
    let label;
    let disabled = false;

    const nowFull =
      mode === REGISTRATION_MODES.AUTO &&
      regCount !== Infinity &&
      isMissionFull(item.VolunteersNeeded, regCount);

    if (currentReg) {
      const isPending = String(currentReg.Status) === REG_STATUSES.PENDING;
      label = isPending ? 'Pending approval' : 'Manage registration';
      // Still clickable to view / cancel
    } else if (computedStatus === CANCELLED) {
      label = 'This mission was cancelled';
      disabled = true;
    } else if (computedStatus === FINISHED) {
      label = 'This mission has ended';
      disabled = true;
    } else if (computedStatus === PAUSED) {
      label = 'This mission is paused';
      disabled = true;
    } else if (!regOpen && deadline) {
      // Status is active (NOT_STARTED / ONGOING) but deadline has passed.
      label = `Registrations closed on ${formatDate(deadline)}`;
      disabled = true;
    } else if (nowFull) {
      label = 'This mission is full';
      // Clickable to show full panel
    } else if (regOpen) {
      label = 'Register';
    } else {
      label = 'Registrations closed';
      disabled = true;
    }

    const btn = new Button(label, {
      variant: currentReg ? 'secondary' : 'primary',
      isDisabled: disabled,
    });
    btn.onClickHandler = () => {
      if (disabled) return;
      openModal();
    };
    return btn;
  };

  // Container wrapping the CTA -- use .children setter to replace the button
  // when registration state changes so the variant resets to primary correctly.
  const ctaWrap = new Container([buildCTA()], { class: 'detail-cta-wrap' });

  const refreshCTA = () => {
    if (ctaWrap.isAlive) ctaWrap.children = [buildCTA()];
  };

  // -- hero image --

  const heroImg = await missionImageUrl(item);
  const hasHeroImg = heroImg !== MISSION_IMAGE_PLACEHOLDER;

  // -- hero spots summary ---------------------------------------------------

  const left = spotsLeft(item, regCount);
  let spotsText;
  if (left === null) {
    spotsText = 'Open to all';
  } else if (left === 0) {
    spotsText = 'Full';
  } else {
    spotsText = `${left} spot${left === 1 ? '' : 's'} left`;
  }

  const datesText = formatMissionDates(item) || 'Dates to be announced';
  const locationText = String(item.MissionLocation || '').trim();

  const heroMeta = new Container(
    [
      statusBadge(computedStatus),
      new Text(datesText, { type: 'span', class: 'detail-hero-date' }),
      ...(locationText
        ? [new Text(locationText, { type: 'span', class: 'detail-hero-location' })]
        : []),
      new Text(spotsText, { type: 'span', class: 'detail-hero-spots' }),
    ],
    { class: 'detail-hero-meta' },
  );

  // SDG tags
  const tagSpans = [];
  if (item.SDG1) tagSpans.push(new Text(String(item.SDG1), { type: 'span', class: 'mission-tag' }));
  if (item.SDG2) tagSpans.push(new Text(String(item.SDG2), { type: 'span', class: 'mission-tag' }));
  if (item.SDG3) tagSpans.push(new Text(String(item.SDG3), { type: 'span', class: 'mission-tag' }));

  const orgName = String(item.OrganizationName || '').trim();

  const heroInner = new Container(
    [
      new Text(title, { type: 'h1', class: 'detail-hero-title' }),
      orgName
        ? new Text(orgName, { type: 'p', class: 'detail-hero-organization' })
        : null,
      heroMeta,
      tagSpans.length > 0
        ? new Container(tagSpans, { class: 'mission-tags' })
        : null,
      ctaWrap,
    ].filter(Boolean),
    { class: 'detail-hero-inner shell' },
  );

  const heroImageBand = hasHeroImg
    ? new Container(
        [
          new Image(heroImg, {
            class: 'detail-hero-cover',
            alt: title || 'Mission image',
          }),
        ],
        { class: 'detail-hero-cover-wrap shell' },
      )
    : null;

  const heroBand = new Container(
    [heroInner, ...(heroImageBand ? [heroImageBand] : [])],
    { class: 'detail-hero' },
  );

  // -- body sections from MISSION_FIELDS ------------------------------------

  // Sections to show to volunteers (exclude 'publishing' and adminOnly fields).
  const EXCLUDED_SECTIONS = new Set(['publishing']);

  // Helper: label + value row. Returns null when value is empty.
  const fieldRow = (label, value, kind) => {
    const display = String(value == null ? '' : value).trim();
    if (!display) return null;

    if (kind === 'url') {
      return new Container(
        [
          new Text(label, { type: 'span', class: 'detail-label' }),
          new LinkButton(display, display, {
            class: 'detail-link',
            target: '_blank',
          }),
        ],
        { class: 'detail-row' },
      );
    }

    if (kind === 'multiline') {
      return new Container(
        [
          new Text(label, { type: 'span', class: 'detail-label' }),
          new Text(display, { type: 'p', class: 'detail-value detail-value--multi' }),
        ],
        { class: 'detail-row' },
      );
    }

    return new Container(
      [
        new Text(label, { type: 'span', class: 'detail-label' }),
        new Text(display, { type: 'span', class: 'detail-value' }),
      ],
      { class: 'detail-row' },
    );
  };

  // Build body sections from registry
  const bodySections = [];

  for (const section of MISSION_SECTIONS) {
    if (EXCLUDED_SECTIONS.has(section.key)) continue;

    const sectionFields = MISSION_FIELDS.filter(
      (f) => f.section === section.key && !f.adminOnly,
    );

    const rows = sectionFields
      .map((f) => {
        // For date kinds, format nicely
        if (f.kind === 'date') {
          const raw = String(item[f.spField] || '').trim();
          return fieldRow(f.label, raw ? formatDate(raw) : '', f.kind);
        }
        // For boolean kinds, show as Yes/No
        if (f.kind === 'boolean') {
          const val = item[f.spField];
          if (val === null || val === undefined || val === '') return null;
          const display = val === true || String(val).toLowerCase() === 'true' ? 'Yes' : 'No';
          return fieldRow(f.label, display, 'text');
        }
        return fieldRow(f.label, item[f.spField], f.kind);
      })
      .filter(Boolean);

    if (rows.length === 0) continue;

    bodySections.push(
      new Container(
        [
          new Text(section.label, { type: 'h2', class: 'detail-section-title' }),
          new Container(rows, { class: 'detail-section-body' }),
        ],
        { class: 'detail-section surface' },
      ),
    );
  }

  // -- testimonials section (kept as-is) ------------------------------------

  const sampleTestimonials = [
    {
      quote:
        'Taking part in this mission gave me hands-on experience I could not have gained anywhere else. The team was welcoming and the impact felt real.',
      name: 'A. Martin',
      role: 'Volunteer, 2023',
    },
    {
      quote:
        'I appreciated the clear structure and the support provided throughout the mission. It was well-organised and genuinely rewarding.',
      name: 'C. Dupont',
      role: 'Volunteer, 2023',
    },
    {
      quote:
        'The skills I developed here have been directly useful in my day-to-day work. I would recommend this kind of engagement to any colleague.',
      name: 'R. Santos',
      role: 'Volunteer, 2024',
    },
  ];

  const testimonialCard = (t) =>
    new Container(
      [
        new Text(t.quote, { type: 'p', class: 'testimonial-quote' }),
        new Container(
          [
            new Text(t.name, { type: 'span', class: 'testimonial-name' }),
            new Text(t.role, { type: 'span', class: 'testimonial-role' }),
          ],
          { class: 'testimonial-attribution' },
        ),
      ],
      { class: 'testimonial-card surface' },
    );

  const testimonialsSection = new Container(
    [
      new Text('Testimonials', { type: 'h2', class: 'detail-section-title' }),
      new Text(
        'Sample testimonials shown as a preview. Actual volunteer testimonials will appear here once the feature is active.',
        { type: 'p', class: 'testimonials-notice' },
      ),
      new Container(
        sampleTestimonials.map(testimonialCard),
        { class: 'testimonials-grid' },
      ),
    ],
    { class: 'detail-section testimonials-section' },
  );

  const body = new Container(
    [
      new Container(
        [
          new LinkButton('Back to missions', 'missions', { class: 'detail-back-link' }),
          ...bodySections,
          testimonialsSection,
        ],
        { class: 'detail-body shell' },
      ),
    ],
    { class: 'detail-body-band' },
  );

  return pageShell(user, 'missions', [heroBand, body]);
});
