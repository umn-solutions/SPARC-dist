import {
  defineRoute,
  Container,
  Text,
  Button,
  LinkButton,
  TextInput,
  TextArea,
  FormField,
  ComboBox,
  View,
  TabGroup,
  Toast,
  Router,
  SiteApi,
  CurrentUser,
  escapeHtml,
  __zod as z,
} from '../../../libs/nofbiz/nofbiz.base.js';
import { requireAdmin } from '../../../utils/auth.js';
import { ensureAdminStyles, adminPage, setPageTitle } from '../utils/adminShell.js';
import { SITE_CONTENT, SITE_CONTENT_LIST } from '../../../utils/siteContentDefaults.js';
import { loadSiteContentRows } from '../../../utils/siteContent.js';
import { loadPlatformKPIs } from '../../../utils/kpis.js';
import {
  getAllMissions,
  missionDisplayTitle,
  formatMissionDates,
} from '../../../utils/missions.js';
import { getMissionStatus, isMissionHidden, MISSION_STATUSES, statusBadge } from '../../../utils/status.js';
import { SITE_ASSETS_LIBRARY_TITLE, HOME_MEDIA_FOLDER, MISSIONS_LIST } from '../../../utils/constants.js';
import { uploadFile, buildFileUrl, toSafeFileName } from '../../../utils/documents.js';
import { createImageField } from '../../../utils/imageField.js';
import { formatNumber } from '../../../utils/figures.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Edit homepage');

  const user = new CurrentUser();
  if (!requireAdmin(user)) return [];

  // Groups in page order -- drives the content tab UI section order.
  const GROUP_ORDER = [
    'Banner',
    'Hero',
    'About box',
    'Impact figures',
    'Footer contact',
    'Footer program',
  ];

  // Email validator: empty string is allowed (clears the value).
  const isValidEmailOrEmpty = (val) => {
    if (!val) return true;
    return z.string().email().safeParse(val).success;
  };

  // URL validator: empty string is allowed.
  const isValidUrlOrEmpty = (val) => {
    if (!val) return true;
    return z.string().url().safeParse(val).success;
  };

  await ensureAdminStyles();

  // -------------------------------------------------------------------------
  // Load data in parallel
  // -------------------------------------------------------------------------

  let rowsMap = new Map();
  let allMissions = [];
  let platformKPIs = null;

  const [rowsResult, missionsResult, kpiResult] = await Promise.all([
    loadSiteContentRows().catch((err) => {
      console.error('[homepage.editor] loadSiteContentRows failed', err);
      Toast.error('Could not load content settings.');
      return new Map();
    }),
    getAllMissions().catch((err) => {
      console.error('[homepage.editor] getAllMissions failed', err);
      return [];
    }),
    loadPlatformKPIs().catch((err) => {
      console.error('[homepage.editor] loadPlatformKPIs failed', err);
      return null;
    }),
  ]);

  rowsMap = rowsResult;
  allMissions = missionsResult;
  platformKPIs = kpiResult;

  const contentList = new SiteApi().list(SITE_CONTENT_LIST);

  // -------------------------------------------------------------------------
  // Navigation guard -- set once, evaluated lazily
  // -------------------------------------------------------------------------

  // These are mutable references so the guard function can read the latest state.
  let isContentDirty = false;
  let isCarouselDirty = false;

  Router.setNavigationGuard(() => {
    if (!isContentDirty && !isCarouselDirty) return true;
    return 'You have unsaved changes. Leave this page?';
  });
  config.onCleanup(() => Router.clearNavigationGuard());

  // =========================================================================
  // TAB 1: CONTENT
  // =========================================================================

  // Map of key -> { field | imageFieldObj, kind, dirty } for all content fields.
  // 'field' is a FormField (text/multiline/email/url kinds).
  // 'imageFieldObj' is the createImageField result (image kind).
  const fieldEntries = new Map();

  // Grouped cards by GROUP_ORDER.
  const groupedKeys = new Map();
  for (const group of GROUP_ORDER) {
    groupedKeys.set(group, []);
  }
  for (const [key, meta] of Object.entries(SITE_CONTENT)) {
    const group = meta.group || '';
    if (groupedKeys.has(group)) {
      groupedKeys.get(group).push(key);
    }
  }

  // Build field components for a given key, registering in fieldEntries.
  const buildFieldRow = (key) => {
    const meta = SITE_CONTENT[key];
    if (!meta) return null;

    const existingRow = rowsMap.get(key);
    const storedValue = existingRow ? String(existingRow.Content || '') : '';
    const defaultText = meta.text || '';

    // Reset button: reverts the field to the default text, marks for deletion.
    const resetBtn = new Button('Reset to default', {
      variant: 'secondary',
      class: 'hp-editor__field-reset',
    });

    let inputComponent;

    // controlEl: just the input/image component (no resetBtn inside).
    let controlEl;

    if (meta.kind === 'image') {
      // help intentionally NOT passed -- the outer buildFieldRow renders it once.
      const imgObj = createImageField({
        label: meta.label,
        currentUrl: '',
        placeholderUrl: '',
      });

      // Resolve the stored file name to a URL and pass it to the image field.
      if (storedValue) {
        buildFileUrl(SITE_ASSETS_LIBRARY_TITLE, HOME_MEDIA_FOLDER, storedValue)
          .then((url) => imgObj.setCurrent(url))
          .catch((err) => console.warn('[homepage.editor] image URL resolution failed', { key, err }));
      }

      fieldEntries.set(key, { kind: 'image', imageFieldObj: imgObj });

      resetBtn.setEventHandler('click', () => {
        imgObj.setCurrent('');
        isContentDirty = true;
        const entry = fieldEntries.get(key);
        entry.resetOnSave = true;
      });

      controlEl = imgObj.component;
    } else {
      const validator = meta.kind === 'email'
        ? isValidEmailOrEmpty
        : meta.kind === 'url'
          ? isValidUrlOrEmpty
          : undefined;

      const ff = new FormField({
        value: storedValue,
        validatorCallback: validator,
      });

      config.onCleanup(() => ff.dispose());

      ff.subscribe(() => {
        isContentDirty = true;
      });

      fieldEntries.set(key, { kind: meta.kind, field: ff });

      resetBtn.setEventHandler('click', () => {
        ff.value = defaultText;
        isContentDirty = true;
        const entry = fieldEntries.get(key);
        entry.resetOnSave = defaultText === '';
      });

      const inputProps = { placeholder: defaultText || '', class: 'hp-editor__field-input' };

      if (meta.kind === 'multiline') {
        controlEl = new TextArea(ff, { ...inputProps, rows: 4 });
      } else {
        controlEl = new TextInput(ff, { ...inputProps });
      }
    }

    // Consistent layout for all field kinds:
    //   label
    //   help text
    //   control (input or image component)
    //   actions row (Reset to default, right-aligned)
    return new Container(
      [
        new Text(meta.label, { type: 'label', class: 'hp-editor__field-label' }),
        new Text(meta.placement, { type: 'span', class: 'hp-editor__field-help' }),
        controlEl,
        new Container([resetBtn], { class: 'hp-editor__field-actions' }),
      ],
      { class: 'hp-editor__field' },
    );
  };

  // Build a card for each group.
  const groupCards = GROUP_ORDER.map((group) => {
    const keys = groupedKeys.get(group) || [];
    if (keys.length === 0) return null;

    const fieldRows = keys.map(buildFieldRow).filter(Boolean);

    return new Container(
      [
        new Text(group, { type: 'h3', class: 'hp-editor__group-title' }),
        new Container(fieldRows, { class: 'hp-editor__group-fields' }),
      ],
      { class: 'hp-editor__group surface' },
    );
  }).filter(Boolean);

  // Save content handler.
  const saveContentBtn = new Button('Save content', { variant: 'primary', class: 'hp-editor__save-btn' });

  const handleSaveContent = async () => {
    saveContentBtn.isLoading = true;
    const loading = Toast.loading('Saving...');

    const errors = [];
    let savedCount = 0;

    for (const [key, entry] of fieldEntries.entries()) {
      let newValue = null;
      let shouldSave = false;

      if (entry.kind === 'image') {
        const imgObj = entry.imageFieldObj;
        if (entry.resetOnSave) {
          newValue = '';
          shouldSave = true;
        } else if (imgObj.isDirty) {
          if (imgObj.removed) {
            newValue = '';
            shouldSave = true;
          } else if (imgObj.file) {
            try {
              const result = await uploadFile(
                SITE_ASSETS_LIBRARY_TITLE,
                HOME_MEDIA_FOLDER,
                imgObj.file,
                { fileName: toSafeFileName(imgObj.file.name, 'home') },
              );
              newValue = result.name;
              shouldSave = true;
            } catch (err) {
              console.error(`[homepage.editor] upload failed for key ${key}`, err);
              errors.push(`${SITE_CONTENT[key]?.label || key}: upload failed`);
              continue;
            }
          }
        }
      } else {
        const ff = entry.field;
        const existingRow = rowsMap.get(key);
        const storedValue = existingRow ? String(existingRow.Content || '') : '';
        const currentValue = ff.value;

        if (entry.resetOnSave || currentValue !== storedValue) {
          newValue = entry.resetOnSave ? SITE_CONTENT[key]?.text || '' : currentValue;
          shouldSave = true;
        }
      }

      if (!shouldSave) continue;

      const existingRow = rowsMap.get(key);
      try {
        if (existingRow) {
          await contentList.updateItem(existingRow.Id, { Content: newValue }, existingRow['odata.etag']);
        } else {
          const placement = SITE_CONTENT[key]?.placement || '';
          await contentList.createItem({ Title: key, Content: newValue, Placement: placement });
        }
        savedCount++;
      } catch (err) {
        if (err && err.name === 'ConcurrencyConflict') {
          console.error(`[homepage.editor] ConcurrencyConflict for key ${key}`, err);
          errors.push(`${SITE_CONTENT[key]?.label || key}: modified by another user -- please retry`);
        } else {
          console.error(`[homepage.editor] save failed for key ${key}`, err);
          errors.push(`${SITE_CONTENT[key]?.label || key}: save failed`);
        }
      }
    }

    // Reload rows to get fresh etags after saves.
    try {
      rowsMap = await loadSiteContentRows();
    } catch (err) {
      console.warn('[homepage.editor] row reload after save failed', err);
    }

    if (errors.length === 0) {
      loading.success(savedCount > 0 ? 'Saved' : 'Nothing to save');
      isContentDirty = false;
      Router.clearNavigationGuard();
      // Re-set the guard so it still fires if the user edits again.
      Router.setNavigationGuard(() => {
        if (!isContentDirty && !isCarouselDirty) return true;
        return 'You have unsaved changes. Leave this page?';
      });
    } else {
      loading.error(`${savedCount} saved, ${errors.length} failed`);
      Toast.error('Some fields could not be saved. See console for details.');
    }

    saveContentBtn.isLoading = false;
  };

  saveContentBtn.setEventHandler('click', handleSaveContent);

  const contentTabView = new View(
    [
      new Container(groupCards, { class: 'hp-editor__groups' }),
      new Container(
        [saveContentBtn],
        { class: 'hp-editor__content-actions' },
      ),
    ],
    {},
  );

  // =========================================================================
  // TAB 2: CAROUSEL
  // =========================================================================

  // Sort all missions: highlighted ones by HighlightOrder, rest by title.
  const highlightedMissions = allMissions
    .filter((m) => m.Highlighted === true)
    .sort((a, b) => {
      const oA = parseInt(String(a.HighlightOrder || ''), 10) || 0;
      const oB = parseInt(String(b.HighlightOrder || ''), 10) || 0;
      return oA - oB;
    });

  const nonHighlightedMissions = allMissions
    .filter((m) => m.Highlighted !== true && !isMissionHidden(m) && getMissionStatus(m) !== MISSION_STATUSES.CANCELLED)
    .sort((a, b) => missionDisplayTitle(a).localeCompare(missionDisplayTitle(b)));

  // Working copy -- mutated as the user reorders / adds / removes.
  let carouselList = highlightedMissions.map((m) => ({ mission: m }));

  // Check if a mission "will not appear" on the carousel (warning condition).
  const willNotShow = (m) => isMissionHidden(m) || getMissionStatus(m) === MISSION_STATUSES.CANCELLED;

  // Container for the carousel list; re-rendered on every mutation.
  const carouselListContainer = new Container([], { class: 'hp-editor__carousel-list' });

  // Field for the "Add mission" combo box.
  const addMissionField = new FormField({ value: null });
  config.onCleanup(() => addMissionField.dispose());

  const buildNonHighlightedDataset = () =>
    nonHighlightedMissions
      .filter((m) => !carouselList.some((item) => (item.mission.Id ?? item.mission.ID) === (m.Id ?? m.ID)))
      .map((m) => ({
        label: missionDisplayTitle(m),
        value: String(m.Id ?? m.ID),
      }));

  const addMissionCombo = new ComboBox(addMissionField, buildNonHighlightedDataset(), {
    placeholder: 'Add a mission to the carousel...',
    class: 'hp-editor__add-mission',
    onSelectHandler: (selected) => {
      if (!selected || !selected.value) return;
      const mId = String(selected.value);
      const mission = nonHighlightedMissions.find(
        (m) => String(m.Id ?? m.ID) === mId,
      );
      if (!mission) return;
      carouselList.push({ mission });
      
      isCarouselDirty = true;
      addMissionField.value = null;
      addMissionCombo.dataset = buildNonHighlightedDataset();
      renderCarouselList();
    },
  });

  // Build a row for one highlighted mission in the carousel editor.
  const buildCarouselRow = (item, idx) => {
    const m = item.mission;
    const title = missionDisplayTitle(m);
    const dates = formatMissionDates(m);
    const status = getMissionStatus(m);

    const warningEl = willNotShow(m)
      ? new Container(
          [new Text('Will not appear: mission is hidden or cancelled.', { type: 'span' })],
          { class: 'hp-editor__carousel-warning' },
        )
      : null;

    const infoChildren = [
      new Text(escapeHtml(title), { type: 'span', class: 'hp-editor__carousel-title' }),
      new Container(
        [
          statusBadge(status),
          ...(dates ? [new Text(escapeHtml(dates), { type: 'span', class: 'hp-editor__carousel-dates' })] : []),
        ],
        { class: 'hp-editor__carousel-meta' },
      ),
    ];
    if (warningEl) infoChildren.push(warningEl);

    const moveUpBtn = new Button('Up', {
      variant: 'secondary',
      isDisabled: idx === 0,
      class: 'hp-editor__carousel-action',
    });
    const moveDownBtn = new Button('Down', {
      variant: 'secondary',
      isDisabled: idx === carouselList.length - 1,
      class: 'hp-editor__carousel-action',
    });
    const removeBtn = new Button('Remove', {
      variant: 'secondary',
      class: 'hp-editor__carousel-action hp-editor__carousel-remove',
    });

    moveUpBtn.setEventHandler('click', () => {
      if (idx === 0) return;
      [carouselList[idx - 1], carouselList[idx]] = [carouselList[idx], carouselList[idx - 1]];
      
      isCarouselDirty = true;
      renderCarouselList();
    });

    moveDownBtn.setEventHandler('click', () => {
      if (idx === carouselList.length - 1) return;
      [carouselList[idx], carouselList[idx + 1]] = [carouselList[idx + 1], carouselList[idx]];
      
      isCarouselDirty = true;
      renderCarouselList();
    });

    removeBtn.setEventHandler('click', () => {
      carouselList.splice(idx, 1);
      
      isCarouselDirty = true;
      addMissionCombo.dataset = buildNonHighlightedDataset();
      renderCarouselList();
    });

    return new Container(
      [
        new Text(String(idx + 1), { type: 'span', class: 'hp-editor__carousel-order' }),
        new Container(infoChildren, { class: 'hp-editor__carousel-info' }),
        new Container([moveUpBtn, moveDownBtn, removeBtn], { class: 'hp-editor__carousel-actions' }),
      ],
      { class: `hp-editor__carousel-row${warningEl ? ' hp-editor__carousel-row--warn' : ''}` },
    );
  };

  const renderCarouselList = () => {
    if (!carouselListContainer.isAlive) return;
    if (carouselList.length === 0) {
      carouselListContainer.children = [
        new Text('No highlighted missions. Add missions using the selector below.', {
          type: 'p',
          class: 'hp-editor__carousel-empty',
        }),
      ];
      return;
    }
    carouselListContainer.children = carouselList.map((item, idx) => buildCarouselRow(item, idx));
  };

  renderCarouselList();

  // Save carousel order handler.
  const saveCarouselBtn = new Button('Save order', { variant: 'primary', class: 'hp-editor__save-btn' });

  const handleSaveCarousel = async () => {
    saveCarouselBtn.isLoading = true;
    const loading = Toast.loading('Saving carousel...');

    const missionsList = new SiteApi().list(MISSIONS_LIST);
    const errors = [];
    let savedCount = 0;

    // Compute which missions were in the original highlighted set.
    const originalHighlightedIds = new Set(
      highlightedMissions.map((m) => String(m.Id ?? m.ID)),
    );
    const newHighlightedIds = new Set(
      carouselList.map((item) => String(item.mission.Id ?? item.mission.ID)),
    );

    // 1. Update missions in the new list (set Highlighted=true + HighlightOrder).
    for (let i = 0; i < carouselList.length; i++) {
      const m = carouselList[i].mission;
      const mId = m.Id ?? m.ID;
      const newOrder = String(i + 1);
      const oldOrder = String(m.HighlightOrder || '');
      const wasHighlighted = m.Highlighted === true;

      if (wasHighlighted && oldOrder === newOrder) continue; // unchanged

      try {
        await missionsList.updateItem(mId, {
          Highlighted: 'true',
          HighlightOrder: newOrder,
        }, m['odata.etag']);
        // Update local copy to reflect the write.
        m.Highlighted = true;
        m.HighlightOrder = newOrder;
        savedCount++;
      } catch (err) {
        if (err && err.name === 'ConcurrencyConflict') {
          console.error('[homepage.editor] carousel ConcurrencyConflict', { mId, err });
          errors.push(`"${missionDisplayTitle(m)}": modified by another user`);
        } else {
          console.error('[homepage.editor] carousel save failed', { mId, err });
          errors.push(`"${missionDisplayTitle(m)}": save failed`);
        }
      }
    }

    // 2. Remove Highlighted from missions that are no longer in the list.
    for (const m of highlightedMissions) {
      const mId = String(m.Id ?? m.ID);
      if (newHighlightedIds.has(mId)) continue; // still highlighted
      if (!originalHighlightedIds.has(mId)) continue; // was not originally highlighted

      try {
        await missionsList.updateItem(m.Id ?? m.ID, {
          Highlighted: 'false',
          HighlightOrder: '',
        }, m['odata.etag']);
        m.Highlighted = false;
        m.HighlightOrder = '';
        savedCount++;
      } catch (err) {
        if (err && err.name === 'ConcurrencyConflict') {
          console.error('[homepage.editor] carousel remove ConcurrencyConflict', { mId, err });
          errors.push(`"${missionDisplayTitle(m)}": modified by another user`);
        } else {
          console.error('[homepage.editor] carousel remove failed', { mId, err });
          errors.push(`"${missionDisplayTitle(m)}": remove failed`);
        }
      }
    }

    if (errors.length === 0) {
      loading.success(savedCount > 0 ? 'Carousel saved' : 'Nothing to save');
      
      isCarouselDirty = false;
    } else {
      loading.error(`${savedCount} saved, ${errors.length} failed`);
      Toast.error(`Some missions could not be updated:\n${errors.join('\n')}`);
    }

    saveCarouselBtn.isLoading = false;
  };

  saveCarouselBtn.setEventHandler('click', handleSaveCarousel);

  const carouselTabView = new View(
    [
      new Container(
        [
          new Text('Highlighted missions', { type: 'h3', class: 'hp-editor__section-title' }),
          new Text(
            'Only visible, non-cancelled missions appear on the homepage carousel. ' +
            'Missions marked with a warning will not appear until they are made visible or their status changes.',
            { type: 'p', class: 'hp-editor__section-lead' },
          ),
        ],
        { class: 'hp-editor__section-header' },
      ),
      carouselListContainer,
      new Container(
        [
          new Text('Add mission', { type: 'h4', class: 'hp-editor__subsection-title' }),
          addMissionCombo,
        ],
        { class: 'hp-editor__add-section' },
      ),
      new Container(
        [saveCarouselBtn],
        { class: 'hp-editor__content-actions' },
      ),
    ],
    {},
  );

  // =========================================================================
  // TAB 3: FIGURES (read-only)
  // =========================================================================

  const KPI_DEFINITIONS = [
    {
      key: 'hours',
      label: 'Volunteering hours',
      definition:
        'Estimated total volunteering hours. For finished missions, calculated from ' +
        'HoursPerVolunteer multiplied by accepted registrations. Will be replaced by ' +
        'actual imported data once the hours import feature is available.',
    },
    {
      key: 'volunteers',
      label: 'Volunteers',
      definition:
        'Distinct colleagues who have at least one accepted registration across all missions.',
    },
    {
      key: 'missions',
      label: 'Missions',
      definition:
        'Total missions that are not hidden and not cancelled (includes not started, ongoing, paused, and finished).',
    },
    {
      key: 'organizations',
      label: 'Organizations',
      definition:
        'Distinct partner organizations running at least one visible mission.',
    },
  ];

  const figuresTabChildren = [];

  if (platformKPIs) {
    const kpiValues = platformKPIs.kpis;

    const kpiTiles = KPI_DEFINITIONS.map(({ key, label, definition }) =>
      new Container(
        [
          new Text(formatNumber(kpiValues[key]), { type: 'span', class: 'hp-editor__kpi-value' }),
          new Text(label, { type: 'span', class: 'hp-editor__kpi-label' }),
          new Text(definition, { type: 'p', class: 'hp-editor__kpi-definition' }),
        ],
        { class: 'hp-editor__kpi-tile surface' },
      ),
    );

    figuresTabChildren.push(
      new Container(kpiTiles, { class: 'hp-editor__kpi-grid' }),
    );
  } else {
    figuresTabChildren.push(
      new Text('Platform statistics are unavailable right now.', {
        type: 'p',
        class: 'hp-editor__kpi-unavailable',
      }),
    );
  }

  figuresTabChildren.push(
    new Container(
      [
        new Text('Note on hours data', { type: 'h4', class: 'hp-editor__kpi-note-title' }),
        new Text(
          'The volunteering hours figure is currently an estimate derived from mission records. ' +
          'When the Excel hours import feature becomes available, actual logged hours will ' +
          'replace this estimate automatically.',
          { type: 'p', class: 'hp-editor__kpi-note-body' },
        ),
      ],
      { class: 'hp-editor__kpi-note surface' },
    ),
  );

  const figuresTabView = new View(figuresTabChildren, {});

  // =========================================================================
  // Assemble TabGroup
  // =========================================================================

  const tabs = new TabGroup(
    [
      { key: 'content', label: 'Content', view: contentTabView },
      { key: 'carousel', label: 'Carousel', view: carouselTabView },
      { key: 'figures', label: 'Figures', view: figuresTabView },
    ],
    { class: 'hp-editor__tabs' },
  );

  const viewHomeLink = new LinkButton('View homepage', '/', {
    variant: 'secondary',
    class: 'hp-editor__view-home',
  });

  const content = new Container(
    [
      new Container(
        [viewHomeLink],
        { class: 'hp-editor__toolbar' },
      ),
      tabs,
    ],
    { class: 'hp-editor' },
  );

  return adminPage(user, {
    section: 'homepage',
    title: 'Homepage',
    lead: 'Manage the homepage carousel, text content, and media.',
    content,
  });
});
