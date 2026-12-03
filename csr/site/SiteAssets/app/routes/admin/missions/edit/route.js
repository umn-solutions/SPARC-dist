import {
  defineRoute,
  Container,
  Card,
  Text,
  Button,
  LinkButton,
  TextInput,
  TextArea,
  DateInput,
  CheckBox,
  ComboBox,
  FieldLabel,
  Toast,
  Dialog,
  SiteApi,
  CurrentUser,
  FormField,
  FormSchema,
  Router,
  __zod as z,
  extractComboBoxValue,
} from '../../../../libs/nofbiz/nofbiz.base.js';
import { requireAdmin } from '../../../../utils/auth.js';
import { ensureAdminStyles, adminPage, setPageTitle } from '../../utils/adminShell.js';
import {
  getMissionById,
  buildMissionTitle,
  missionImageUrl,
  uploadMissionImage,
  deleteMissionCascade,
  MISSION_IMAGE_PLACEHOLDER,
} from '../../../../utils/missions.js';
import { MISSION_SECTIONS, MISSION_FIELDS } from '../../../../utils/missionFields.js';
import { getMissionStatus, isMissionHidden, statusBadge, MISSION_STATUSES } from '../../../../utils/status.js';
import { getMissionRegistrations, REG_STATUSES } from '../../../../utils/registrations.js';
import { deleteFile } from '../../../../utils/documents.js';
import { createImageField } from '../../../../utils/imageField.js';
import { MISSIONS_LIST, REGISTRATIONS_LIST, DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER } from '../../../../utils/constants.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Mission editor');

  const user = new CurrentUser();
  if (!requireAdmin(user)) return [];

  await ensureAdminStyles();

  // -------------------------------------------------------------------------
  // Load mission for edit vs create
  // -------------------------------------------------------------------------

  const idParam = Router.queryParams.get('id') || '';
  const isEdit = !!idParam;

  let mission = null;
  if (isEdit) {
    mission = await getMissionById(idParam);
    if (!mission) {
      setPageTitle(config, 'Mission not found');
      return adminPage(user, {
        section: 'missions',
        title: 'Mission not found',
        content: new Container(
          [
            new Text('The requested mission could not be found.', { type: 'p' }),
            new Container(
              [new LinkButton('Back to missions', 'admin/missions', { variant: 'secondary' })],
              { class: 'editor-form-actions' },
            ),
          ],
          { class: 'editor-form' },
        ),
      });
    }
  }

  setPageTitle(config, isEdit ? 'Edit mission' : 'New mission');

  const missionsApi = new SiteApi().list(MISSIONS_LIST);

  // Current etag (mutable -- updated after each successful save)
  let currentEtag = isEdit ? mission['odata.etag'] : '';

  // -------------------------------------------------------------------------
  // Field definitions helpers
  // -------------------------------------------------------------------------

  const urlValidator = (v) => {
    const val = String(v || '').trim();
    if (!val) return true;
    return z.string().url().safeParse(val).success;
  };

  const timeValidator = (v) => {
    const val = String(v || '').trim();
    if (!val) return true;
    if (!/^\d{2}:\d{2}$/.test(val)) return false;
    const [hh, mm] = val.split(':').map(Number);
    return hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59;
  };

  const intOrEmptyValidator = (v) => {
    const val = String(v || '').trim();
    return !val || /^\d+$/.test(val);
  };

  const decimalOrEmptyValidator = (v) => {
    const val = String(v || '').trim();
    return !val || /^\d+(\.\d+)?$/.test(val);
  };

  const requiredValidator = (v) => {
    if (typeof v === 'boolean') return true;
    if (v && typeof v === 'object' && 'value' in v) return true;
    return !!String(v || '').trim();
  };

  // Map spField -> validator function
  const FIELD_VALIDATORS = {
    OrganizationName: requiredValidator,
    MissionName:      requiredValidator,
    OrganizationWebsite: urlValidator,
    StartingTime:        timeValidator,
    EndingTime:          timeValidator,
    VolunteersNeeded:    intOrEmptyValidator,
    HighlightOrder:      intOrEmptyValidator,
    HoursPerVolunteer:   decimalOrEmptyValidator,
  };

  // Build the ComboBox option lists for each choice field
  const CHOICE_OPTIONS_MAP = {};
  for (const f of MISSION_FIELDS) {
    if (f.kind !== 'choice' || !f.options) continue;
    CHOICE_OPTIONS_MAP[f.spField] = f.options.map((o) => {
      if (!o) {
        if (f.spField === 'StatusOverride') return { label: 'Automatic', value: '' };
        return { label: 'None', value: '' };
      }
      return { label: o, value: o };
    });
  }

  // -------------------------------------------------------------------------
  // Build form fields from MISSION_FIELDS (excluding image kind)
  // -------------------------------------------------------------------------

  const fieldInstances = {};

  for (const f of MISSION_FIELDS) {
    if (f.kind === 'image') continue;

    let initialValue;

    if (f.kind === 'boolean') {
      const raw = isEdit ? mission[f.spField] : false;
      initialValue = raw === true || String(raw || '').toLowerCase() === 'true';
    } else if (f.kind === 'choice') {
      const rawVal = isEdit ? String(mission[f.spField] || '') : '';
      const opts = CHOICE_OPTIONS_MAP[f.spField] || [];
      const matched = opts.find((o) => o.value === rawVal);
      if (!matched && rawVal) {
        // Imported value not in the predefined list -- keep it as an extra option
        // so data is never lost (e.g. a free-text SDG value from an older import).
        const extra = { label: rawVal, value: rawVal };
        CHOICE_OPTIONS_MAP[f.spField] = [...opts, extra];
        initialValue = extra;
      } else {
        initialValue = matched || opts[0] || { label: '', value: '' };
      }
    } else {
      initialValue = isEdit ? String(mission[f.spField] || '') : '';
    }

    fieldInstances[f.spField] = new FormField({
      value: initialValue,
      validatorCallback: FIELD_VALIDATORS[f.spField],
    });
  }

  const schema = new FormSchema(fieldInstances);

  // -------------------------------------------------------------------------
  // Dirty tracking and navigation guard
  // -------------------------------------------------------------------------

  // Snapshot-based dirty detection: we capture the serialised field state AFTER
  // all UI components (ComboBox, DateInput, ...) have been built -- those constructors
  // may normalise values by calling formField.value = ..., which would cause a
  // subscribe-flag approach to falsely mark the form as dirty before the user
  // has touched anything.  Using JSON.stringify handles ComboBox object values
  // by content (not reference), so a normalised value that matches the initial
  // snapshot stays clean.
  const _snapshotFormValues = () =>
    JSON.stringify(
      Object.fromEntries(Object.entries(fieldInstances).map(([k, f]) => [k, f.value])),
    );

  // Starts empty -- the real snapshot is taken right before the route returns
  // (after all component constructors have run).  While empty the guard returns
  // true (allow), which is the safe behaviour for the brief initialisation window.
  let _cleanSnapshot = '';

  // Image field (created after fieldInstances so isDirty is separate)
  const imgInitialUrl = isEdit && mission.ImageFile
    ? await missionImageUrl(mission)
    : '';

  const imgField = createImageField({
    label: 'Mission image',
    help: 'Upload a mission image (JPG, PNG, WEBP, GIF, SVG). Max 5 MB.',
    currentUrl: imgInitialUrl,
    placeholderUrl: MISSION_IMAGE_PLACEHOLDER,
  });

  const guardFn = () => {
    if (!_cleanSnapshot) return true; // snapshot not yet set -- treat as clean
    if (_snapshotFormValues() === _cleanSnapshot && !imgField.isDirty) return true;
    return 'You have unsaved changes. Leave this page?';
  };

  Router.setNavigationGuard(guardFn);

  config.onCleanup(() => {
    Router.clearNavigationGuard();
    for (const f of Object.values(fieldInstances)) {
      if (!f.isDisposed) f.dispose();
    }
  });

  // -------------------------------------------------------------------------
  // Live status preview
  // -------------------------------------------------------------------------

  const statusPreviewContainer = new Container([], { class: 'editor-status-row' });
  const statusHintEl = new Text('', { type: 'p', class: 'editor-status-hint' });

  const refreshStatusPreview = () => {
    const startDate = String(fieldInstances.StartDate ? fieldInstances.StartDate.value || '' : '');
    const endDate = String(fieldInstances.EndDate ? fieldInstances.EndDate.value || '' : '');
    const statusOverride = extractComboBoxValue(fieldInstances.StatusOverride ? fieldInstances.StatusOverride.value : { label: '', value: '' }) || '';

    const previewMission = { StartDate: startDate, EndDate: endDate, StatusOverride: statusOverride };
    const status = getMissionStatus(previewMission);

    statusPreviewContainer.children = [
      new Text('Current status preview:', { type: 'span', class: 'editor-status-label' }),
      statusBadge(status),
    ];

    let hint = '';
    if (statusOverride === MISSION_STATUSES.PAUSED || statusOverride === MISSION_STATUSES.CANCELLED) {
      hint = `Status is manually set to "${statusOverride}". Clear Status override to restore automatic computation.`;
    } else if (!startDate) {
      hint = 'No start date set -- status will show as "Not started" until a start date is added.';
    } else {
      hint = 'Status is computed automatically from start and end dates.';
    }

    statusHintEl.children = hint;
  };

  // Subscribe to the three fields that drive status
  if (fieldInstances.StartDate) fieldInstances.StartDate.subscribe(refreshStatusPreview);
  if (fieldInstances.EndDate) fieldInstances.EndDate.subscribe(refreshStatusPreview);
  if (fieldInstances.StatusOverride) fieldInstances.StatusOverride.subscribe(refreshStatusPreview);
  refreshStatusPreview();

  // -------------------------------------------------------------------------
  // Registration panel (edit mode only)
  // -------------------------------------------------------------------------

  let regPanelEl = null;

  if (isEdit) {
    const missionId = mission.Id ?? mission.ID;
    let acceptedCount = 0;
    let pendingCount = 0;

    try {
      const regsList = new SiteApi().list(REGISTRATIONS_LIST);
      const regs = await getMissionRegistrations(regsList, missionId);
      acceptedCount = regs.filter((r) => String(r.Status) === REG_STATUSES.ACCEPTED).length;
      pendingCount  = regs.filter((r) => String(r.Status) === REG_STATUSES.PENDING).length;
    } catch (err) {
      console.error('[admin/missions/edit] reg count fetch failed', err);
    }

    const regSummary = `${acceptedCount} accepted, ${pendingCount} pending`;
    const manageLink = new Button('Manage volunteers', {
      variant: 'secondary',
      onClickHandler: () => Router.navigateTo('admin/volunteers', { query: { missionId: String(missionId) } }),
    });

    regPanelEl = new Container(
      [
        new Text('Registrations:', { type: 'span', class: 'editor-reg-counts' }),
        new Text(regSummary, { type: 'span', class: 'editor-reg-counts' }),
        manageLink,
      ],
      { class: 'editor-reg-panel' },
    );
  }

  // -------------------------------------------------------------------------
  // Build control from field descriptor
  // -------------------------------------------------------------------------

  const buildControl = (f) => {
    const fld = fieldInstances[f.spField];
    switch (f.kind) {
      case 'text':
        return new TextInput(fld, { placeholder: '' });
      case 'url':
        return new TextInput(fld, { placeholder: 'https://...' });
      case 'multiline':
        return new TextArea(fld, { rows: 3, autoResize: true, resize: 'none' });
      case 'date':
        return new DateInput(fld, { format: 'yyyy-mm-dd' });
      case 'time':
        return new TextInput(fld, { placeholder: 'HH:mm' });
      case 'number':
        return new TextInput(fld, {
          placeholder: f.spField === 'HoursPerVolunteer' ? 'e.g. 4.5' : '0',
        });
      case 'boolean':
        return new CheckBox(fld, {});
      case 'choice': {
        const opts = CHOICE_OPTIONS_MAP[f.spField] || [];
        return new ComboBox(fld, opts, { allowFiltering: false });
      }
      case 'image':
        return imgField.component;
      default:
        return new TextInput(fld, {});
    }
  };

  // Wraps a control in FieldLabel + optional help text
  const buildFieldNode = (f) => {
    if (f.kind === 'image') {
      return new Container(
        [
          new Text(f.label, { type: 'span', class: 'img-field-label' }),
          imgField.component,
          f.help ? new Text(f.help, { type: 'p', class: 'editor-field-help' }) : null,
        ].filter(Boolean),
        { class: 'editor-field-wrap editor-field-wrap--wide' },
      );
    }

    const control = buildControl(f);
    const labelText = f.required ? `${f.label} *` : f.label;
    const labelPos = f.kind === 'boolean' ? 'right' : 'top';
    const label = new FieldLabel(labelText, control, { position: labelPos });

    const isWide = f.kind === 'multiline';
    const nodes = [label];
    if (f.help) nodes.push(new Text(f.help, { type: 'p', class: 'editor-field-help' }));

    return new Container(nodes, {
      class: `editor-field-wrap${isWide ? ' editor-field-wrap--wide' : ''}`,
    });
  };

  // -------------------------------------------------------------------------
  // Build section cards from MISSION_SECTIONS
  // -------------------------------------------------------------------------

  const sectionCards = MISSION_SECTIONS.map((section) => {
    const sectionFields = MISSION_FIELDS.filter((f) => f.section === section.key);
    if (sectionFields.length === 0) return null;

    const fieldNodes = sectionFields.map((f) => buildFieldNode(f));

    return new Card(
      [
        new Text(section.label, { type: 'h3', class: 'editor-section-title' }),
        new Container(fieldNodes, { class: 'editor-section-fields' }),
      ],
      { class: 'editor-section-card' },
    );
  }).filter(Boolean);

  // -------------------------------------------------------------------------
  // Cross-field validation at submit time
  // -------------------------------------------------------------------------

  const validateCrossFields = () => {
    const startDate = String(fieldInstances.StartDate ? fieldInstances.StartDate.value || '' : '');
    const endDate = String(fieldInstances.EndDate ? fieldInstances.EndDate.value || '' : '');
    const deadline = String(fieldInstances.RegistrationDeadline ? fieldInstances.RegistrationDeadline.value || '' : '');

    if (startDate && endDate) {
      if (endDate < startDate) {
        Toast.error('End date must be on or after start date.');
        if (fieldInstances.EndDate) fieldInstances.EndDate.focusOnInput();
        return false;
      }
    }

    if (deadline) {
      const limitDate = endDate || startDate;
      if (limitDate && deadline > limitDate) {
        Toast.error('Registration deadline must be on or before the end date (or start date when no end date is set).');
        if (fieldInstances.RegistrationDeadline) fieldInstances.RegistrationDeadline.focusOnInput();
        return false;
      }
    }

    return true;
  };

  // -------------------------------------------------------------------------
  // Danger zone -- Delete mission (edit mode only)
  // -------------------------------------------------------------------------

  let dangerZoneEl = null;

  if (isEdit) {
    const missionId = mission.Id ?? mission.ID;

    const confirmDeleteBtn = new Button('Confirm delete', { variant: 'danger' });
    const cancelDeleteBtn  = new Button('Cancel', { variant: 'secondary' });

    const deleteDialog = new Dialog({
      variant: 'error',
      title: 'Delete mission',
      content: new Text(
        `Permanently delete "${String(mission.Title || '')}"? All registrations for this mission will also be removed. This cannot be undone.`,
        { type: 'p' },
      ),
      footer: new Container([cancelDeleteBtn, confirmDeleteBtn], { class: 'manage-dialog-footer' }),
      containerSelector: '#root',
    });

    cancelDeleteBtn.onClickHandler = () => deleteDialog.close();

    confirmDeleteBtn.onClickHandler = async () => {
      confirmDeleteBtn.isLoading = true;
      const toastRef = Toast.loading('Deleting mission...');
      try {
        await deleteMissionCascade(mission);
        Router.clearNavigationGuard();
        deleteDialog.close();
        toastRef.success('Mission deleted.');
        Router.navigateTo('admin/missions');
      } catch (err) {
        console.error('[admin/missions/edit] deleteCascade failed', { missionId, err });
        if (err && err.name === 'ConcurrencyConflict') {
          toastRef.error('Mission was changed elsewhere. Reload to retry.');
        } else {
          toastRef.error(err && err.message ? err.message : 'Failed to delete mission.');
        }
      } finally {
        if (confirmDeleteBtn.isAlive) confirmDeleteBtn.isLoading = false;
      }
    };

    const openDeleteBtn = new Button('Delete this mission', { variant: 'danger' });
    openDeleteBtn.onClickHandler = () => {
      if (!deleteDialog.isAlive) deleteDialog.render();
      deleteDialog.open();
    };

    dangerZoneEl = new Container(
      [
        new Text('Danger zone', { type: 'h3', class: 'editor-danger-zone-title' }),
        new Text(
          'Deleting a mission permanently removes it and all associated registrations.',
          { type: 'p', class: 'editor-danger-zone-hint' },
        ),
        openDeleteBtn,
      ],
      { class: 'editor-danger-zone' },
    );
  }

  // -------------------------------------------------------------------------
  // Save handler
  // -------------------------------------------------------------------------

  const submitBtn = new Button(isEdit ? 'Save changes' : 'Create mission', { variant: 'primary' });

  submitBtn.onClickHandler = async () => {
    // 1. Synchronous validation
    if (!schema.validateAll()) {
      schema.focusOnFirstInvalid();
      Toast.error('Please fill in all required fields.');
      return;
    }
    if (!validateCrossFields()) return;

    submitBtn.isLoading = true;
    const saveToast = Toast.loading(isEdit ? 'Saving...' : 'Creating mission...');

    try {
      const payload = schema.parseForList();
      const orgName  = String(payload.OrganizationName || '');
      const missName = String(payload.MissionName || '');
      payload.Title  = buildMissionTitle(orgName, missName);

      if (isEdit) {
        // --- EDIT flow ---
        const missionId = mission.Id ?? mission.ID;

        // Upload new image before updating fields (so we can include ImageFile in the payload)
        let newFileName = null;
        const oldImageFile = mission.ImageFile ? String(mission.ImageFile) : null;

        if (imgField.file) {
          try {
            newFileName = await uploadMissionImage(imgField.file, missionId);
            payload.ImageFile = newFileName;
          } catch (err) {
            console.error('[admin/missions/edit] image upload failed', err);
            saveToast.error('Image upload failed. Try saving without the image first.');
            if (submitBtn.isAlive) submitBtn.isLoading = false;
            return;
          }
        } else if (imgField.removed) {
          payload.ImageFile = '';
        }

        await missionsApi.updateItem(missionId, payload, currentEtag);

        // Delete old image file after successful item update
        if (newFileName && oldImageFile && oldImageFile !== newFileName) {
          try {
            await deleteFile(DOC_LIBRARY_TITLE, MISSION_IMAGES_FOLDER, oldImageFile);
          } catch (err) {
            console.warn('[admin/missions/edit] old image delete failed (non-fatal)', err);
          }
        }

        // Update image field state
        if (newFileName) {
          const newUrl = await missionImageUrl({ ImageFile: newFileName });
          imgField.setCurrent(newUrl);
          mission.ImageFile = newFileName;
        } else if (imgField.removed) {
          imgField.setCurrent('');
          mission.ImageFile = '';
        }

        // Refresh etag
        const refreshed = await getMissionById(missionId);
        if (refreshed) {
          currentEtag = refreshed['odata.etag'];
        }

        // Reset dirty baseline so the guard clears after a successful edit save.
        _cleanSnapshot = _snapshotFormValues();
        saveToast.success('Mission saved.');
        refreshStatusPreview();

      } else {
        // --- CREATE flow ---
        // createItem returns the SP POST response which includes Id (and odata.etag).
        // Use that directly; fall back to a Title-match lookup only when Id is absent
        // (should not happen in practice).
        const createResponse = await missionsApi.createItem(payload);
        let newId = createResponse ? (createResponse.Id ?? createResponse.ID ?? createResponse.d?.Id) : null;
        let newEtag = createResponse ? createResponse['odata.etag'] : null;

        if (!newId) {
          // Fallback: find by Title (most recent by Id)
          const all = await missionsApi.getItems();
          const matching = (all || [])
            .filter((m) => String(m.Title || '') === String(payload.Title || ''))
            .sort((a, b) => Number(b.Id ?? b.ID) - Number(a.Id ?? a.ID));
          const newMission = matching[0];
          newId = newMission ? (newMission.Id ?? newMission.ID) : null;
          newEtag = newMission ? newMission['odata.etag'] : null;
        }

        // Upload image if picked
        if (imgField.file && newId) {
          try {
            const fileName = await uploadMissionImage(imgField.file, newId);
            // Need a fresh etag from SP after the initial create if we didn't get one
            const etagForUpdate = newEtag || (await getMissionById(newId)?.['odata.etag']);
            if (etagForUpdate) {
              await missionsApi.updateItem(newId, { ImageFile: fileName }, etagForUpdate);
            }
            imgField.setCurrent(await missionImageUrl({ ImageFile: fileName }));
          } catch (err) {
            console.error('[admin/missions/edit] image upload after create failed', err);
            Toast.warning('Mission created but image upload failed. You can upload the image in the editor.');
          }
        }

        Router.clearNavigationGuard();
        saveToast.success('Mission created.');

        if (newId) {
          Router.navigateTo('admin/missions/edit', { query: { id: String(newId) } });
        } else {
          Router.navigateTo('admin/missions');
        }
      }
    } catch (err) {
      console.error('[admin/missions/edit] save failed', err);
      if (err && err.name === 'ConcurrencyConflict') {
        saveToast.error('This mission was changed by someone else. Reload to get the latest version.');
      } else {
        saveToast.error(err && err.message ? err.message : 'Failed to save mission.');
      }
    } finally {
      if (submitBtn.isAlive) submitBtn.isLoading = false;
    }
  };

  // -------------------------------------------------------------------------
  // View public page link (edit mode, not hidden)
  // -------------------------------------------------------------------------

  const headerActions = [submitBtn];

  if (isEdit) {
    const isHidden = isMissionHidden(mission);
    if (!isHidden) {
      const missionId = mission.Id ?? mission.ID;
      const viewLink = new Button('View public page', {
        variant: 'secondary',
        onClickHandler: () => Router.navigateTo('missions/detail', { query: { id: String(missionId) } }),
      });
      headerActions.unshift(viewLink);
    }
    // Back link
    headerActions.unshift(new LinkButton('Back to missions', 'admin/missions', { variant: 'secondary' }));
  } else {
    headerActions.unshift(new LinkButton('Cancel', 'admin/missions', { variant: 'secondary' }));
  }

  // -------------------------------------------------------------------------
  // Assemble content
  // -------------------------------------------------------------------------

  const statusCard = new Container(
    [statusPreviewContainer, statusHintEl],
    { class: 'editor-status-card' },
  );

  const contentChildren = [statusCard];
  if (regPanelEl) contentChildren.push(regPanelEl);
  contentChildren.push(...sectionCards);
  if (dangerZoneEl) contentChildren.push(dangerZoneEl);

  const content = new Container(contentChildren, { class: 'editor-form' });

  // All component constructors (ComboBox, DateInput) have now run; capture the
  // stable initial state so the guard only fires on real user edits.
  _cleanSnapshot = _snapshotFormValues();

  return adminPage(user, {
    section: 'missions',
    title: isEdit ? 'Edit mission' : 'New mission',
    lead: isEdit
      ? `Editing: ${String(mission.Title || '')}`
      : 'Fill in the details below to create a new mission.',
    actions: headerActions,
    content,
  });
});
