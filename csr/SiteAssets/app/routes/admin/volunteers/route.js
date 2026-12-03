// ---------------------------------------------------------------------------
// admin/volunteers/route.js
//
// Volunteer management: view, filter, approve, reject, remove, and add
// registrations across all missions, with per-volunteer profile panel.
// ---------------------------------------------------------------------------

import {
  defineRoute,
  Container,
  Text,
  Button,
  ComboBox,
  CheckBox,
  FieldLabel,
  TextInput,
  TextArea,
  PeoplePicker,
  SidePanel,
  Dialog,
  Toast,
  Tooltip,
  SiteApi,
  CurrentUser,
  FormField,
  Router,
  extractComboBoxValue,
  __dayjs,
} from '../../../libs/nofbiz/nofbiz.base.js';
import { dataToXLSX, downloadFile } from '../../../libs/nofbiz/nofbiz.excelparser.js';
import { requireAdmin } from '../../../utils/auth.js';
import { ensureAdminStyles, adminPage, setPageTitle } from '../utils/adminShell.js';
import {
  getMissionStatus,
  isMissionHidden,
  statusBadge,
  MISSION_STATUSES,
} from '../../../utils/status.js';
import {
  missionDisplayTitle,
  formatDate,
  formatMissionDates,
  spotsLeft,
  sortMissions,
} from '../../../utils/missions.js';
import {
  REG_STATUSES,
  REGISTRATION_MODES,
  getUserRegistration,
  createRegistration,
  acceptRegistration,
  cancelRegistration,
  isMissionFull,
  DIETARY_OPTIONS,
} from '../../../utils/registrations.js';
import { computeHours } from '../../../utils/kpis.js';
import { MISSIONS_LIST, REGISTRATIONS_LIST, PROFILES_LIST } from '../../../utils/constants.js';

import { loadProfile, PROFILE_FIELDS } from '../../../utils/profiles.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Volunteers');

  const user = new CurrentUser();
  if (!requireAdmin(user)) return [];

  await ensureAdminStyles();

  // -------------------------------------------------------------------------
  // List API instances
  // -------------------------------------------------------------------------

  const missionsList = new SiteApi().list(MISSIONS_LIST);
  const regList = new SiteApi().list(REGISTRATIONS_LIST);
  const profilesList = new SiteApi().list(PROFILES_LIST);

  // -------------------------------------------------------------------------
  // Initial data fetch -- one pass for missions, one pass for registrations
  // -------------------------------------------------------------------------

  let allMissions = [];
  let allRegistrations = [];

  try {
    [allMissions, allRegistrations] = await Promise.all([
      missionsList.getItems(),
      regList.getItems(),
    ]);
  } catch (err) {
    console.error('[admin/volunteers] initial fetch failed', err);
    Toast.error('Failed to load data. Please refresh the page.');
  }

  // -------------------------------------------------------------------------
  // Query params -- preselect filters from URL
  // -------------------------------------------------------------------------

  const qMissionId = Router.queryParams.get('missionId') || '';
  const qStatus    = Router.queryParams.get('status')    || '';

  // -------------------------------------------------------------------------
  // Filter state (FormFields -- reactive)
  // -------------------------------------------------------------------------

  const searchField = new FormField({ value: '' });

  // Mission filter: null = All, or { label, value: missionId }
  const missionFilterField = new FormField({ value: null });

  // Status filter options
  const statusOptions = [
    { label: 'All statuses',   value: '' },
    { label: REG_STATUSES.PENDING,  value: REG_STATUSES.PENDING },
    { label: REG_STATUSES.ACCEPTED, value: REG_STATUSES.ACCEPTED },
  ];
  const initialStatus = statusOptions.find((o) => o.value === qStatus) || statusOptions[0];
  const statusFilterField = new FormField({ value: initialStatus });

  // Show finished / cancelled missions in the filter dropdown and table
  const showFinishedField = new FormField({ value: true });

  config.onCleanup(() => {
    searchField.dispose();
    missionFilterField.dispose();
    statusFilterField.dispose();
    showFinishedField.dispose();
  });

  // Selection state -- plain Set (not reactive); rebuilt on filter change
  let selectedIds = new Set();

  // Per-row checkbox FormFields -- disposed before each renderList call
  let _checkboxFields = new Map();

  const _disposeCheckboxFields = () => {
    for (const f of _checkboxFields.values()) f.dispose();
    _checkboxFields.clear();
  };
  config.onCleanup(() => _disposeCheckboxFields());

  // -------------------------------------------------------------------------
  // Pure helpers
  // -------------------------------------------------------------------------

  const str = (v) => (v == null ? '' : String(v));

  // Returns missions visible in the filter dropdown, respecting the
  // showFinished toggle.  Admin sees hidden missions; this is intentional.
  const filterableMissions = () => {
    const showFinished = showFinishedField.value === true;
    return sortMissions(allMissions).filter((m) => {
      if (!showFinished) {
        const st = getMissionStatus(m);
        if (st === MISSION_STATUSES.FINISHED || st === MISSION_STATUSES.CANCELLED) return false;
      }
      return true;
    });
  };

  // Returns the currently selected single mission, or null.
  const selectedMission = () => {
    const v = extractComboBoxValue(missionFilterField.value) || '';
    if (!v) return null;
    return allMissions.find((m) => String(m.Id) === v) || null;
  };

  // Returns registrations that pass all current toolbar filters.
  const filteredRegs = () => {
    const term      = str(searchField.value).trim().toLowerCase();
    const mId       = extractComboBoxValue(missionFilterField.value) || '';
    const statusVal = extractComboBoxValue(statusFilterField.value) || '';
    const showFin   = showFinishedField.value === true;

    return allRegistrations.filter((reg) => {
      // Mission filter
      if (mId && str(reg.MissionId) !== mId) return false;

      // Status filter
      if (statusVal && str(reg.Status) !== statusVal) return false;

      // Show finished / cancelled missions
      if (!showFin) {
        const m = allMissions.find((x) => String(x.Id) === str(reg.MissionId));
        if (m) {
          const ms = getMissionStatus(m);
          if (ms === MISSION_STATUSES.FINISHED || ms === MISSION_STATUSES.CANCELLED) return false;
        }
      }

      // Search (name or email)
      if (term) {
        const name  = str(reg.UserName).toLowerCase();
        const email = str(reg.UserEmail).toLowerCase();
        if (!name.includes(term) && !email.includes(term)) return false;
      }

      return true;
    });
  };

  // Format DietaryPreferences -- handles both plain string and auto-parsed array
  const displayDietary = (val) => {
    if (!val) return '';
    if (Array.isArray(val)) return val.join(', ');
    return str(val);
  };

  // Count accepted registrations for a mission from the current allRegistrations
  const countAccepted = (missionId) =>
    allRegistrations.filter(
      (r) => str(r.MissionId) === str(missionId) && str(r.Status) === REG_STATUSES.ACCEPTED,
    ).length;

  const countPending = (missionId) =>
    allRegistrations.filter(
      (r) => str(r.MissionId) === str(missionId) && str(r.Status) === REG_STATUSES.PENDING,
    ).length;

  // -------------------------------------------------------------------------
  // DOM containers
  // -------------------------------------------------------------------------

  const summaryStrip  = new Container([], { class: 'vol-summary-strip' });
  const bulkBar       = new Container([], { class: 'vol-bulk-bar' });
  const countDisplay  = new Container([], { class: 'vol-count-display' });
  const listWrapper   = new Container([], { class: 'vol-table-rows' });

  // -------------------------------------------------------------------------
  // Summary strip: shown when exactly one mission is selected
  // -------------------------------------------------------------------------

  const renderSummaryStrip = () => {
    const m = selectedMission();
    if (!m) {
      summaryStrip.children = [];
      return;
    }
    const mId = String(m.Id);
    const ms  = getMissionStatus(m);
    const acc = countAccepted(mId);
    const pen = countPending(mId);
    const left = spotsLeft(m, acc);
    const mode = str(m.RegistrationMode) || REGISTRATION_MODES.AUTO;
    const cap  = parseInt(str(m.VolunteersNeeded), 10);

    const capLabel   = Number.isFinite(cap) && cap > 0 ? String(cap) : 'No cap';
    const leftLabel  = left !== null ? String(left) : 'unlimited';

    const metaRow = new Container([
      statusBadge(ms),
      new Text(formatMissionDates(m), { type: 'span', class: 'vol-summary-dates' }),
      new Text(`Mode: ${mode}`, { type: 'span', class: 'vol-summary-meta' }),
      new Text(`Accepted: ${acc} / ${capLabel}`, { type: 'span', class: 'vol-summary-meta' }),
      new Text(`Pending: ${pen}`, { type: 'span', class: 'vol-summary-meta' }),
      new Text(`Spots left: ${leftLabel}`, { type: 'span', class: 'vol-summary-meta' }),
    ], { class: 'vol-summary-meta-row' });

    const editBtn = new Button('Edit mission', {
      variant: 'secondary',
      class: 'vol-summary-action-btn',
      onClickHandler: () => {
        Router.navigateTo('admin/missions/edit', { query: { id: mId } });
      },
    });

    const viewBtn = new Button('View public page', {
      variant: 'secondary',
      class: 'vol-summary-action-btn',
      onClickHandler: () => {
        Router.navigateTo('missions/detail', { query: { id: mId } });
      },
    });

    summaryStrip.children = [
      new Container([
        new Text(missionDisplayTitle(m), { type: 'span', class: 'vol-summary-title' }),
        metaRow,
      ], { class: 'vol-summary-info' }),
      new Container([editBtn, viewBtn], { class: 'vol-summary-actions' }),
    ];
  };

  // -------------------------------------------------------------------------
  // Bulk actions bar
  // -------------------------------------------------------------------------

  const renderBulkBar = () => {
    const count = selectedIds.size;
    if (count === 0) {
      bulkBar.children = [];
      return;
    }

    const visible = filteredRegs();
    const selectedRegs = visible.filter((r) => selectedIds.has(String(r.Id)));
    const pendingSel   = selectedRegs.filter((r) => str(r.Status) === REG_STATUSES.PENDING);
    const acceptedSel  = selectedRegs.filter((r) => str(r.Status) === REG_STATUSES.ACCEPTED);

    const children = [
      new Text(`${count} selected`, { type: 'span', class: 'vol-bulk-count' }),
    ];

    if (pendingSel.length > 0) {
      const approveAllBtn = new Button(`Approve ${pendingSel.length}`, {
        variant: 'primary',
        onClickHandler: () => openBulkConfirmDialog(pendingSel, 'approve'),
      });
      const rejectAllBtn = new Button(`Reject ${pendingSel.length}`, {
        variant: 'danger',
        onClickHandler: () => openBulkConfirmDialog(pendingSel, 'reject'),
      });
      children.push(approveAllBtn, rejectAllBtn);
    }

    if (acceptedSel.length > 0) {
      const removeAllBtn = new Button(`Remove ${acceptedSel.length}`, {
        variant: 'danger',
        onClickHandler: () => openBulkConfirmDialog(acceptedSel, 'remove'),
      });
      children.push(removeAllBtn);
    }

    const clearBtn = new Button('Clear selection', {
      variant: 'secondary',
      onClickHandler: () => {
        selectedIds.clear();
        renderList();
      },
    });
    children.push(clearBtn);

    bulkBar.children = children;
  };

  // -------------------------------------------------------------------------
  // List rendering
  // -------------------------------------------------------------------------

  const NOTE_TRUNCATE_LEN = 60;

  const buildRow = (reg) => {
    const regId   = String(reg.Id);
    const name    = str(reg.UserName || reg.UserEmail);
    const email   = str(reg.UserEmail);
    const mTitle  = str(reg.MissionTitle);
    const regSt   = str(reg.Status);
    const created = str(reg.Created);
    const transport = str(reg.TransportNeeded) === 'true' ? 'Yes' : 'No';
    const dietary = displayDietary(reg.DietaryPreferences);
    const notes   = str(reg.Notes);

    const mission = allMissions.find((m) => String(m.Id) === str(reg.MissionId));
    const mStatus = mission ? getMissionStatus(mission) : '';

    // --- Checkbox ---
    const isSelected = selectedIds.has(regId);
    const cbField = new FormField({ value: isSelected });
    _checkboxFields.set(regId, cbField);
    cbField.subscribe((checked) => {
      if (checked) selectedIds.add(regId);
      else selectedIds.delete(regId);
      renderBulkBar();
    });
    const cbCell = new Container(
      [new CheckBox(cbField, { class: 'vol-row-cb' })],
      { class: 'vol-cell vol-cell-select' },
    );

    // --- Volunteer ---
    const volunteerCell = new Container([
      new Text(name, { type: 'span', class: 'vol-cell-name' }),
      new Text(email, { type: 'span', class: 'vol-cell-email' }),
    ], { class: 'vol-cell vol-cell-volunteer' });

    // --- Mission ---
    const missionCell = new Container([
      new Text(mTitle, { type: 'span', class: 'vol-cell-m-title' }),
      new Container([
        statusBadge(mStatus),
        new Text(mission ? formatMissionDates(mission) : '', { type: 'span', class: 'vol-cell-m-dates' }),
      ], { class: 'vol-cell-m-meta' }),
    ], { class: 'vol-cell vol-cell-mission' });

    // --- Reg status ---
    const regStatusCell = new Container(
      [statusBadge(regSt)],
      { class: 'vol-cell vol-cell-reg-status' },
    );

    // --- Registered on ---
    const registeredOnCell = new Text(
      created ? formatDate(created.substring(0, 10)) : '-',
      { type: 'span', class: 'vol-cell vol-cell-date' },
    );

    // --- Transport ---
    const transportCell = new Text(
      transport,
      { type: 'span', class: 'vol-cell vol-cell-transport' },
    );

    // --- Dietary ---
    const dietaryCell = new Text(
      dietary || '-',
      { type: 'span', class: 'vol-cell vol-cell-dietary' },
    );

    // --- Notes (truncated with Tooltip) ---
    let notesNode;
    if (!notes) {
      notesNode = new Text('-', { type: 'span', class: 'vol-cell-empty' });
    } else if (notes.length <= NOTE_TRUNCATE_LEN) {
      notesNode = new Text(notes, { type: 'span', class: 'vol-cell-notes' });
    } else {
      notesNode = new Tooltip(
        new Text(notes.slice(0, NOTE_TRUNCATE_LEN - 3) + '...', { type: 'span', class: 'vol-cell-notes vol-cell-notes--truncated' }),
        { content: notes, placement: 'top' },
      );
    }
    const notesCell = new Container([notesNode], { class: 'vol-cell vol-cell-notes-wrap' });

    // --- Actions ---
    const actionBtns = [];

    if (regSt === REG_STATUSES.PENDING) {
      const approveBtn = new Button('Approve', {
        variant: 'primary',
        class: 'vol-action-btn',
        onClickHandler: () => doApprove(reg, approveBtn),
      });
      const rejectBtn = new Button('Reject', {
        variant: 'danger',
        class: 'vol-action-btn',
        onClickHandler: () => openSingleConfirmDialog(reg, 'reject'),
      });
      actionBtns.push(approveBtn, rejectBtn);
    } else if (regSt === REG_STATUSES.ACCEPTED) {
      const removeBtn = new Button('Remove', {
        variant: 'danger',
        class: 'vol-action-btn',
        onClickHandler: () => openSingleConfirmDialog(reg, 'remove'),
      });
      actionBtns.push(removeBtn);
    }

    const viewProfileBtn = new Button('Profile', {
      variant: 'secondary',
      class: 'vol-action-btn vol-action-btn--profile',
      onClickHandler: () => openProfilePanel(email, name),
    });
    actionBtns.push(viewProfileBtn);

    const actionsCell = new Container(actionBtns, { class: 'vol-cell vol-cell-actions' });

    return new Container(
      [cbCell, volunteerCell, missionCell, regStatusCell, registeredOnCell, transportCell, dietaryCell, notesCell, actionsCell],
      { class: 'vol-row' },
    );
  };

  const renderList = () => {
    _disposeCheckboxFields();
    selectedIds.clear();

    const rows = filteredRegs();

    countDisplay.children = new Text(
      `${rows.length} result${rows.length !== 1 ? 's' : ''}`,
      { type: 'span', class: 'vol-count-text' },
    );

    renderSummaryStrip();
    renderBulkBar();

    if (rows.length === 0) {
      listWrapper.children = new Container(
        [new Text('No registrations match the current filters.', { type: 'p', class: 'empty-state-hint' })],
        { class: 'empty-state' },
      );
      return;
    }

    listWrapper.children = rows.map((r) => buildRow(r));
  };

  // -------------------------------------------------------------------------
  // Data reload
  // -------------------------------------------------------------------------

  const reload = async () => {
    const toastRef = Toast.loading('Refreshing...');
    try {
      allRegistrations = await regList.getItems();
    } catch (err) {
      console.error('[admin/volunteers] reload failed', err);
      Toast.error('Could not refresh registrations. Please try again.');
    } finally {
      toastRef.dismiss();
    }
    renderList();
  };

  // -------------------------------------------------------------------------
  // Single approve (no confirmation required -- positive action)
  // -------------------------------------------------------------------------

  const doApprove = async (reg, btn) => {
    const mId = str(reg.MissionId);
    const mission = allMissions.find((m) => String(m.Id) === mId);
    const acc = countAccepted(mId);
    if (mission && isMissionFull(mission.VolunteersNeeded, acc)) {
      Toast.warning(`Mission "${str(reg.MissionTitle)}" has reached its volunteer cap.`);
      return;
    }

    if (btn) btn.isLoading = true;
    const toastRef = Toast.loading('Approving...');
    try {
      await acceptRegistration(regList, reg.Id, reg['odata.etag']);
      toastRef.success('Volunteer approved.');
      await reload();
    } catch (err) {
      console.error('[admin/volunteers] doApprove failed', { regId: reg.Id, err });
      if (err && err.name === 'ConcurrencyConflict') {
        toastRef.error('Registration changed elsewhere. Refreshing...');
        await reload();
      } else {
        toastRef.error('Could not approve. Please try again.');
      }
    } finally {
      if (btn && btn.isAlive) btn.isLoading = false;
    }
  };

  // -------------------------------------------------------------------------
  // Single confirm dialog (reject / remove)
  // -------------------------------------------------------------------------

  let _pendingConfirm = null;

  const confirmOkBtn = new Button('Confirm', {
    variant: 'danger',
    onClickHandler: async () => {
      if (!_pendingConfirm) return;
      const { reg } = _pendingConfirm;
      confirmOkBtn.isLoading = true;
      singleConfirmDialog.close();
      const toastRef = Toast.loading('Processing...');
      try {
        await cancelRegistration(regList, reg.Id, reg['odata.etag']);
        toastRef.success('Done.');
        _pendingConfirm = null;
        await reload();
      } catch (err) {
        console.error('[admin/volunteers] confirm delete failed', { regId: reg.Id, err });
        if (err && err.name === 'ConcurrencyConflict') {
          toastRef.error('Registration changed elsewhere. Refreshing...');
          await reload();
        } else {
          toastRef.error('Could not complete the action. Please try again.');
        }
      } finally {
        if (confirmOkBtn.isAlive) confirmOkBtn.isLoading = false;
      }
    },
  });

  const confirmCancelBtn = new Button('Cancel', {
    variant: 'secondary',
    onClickHandler: () => singleConfirmDialog.close(),
  });

  const singleConfirmDialogContent = new Container([], {});

  const singleConfirmDialog = new Dialog({
    variant: 'warning',
    title: 'Confirm action',
    content: singleConfirmDialogContent,
    footer: new Container([confirmOkBtn, confirmCancelBtn], { class: 'manage-dialog-footer' }),
    containerSelector: '#root',
  });

  const openSingleConfirmDialog = (reg, action) => {
    _pendingConfirm = { reg, action };
    const name = str(reg.UserName || reg.UserEmail);
    const msg = action === 'reject'
      ? `Reject ${name}'s registration? This cannot be undone.`
      : `Remove ${name} from this mission? This cannot be undone.`;
    singleConfirmDialogContent.children = new Text(msg, { type: 'p', class: 'dialog-body-text' });
    if (!singleConfirmDialog.isAlive) singleConfirmDialog.render();
    singleConfirmDialog.open();
  };

  // -------------------------------------------------------------------------
  // Bulk confirm dialog
  // -------------------------------------------------------------------------

  let _pendingBulk = null;

  const bulkConfirmOkBtn = new Button('Confirm', {
    variant: 'danger',
    onClickHandler: async () => {
      if (!_pendingBulk) return;
      const { regs, action } = _pendingBulk;
      bulkConfirmOkBtn.isLoading = true;
      bulkConfirmDialog.close();
      await executeBulkAction(regs, action);
      if (bulkConfirmOkBtn.isAlive) bulkConfirmOkBtn.isLoading = false;
    },
  });

  const bulkConfirmCancelBtn = new Button('Cancel', {
    variant: 'secondary',
    onClickHandler: () => bulkConfirmDialog.close(),
  });

  const bulkConfirmContent = new Container([], {});

  const bulkConfirmDialog = new Dialog({
    variant: 'warning',
    title: 'Confirm bulk action',
    content: bulkConfirmContent,
    footer: new Container([bulkConfirmOkBtn, bulkConfirmCancelBtn], { class: 'manage-dialog-footer' }),
    containerSelector: '#root',
  });

  const openBulkConfirmDialog = (regs, action) => {
    _pendingBulk = { regs, action };
    const label = action === 'approve' ? 'Approve' : action === 'reject' ? 'Reject' : 'Remove';
    bulkConfirmContent.children = new Text(
      `${label} ${regs.length} volunteer${regs.length !== 1 ? 's' : ''}? This cannot be undone.`,
      { type: 'p', class: 'dialog-body-text' },
    );
    if (!bulkConfirmDialog.isAlive) bulkConfirmDialog.render();
    bulkConfirmDialog.open();
  };

  // -------------------------------------------------------------------------
  // Bulk action executor
  // -------------------------------------------------------------------------

  const executeBulkAction = async (regs, action) => {
    const toastRef = Toast.loading(`Processing ${regs.length} items...`);

    if (action === 'approve') {
      let approved = 0;
      let skipped  = 0;

      // Track accepted count per mission optimistically
      const accMap = {};
      for (const reg of regs) {
        const mId = str(reg.MissionId);
        if (!(mId in accMap)) accMap[mId] = countAccepted(mId);
      }

      for (const reg of regs) {
        const mId = str(reg.MissionId);
        const mission = allMissions.find((m) => String(m.Id) === mId);
        const currentAcc = accMap[mId] || 0;

        if (mission && isMissionFull(mission.VolunteersNeeded, currentAcc)) {
          skipped++;
          continue;
        }

        try {
          await acceptRegistration(regList, reg.Id, reg['odata.etag']);
          approved++;
          accMap[mId] = currentAcc + 1;
        } catch (err) {
          console.error('[admin/volunteers] bulk approve failed', { regId: reg.Id, err });
          skipped++;
        }
      }

      const msg = skipped > 0
        ? `Approved ${approved} of ${regs.length} - ${skipped} skipped (mission full or error)`
        : `Approved ${approved} of ${regs.length}`;
      toastRef.success(msg);

    } else {
      // reject / remove = hard delete
      let done   = 0;
      let failed = 0;
      for (const reg of regs) {
        try {
          await cancelRegistration(regList, reg.Id, reg['odata.etag']);
          done++;
        } catch (err) {
          console.error('[admin/volunteers] bulk delete failed', { regId: reg.Id, err });
          failed++;
        }
      }

      const msg = failed > 0
        ? `Processed ${done} of ${regs.length} - ${failed} failed`
        : `Done (${done})`;
      if (failed > 0) toastRef.error(msg);
      else toastRef.success(msg);
    }

    await reload();
  };

  // -------------------------------------------------------------------------
  // Add volunteer dialog
  // -------------------------------------------------------------------------

  const addPersonField  = new FormField({ value: null });
  const addMissionField = new FormField({ value: null });
  const addTransportField = new FormField({ value: false });
  const addDietField    = new FormField({ value: [] });
  const addNotesField   = new FormField({ value: '' });
  config.onCleanup(() => {
    addPersonField.dispose();
    addMissionField.dispose();
    addTransportField.dispose();
    addDietField.dispose();
    addNotesField.dispose();
  });

  const addDialogStatus = new Container([], { class: 'vol-add-status' });

  const buildAddDialogContent = () => {
    const openMissions = sortMissions(allMissions).filter((m) => {
      if (isMissionHidden(m)) return false;
      const st = getMissionStatus(m);
      return st === MISSION_STATUSES.NOT_STARTED || st === MISSION_STATUSES.ONGOING;
    });

    const missionOpts = [
      { label: 'Select a mission...', value: '' },
      ...openMissions.map((m) => ({
        label: `${missionDisplayTitle(m)} - ${formatMissionDates(m)}`,
        value: String(m.Id),
      })),
    ];

    const dietOpts = DIETARY_OPTIONS.map((d) => ({ label: d, value: d }));

    const peoplePicker = new PeoplePicker(addPersonField, {
      placeholder: 'Search for a volunteer...',
      class: 'vol-add-people-picker',
    });

    const missionCombo = new ComboBox(addMissionField, missionOpts, {
      placeholder: 'Select a mission...',
      class: 'vol-add-mission-combo',
    });

    const transportLbl = new FieldLabel(
      'Transport needed',
      new CheckBox(addTransportField, { class: 'vol-add-cb' }),
      { position: 'left' },
    );

    const dietCombo = new ComboBox(addDietField, dietOpts, {
      allowMultiple: true,
      allowFiltering: true,
      placeholder: 'Select dietary preferences...',
      class: 'vol-add-diet-combo',
    });

    const notesArea = new TextArea(addNotesField, {
      placeholder: 'Optional notes...',
      rows: 3,
      class: 'vol-add-notes',
    });

    return new Container([
      new FieldLabel('Volunteer', peoplePicker, { position: 'top' }),
      new FieldLabel('Mission', missionCombo, { position: 'top' }),
      transportLbl,
      new FieldLabel('Dietary preferences', dietCombo, { position: 'top' }),
      new FieldLabel('Notes', notesArea, { position: 'top' }),
      addDialogStatus,
    ], { class: 'vol-add-form' });
  };

  const addSubmitBtn = new Button('Add volunteer', {
    variant: 'primary',
    onClickHandler: async () => {
      const identity = addPersonField.value?.value;
      const mId      = extractComboBoxValue(addMissionField.value) || '';

      if (!identity || !identity.email) {
        Toast.error('Select a volunteer.');
        return;
      }
      if (!mId) {
        Toast.error('Select a mission.');
        return;
      }

      const email = str(identity.email);
      const name  = str(identity.displayName || email);
      const mission = allMissions.find((m) => String(m.Id) === mId);
      if (!mission) {
        Toast.error('Mission not found.');
        return;
      }

      addSubmitBtn.isLoading = true;
      addDialogStatus.children = new Text('Checking...', { type: 'p', class: 'vol-add-status-text' });

      const toastRef = Toast.loading('Adding volunteer...');

      try {
        // Block duplicate
        const existing = await getUserRegistration(regList, mId, email);
        if (existing) {
          toastRef.dismiss();
          addDialogStatus.children = new Text(
            `${name} is already registered for this mission.`,
            { type: 'p', class: 'vol-add-status-text vol-add-status-text--warn' },
          );
          return;
        }

        // Block full mission
        const acc = countAccepted(mId);
        if (isMissionFull(mission.VolunteersNeeded, acc)) {
          toastRef.dismiss();
          addDialogStatus.children = new Text(
            `This mission has reached its volunteer cap (${mission.VolunteersNeeded}).`,
            { type: 'p', class: 'vol-add-status-text vol-add-status-text--warn' },
          );
          return;
        }

        // Extract dietary values from multi-select
        const dietVal = addDietField.value;
        const dietPrefs = Array.isArray(dietVal) ? dietVal.map((o) => str(o.value)) : [];

        await createRegistration(regList, {
          missionId:          mId,
          missionTitle:       missionDisplayTitle(mission),
          email,
          name,
          transportNeeded:    addTransportField.value === true,
          dietaryPreferences: dietPrefs.length > 0 ? dietPrefs : '',
          notes:              str(addNotesField.value),
          status:             REG_STATUSES.ACCEPTED,
        });

        toastRef.success('Volunteer added.');
        addDialogStatus.children = [];
        addVolunteerDialog.close();

        // Reset form fields
        addPersonField.value  = null;
        addMissionField.value = null;
        addTransportField.value = false;
        addDietField.value  = [];
        addNotesField.value = '';

        await reload();
      } catch (err) {
        console.error('[admin/volunteers] addVolunteer failed', { email, mId, err });
        if (err && err.name === 'ConcurrencyConflict') {
          toastRef.error('Conflict detected. Please try again.');
        } else {
          toastRef.error('Could not add volunteer. Please try again.');
        }
        addDialogStatus.children = [];
      } finally {
        if (addSubmitBtn.isAlive) addSubmitBtn.isLoading = false;
      }
    },
  });

  const addCancelBtn = new Button('Cancel', {
    variant: 'secondary',
    onClickHandler: () => addVolunteerDialog.close(),
  });

  const addDialogBodyWrap = new Container([], {});

  const addVolunteerDialog = new Dialog({
    variant: 'info',
    title: 'Add volunteer',
    content: addDialogBodyWrap,
    footer: new Container([addSubmitBtn, addCancelBtn], { class: 'manage-dialog-footer' }),
    containerSelector: '#root',
  });

  const openAddVolunteerDialog = () => {
    // Rebuild content each time so the mission list is fresh
    addDialogBodyWrap.children = buildAddDialogContent();
    if (!addVolunteerDialog.isAlive) addVolunteerDialog.render();
    addVolunteerDialog.open();
  };

  // -------------------------------------------------------------------------
  // Profile side panel
  // -------------------------------------------------------------------------

  const profilePanelBody = new Container([], { class: 'vol-profile-body' });

  const profilePanel = new SidePanel({
    title: 'Volunteer profile',
    content: profilePanelBody,
    containerSelector: '#root',
    width: '480px',
  });

  const openProfilePanel = async (email, name) => {
    profilePanel.title = `Profile: ${name}`;
    profilePanelBody.children = new Text('Loading...', { type: 'p', class: 'vol-panel-loading' });
    if (!profilePanel.isAlive) profilePanel.render();
    profilePanel.open();

    let profile = null;
    try {
      profile = await loadProfile(profilesList, email);
    } catch (err) {
      console.error('[admin/volunteers] loadProfile failed', { email, err });
    }

    if (!profilePanel.isAlive) return;

    const panelChildren = [];

    // --- Profile fields ---
    if (!profile) {
      panelChildren.push(
        new Text('No profile yet.', { type: 'p', class: 'vol-panel-empty' }),
      );
    } else {
      for (const { field, label, kind } of PROFILE_FIELDS) {
        const val = profile[field];
        if (val == null || val === '' || (Array.isArray(val) && val.length === 0)) {
          panelChildren.push(new Container([
            new Text(label, { type: 'span', class: 'vol-panel-label' }),
            new Text('-', { type: 'span', class: 'vol-panel-value vol-panel-value--empty' }),
          ], { class: 'vol-panel-field' }));
          continue;
        }

        let valueNode;
        if (kind === 'list' && Array.isArray(val)) {
          valueNode = new Container(
            val.map((item) => new Text(str(item), { type: 'span', class: 'vol-panel-tag' })),
            { class: 'vol-panel-tags' },
          );
        } else {
          valueNode = new Text(str(val), { type: 'span', class: 'vol-panel-value' });
        }

        panelChildren.push(new Container([
          new Text(label, { type: 'span', class: 'vol-panel-label' }),
          valueNode,
        ], { class: 'vol-panel-field' }));
      }
    }

    // --- Mission history + hours ---
    const volunteerRegs = allRegistrations.filter(
      (r) => str(r.UserEmail).toLowerCase() === email.toLowerCase(),
    );

    const hours = computeHours(allMissions, volunteerRegs);

    panelChildren.push(
      new Text('Mission history', { type: 'h3', class: 'vol-panel-section-title' }),
    );

    if (volunteerRegs.length === 0) {
      panelChildren.push(new Text('No missions yet.', { type: 'p', class: 'vol-panel-empty' }));
    } else {
      const histRows = volunteerRegs.map((reg) => {
        const m = allMissions.find((x) => String(x.Id) === str(reg.MissionId));
        const mLabel = str(reg.MissionTitle) || (m ? missionDisplayTitle(m) : '(unknown)');
        return new Container([
          new Text(mLabel, { type: 'span', class: 'vol-panel-m-title' }),
          statusBadge(str(reg.Status)),
          new Text(reg.Created ? formatDate(str(reg.Created).substring(0, 10)) : '-', {
            type: 'span', class: 'vol-panel-m-date',
          }),
        ], { class: 'vol-panel-m-row' });
      });
      panelChildren.push(new Container(histRows, { class: 'vol-panel-m-list' }));
    }

    panelChildren.push(
      new Text(`Planned hours: ${hours}`, { type: 'p', class: 'vol-panel-hours' }),
    );

    profilePanelBody.children = panelChildren;
  };

  // -------------------------------------------------------------------------
  // Export to Excel
  // -------------------------------------------------------------------------

  const exportToExcel = async (exportBtn) => {
    exportBtn.isLoading = true;
    const toastRef = Toast.loading('Preparing export...');

    try {
      const rows = filteredRegs();
      const data = rows.map((reg) => {
        const m = allMissions.find((x) => String(x.Id) === str(reg.MissionId));
        return {
          Mission:              str(reg.MissionTitle),
          Organization:         m ? str(m.OrganizationName) : '',
          'Start date':         m ? formatDate(str(m.StartDate)) : '',
          'End date':           m ? formatDate(str(m.EndDate))   : '',
          'Mission status':     m ? getMissionStatus(m) : '',
          Volunteer:            str(reg.UserName),
          Email:                str(reg.UserEmail),
          'Registration status': str(reg.Status),
          'Transport needed':   str(reg.TransportNeeded) === 'true' ? 'Yes' : 'No',
          'Dietary preferences': displayDietary(reg.DietaryPreferences),
          Notes:                str(reg.Notes),
          'Registered on':      reg.Created ? formatDate(str(reg.Created).substring(0, 10)) : '',
        };
      });

      const buffer = await dataToXLSX(data, { sheetName: 'Volunteers' });

      const today = __dayjs().format('YYYYMMDD');
      const single = selectedMission();
      let fileName;
      if (single) {
        const slug = missionDisplayTitle(single)
          .toLowerCase()
          .replace(/[^a-z0-9]+/g, '-')
          .replace(/^-+|-+$/g, '')
          .slice(0, 40);
        fileName = `volunteers-${slug}-${today}.xlsx`;
      } else {
        fileName = `volunteers-${today}.xlsx`;
      }

      downloadFile(buffer, fileName);
      toastRef.success('Export downloaded.');
    } catch (err) {
      console.error('[admin/volunteers] export failed', err);
      toastRef.error('Export failed. Please try again.');
    } finally {
      if (exportBtn.isAlive) exportBtn.isLoading = false;
    }
  };

  // -------------------------------------------------------------------------
  // Toolbar
  // -------------------------------------------------------------------------

  const searchInput = new TextInput(searchField, {
    placeholder: 'Search name or email...',
    debounceMs: 300,
    class: 'vol-toolbar-search',
  });

  // Build mission filter options (rebuilt if showFinished changes)
  const buildMissionOptions = () => {
    const missions = filterableMissions();
    return [
      { label: 'All missions', value: '' },
      ...missions.map((m) => ({
        label: `${missionDisplayTitle(m)} - ${formatMissionDates(m)}`,
        value: String(m.Id),
      })),
    ];
  };

  const missionCombo = new ComboBox(missionFilterField, buildMissionOptions(), {
    placeholder: 'All missions',
    class: 'vol-toolbar-mission',
  });

  const statusCombo = new ComboBox(statusFilterField, statusOptions, {
    class: 'vol-toolbar-status',
  });

  const showFinishedCB = new FieldLabel(
    'Show finished and cancelled',
    new CheckBox(showFinishedField, { class: 'vol-toolbar-cb' }),
    { position: 'left' },
  );

  const refreshBtn = new Button('Refresh', {
    variant: 'secondary',
    class: 'vol-toolbar-btn',
    onClickHandler: async () => {
      refreshBtn.isLoading = true;
      await reload();
      if (refreshBtn.isAlive) refreshBtn.isLoading = false;
    },
  });

  const exportBtn = new Button('Export to Excel', {
    variant: 'secondary',
    class: 'vol-toolbar-btn',
    onClickHandler: () => exportToExcel(exportBtn),
  });

  const addBtn = new Button('Add volunteer', {
    variant: 'primary',
    class: 'vol-toolbar-btn',
    onClickHandler: () => openAddVolunteerDialog(),
  });

  const toolbar = new Container([
    searchInput,
    missionCombo,
    statusCombo,
    showFinishedCB,
    countDisplay,
    refreshBtn,
    exportBtn,
    addBtn,
  ], { class: 'vol-toolbar' });

  // Table header
  const tableHeader = new Container([
    new Text('', { type: 'span', class: 'vol-col-hdr vol-col-select' }),
    new Text('Volunteer', { type: 'span', class: 'vol-col-hdr vol-col-volunteer' }),
    new Text('Mission', { type: 'span', class: 'vol-col-hdr vol-col-mission' }),
    new Text('Status', { type: 'span', class: 'vol-col-hdr vol-col-reg-status' }),
    new Text('Registered', { type: 'span', class: 'vol-col-hdr vol-col-date' }),
    new Text('Transport', { type: 'span', class: 'vol-col-hdr vol-col-transport' }),
    new Text('Dietary', { type: 'span', class: 'vol-col-hdr vol-col-dietary' }),
    new Text('Notes', { type: 'span', class: 'vol-col-hdr vol-col-notes' }),
    new Text('Actions', { type: 'span', class: 'vol-col-hdr vol-col-actions' }),
  ], { class: 'vol-row vol-row--header' });

  const tableWrap = new Container([tableHeader, listWrapper], { class: 'vol-table' });

  const contentArea = new Container(
    [toolbar, summaryStrip, bulkBar, tableWrap],
    { class: 'vol-content-wrap' },
  );

  // -------------------------------------------------------------------------
  // Subscribe filter fields -> renderList
  // -------------------------------------------------------------------------

  searchField.subscribe(() => renderList());
  missionFilterField.subscribe(() => {
    selectedIds.clear();
    renderList();
  });
  statusFilterField.subscribe(() => {
    selectedIds.clear();
    renderList();
  });
  showFinishedField.subscribe(() => {
    // Rebuild mission dropdown options when toggle changes
    missionCombo.dataset = buildMissionOptions();
    // If the previously selected mission is no longer in the filtered list, clear selection
    const selMId = extractComboBoxValue(missionFilterField.value) || '';
    if (selMId) {
      const stillVisible = filterableMissions().some((m) => String(m.Id) === selMId);
      if (!stillVisible) missionFilterField.value = null;
    }
    selectedIds.clear();
    renderList();
  });

  // -------------------------------------------------------------------------
  // Apply query param preselection
  // -------------------------------------------------------------------------

  if (qMissionId) {
    const missionOpt = buildMissionOptions().find((o) => o.value === qMissionId);
    if (missionOpt) missionFilterField.value = missionOpt;
  }

  // -------------------------------------------------------------------------
  // Initial render
  // -------------------------------------------------------------------------

  renderList();

  // -------------------------------------------------------------------------
  // Return page
  // -------------------------------------------------------------------------

  return adminPage(user, {
    section: 'volunteers',
    title: 'Volunteers',
    lead: 'Manage registrations across all missions.',
    content: contentArea,
  });
});
