import {
  defineRoute,
  Container,
  Text,
  Button,
  TextInput,
  ComboBox,
  Toast,
  SiteApi,
  Dialog,
  CurrentUser,
  FormField,
  Router,
  extractComboBoxValue,
} from '../../../libs/nofbiz/nofbiz.base.js';
import { requireAdmin } from '../../../utils/auth.js';
import { ensureAdminStyles, adminPage, setPageTitle } from '../utils/adminShell.js';
import { getMissionStatus, isMissionHidden, statusBadge, MISSION_STATUSES } from '../../../utils/status.js';
import { formatMissionDates, deleteMissionCascade } from '../../../utils/missions.js';
import { REGISTRATION_MODES, REG_STATUSES } from '../../../utils/registrations.js';
import { MISSIONS_LIST, REGISTRATIONS_LIST } from '../../../utils/constants.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Manage missions');

  const user = new CurrentUser();
  if (!requireAdmin(user)) return [];

  await ensureAdminStyles();

  // -------------------------------------------------------------------------
  // Shared list instances
  // -------------------------------------------------------------------------

  const missionsList = new SiteApi().list(MISSIONS_LIST);
  const registrationsList = new SiteApi().list(REGISTRATIONS_LIST);

  // -------------------------------------------------------------------------
  // Toolbar state
  // -------------------------------------------------------------------------

  const searchField = new FormField({ value: '' });

  const statusOptions = [
    { label: 'All statuses', value: '' },
    { label: MISSION_STATUSES.NOT_STARTED, value: MISSION_STATUSES.NOT_STARTED },
    { label: MISSION_STATUSES.ONGOING,     value: MISSION_STATUSES.ONGOING },
    { label: MISSION_STATUSES.PAUSED,      value: MISSION_STATUSES.PAUSED },
    { label: MISSION_STATUSES.FINISHED,    value: MISSION_STATUSES.FINISHED },
    { label: MISSION_STATUSES.CANCELLED,   value: MISSION_STATUSES.CANCELLED },
  ];
  const statusFilterField = new FormField({ value: statusOptions[0] });
  const showHiddenField = new FormField({ value: false });

  config.onCleanup(() => {
    searchField.dispose();
    statusFilterField.dispose();
    showHiddenField.dispose();
  });

  // All missions from latest fetch (plain variable -- read-only after fetch)
  let allMissions = [];

  // Per-mission registration counts (accepted / pending).
  // Keys are String(missionId); values are { accepted: number, pending: number }.
  let regCounts = new Map();

  // -------------------------------------------------------------------------
  // Filter helper
  // -------------------------------------------------------------------------

  const filteredMissions = () => {
    const term = String(searchField.value || '').trim().toLowerCase();
    const statusVal = extractComboBoxValue(statusFilterField.value) || '';
    const showHidden = showHiddenField.value === true;

    return allMissions.filter((m) => {
      if (!showHidden && isMissionHidden(m)) return false;
      if (statusVal) {
        const s = getMissionStatus(m);
        if (s !== statusVal) return false;
      }
      if (term) {
        const title = String(m.Title || '').toLowerCase();
        const org = String(m.OrganizationName || '').toLowerCase();
        if (!title.includes(term) && !org.includes(term)) return false;
      }
      return true;
    });
  };

  // -------------------------------------------------------------------------
  // Build manage row
  // -------------------------------------------------------------------------

  const buildManageRow = (item) => {
    const computedStatus = getMissionStatus(item);
    const hidden = isMissionHidden(item);
    const etag = item['odata.etag'];
    const itemId = item.Id ?? item.ID;
    const dateRange = formatMissionDates(item);

    // --- Volunteer counts cell (text link -> admin/volunteers) ---
    const mCounts = regCounts.get(String(itemId)) || { accepted: 0, pending: 0 };
    const volLabel = mCounts.pending > 0
      ? `${mCounts.accepted} accepted, ${mCounts.pending} pending`
      : `${mCounts.accepted} accepted`;

    const volBtn = new Button(volLabel, {
      variant: 'secondary',
      class: 'missions-vol-link',
      onClickHandler: () => {
        Router.navigateTo('admin/volunteers', { query: { missionId: String(itemId) } });
      },
    });

    // --- Homepage toggle ---
    const isHighlighted = item.Highlighted === true || String(item.Highlighted).trim().toLowerCase() === 'true';
    const hpBtn = new Button(isHighlighted ? 'On homepage' : 'Off homepage', {
      variant: isHighlighted ? 'primary' : 'secondary',
      isOutlined: !isHighlighted,
      class: 'missions-hp-btn',
      onClickHandler: async () => {
        hpBtn.isLoading = true;
        const toastRef = Toast.loading(isHighlighted ? 'Removing from homepage...' : 'Adding to homepage...');
        try {
          await missionsList.updateItem(itemId, { Highlighted: isHighlighted ? 'false' : 'true' }, etag);
          toastRef.success(isHighlighted ? 'Removed from homepage.' : 'Added to homepage.');
          await reload();
        } catch (err) {
          console.error('[admin/missions] highlightToggle failed', { itemId, err });
          if (err && err.name === 'ConcurrencyConflict') {
            toastRef.error('Mission was changed elsewhere. Refreshing...');
            await reload();
          } else {
            toastRef.error(err && err.message ? err.message : 'Failed to update homepage status.');
          }
        } finally {
          if (hpBtn.isAlive) hpBtn.isLoading = false;
        }
      },
    });

    // --- Action buttons ---
    const actionBtns = [];

    // Edit action (always present)
    actionBtns.push(
      new Button('Edit', {
        variant: 'secondary',
        class: 'missions-action-btn',
        onClickHandler: () => {
          Router.navigateTo('admin/missions/edit', { query: { id: String(itemId) } });
        },
      }),
    );

    // Status actions
    if (computedStatus === MISSION_STATUSES.PAUSED) {
      const resumeBtn = new Button('Resume', { variant: 'secondary', class: 'missions-action-btn' });
      resumeBtn.onClickHandler = async () => {
        resumeBtn.isLoading = true;
        const toastRef = Toast.loading('Resuming...');
        try {
          await missionsList.updateItem(itemId, { StatusOverride: '' }, etag);
          toastRef.success('Mission resumed.');
          await reload();
        } catch (err) {
          console.error('[admin/missions] resume failed', { itemId, err });
          if (err && err.name === 'ConcurrencyConflict') {
            toastRef.error('Mission was changed elsewhere. Refreshing...');
            await reload();
          } else {
            toastRef.error(err && err.message ? err.message : 'Failed to resume mission.');
          }
        } finally {
          if (resumeBtn.isAlive) resumeBtn.isLoading = false;
        }
      };
      actionBtns.push(resumeBtn);
    } else if (computedStatus !== MISSION_STATUSES.CANCELLED && computedStatus !== MISSION_STATUSES.FINISHED) {
      const pauseBtn = new Button('Pause', { variant: 'secondary', class: 'missions-action-btn' });
      pauseBtn.onClickHandler = async () => {
        pauseBtn.isLoading = true;
        const toastRef = Toast.loading('Pausing...');
        try {
          await missionsList.updateItem(itemId, { StatusOverride: MISSION_STATUSES.PAUSED }, etag);
          toastRef.success('Mission paused.');
          await reload();
        } catch (err) {
          console.error('[admin/missions] pause failed', { itemId, err });
          if (err && err.name === 'ConcurrencyConflict') {
            toastRef.error('Mission was changed elsewhere. Refreshing...');
            await reload();
          } else {
            toastRef.error(err && err.message ? err.message : 'Failed to pause mission.');
          }
        } finally {
          if (pauseBtn.isAlive) pauseBtn.isLoading = false;
        }
      };
      actionBtns.push(pauseBtn);
    }

    if (computedStatus === MISSION_STATUSES.CANCELLED) {
      const restoreBtn = new Button('Restore', { variant: 'secondary', class: 'missions-action-btn' });
      restoreBtn.onClickHandler = async () => {
        restoreBtn.isLoading = true;
        const toastRef = Toast.loading('Restoring...');
        try {
          await missionsList.updateItem(itemId, { StatusOverride: '' }, etag);
          toastRef.success('Mission restored.');
          await reload();
        } catch (err) {
          console.error('[admin/missions] restore failed', { itemId, err });
          if (err && err.name === 'ConcurrencyConflict') {
            toastRef.error('Mission was changed elsewhere. Refreshing...');
            await reload();
          } else {
            toastRef.error(err && err.message ? err.message : 'Failed to restore mission.');
          }
        } finally {
          if (restoreBtn.isAlive) restoreBtn.isLoading = false;
        }
      };
      actionBtns.push(restoreBtn);
    } else {
      const cancelBtn = new Button('Cancel', { variant: 'secondary', class: 'missions-action-btn' });
      cancelBtn.onClickHandler = async () => {
        cancelBtn.isLoading = true;
        const toastRef = Toast.loading('Cancelling...');
        try {
          await missionsList.updateItem(itemId, { StatusOverride: MISSION_STATUSES.CANCELLED }, etag);
          toastRef.success('Mission cancelled.');
          await reload();
        } catch (err) {
          console.error('[admin/missions] cancel failed', { itemId, err });
          if (err && err.name === 'ConcurrencyConflict') {
            toastRef.error('Mission was changed elsewhere. Refreshing...');
            await reload();
          } else {
            toastRef.error(err && err.message ? err.message : 'Failed to cancel mission.');
          }
        } finally {
          if (cancelBtn.isAlive) cancelBtn.isLoading = false;
        }
      };
      actionBtns.push(cancelBtn);
    }

    // Hide / Show
    const hideBtn = new Button(hidden ? 'Show' : 'Hide', {
      variant: 'secondary',
      class: 'missions-action-btn',
    });
    hideBtn.onClickHandler = async () => {
      hideBtn.isLoading = true;
      const toastRef = Toast.loading(hidden ? 'Showing...' : 'Hiding...');
      try {
        await missionsList.updateItem(itemId, { Hidden: hidden ? 'false' : 'true' }, etag);
        toastRef.success(hidden ? 'Mission is now visible.' : 'Mission hidden from volunteers.');
        await reload();
      } catch (err) {
        console.error('[admin/missions] hideToggle failed', { itemId, err });
        if (err && err.name === 'ConcurrencyConflict') {
          toastRef.error('Mission was changed elsewhere. Refreshing...');
          await reload();
        } else {
          toastRef.error(err && err.message ? err.message : 'Failed to update visibility.');
        }
      } finally {
        if (hideBtn.isAlive) hideBtn.isLoading = false;
      }
    };
    actionBtns.push(hideBtn);

    // Delete (available for every status -- shows registration count in dialog)
    const totalRegs = mCounts.accepted + mCounts.pending;
    const regNote = totalRegs > 0
      ? ` ${totalRegs} ${totalRegs === 1 ? 'registration' : 'registrations'} will also be permanently removed.`
      : ' This mission has no registrations.';

    const confirmBtn   = new Button('Confirm delete', { variant: 'danger' });
    const cancelDlgBtn = new Button('Cancel', { variant: 'secondary' });
    const deleteDialog = new Dialog({
      variant: 'error',
      title: 'Delete mission',
      content: new Text(
        `Permanently delete "${String(item.Title || '')}"?${regNote} This cannot be undone.`,
        { type: 'p' },
      ),
      footer: new Container([cancelDlgBtn, confirmBtn], { class: 'manage-dialog-footer' }),
      containerSelector: '#root',
    });

    cancelDlgBtn.onClickHandler = () => deleteDialog.close();

    confirmBtn.onClickHandler = async () => {
      confirmBtn.isLoading = true;
      const toastRef = Toast.loading('Deleting...');
      try {
        await deleteMissionCascade(item);
        deleteDialog.close();
        toastRef.success('Mission deleted.');
        await reload();
      } catch (err) {
        console.error('[admin/missions] deleteCascade failed', { itemId, err });
        if (err && err.name === 'ConcurrencyConflict') {
          toastRef.error('Mission was changed elsewhere. Reload to retry.');
          await reload();
        } else {
          toastRef.error(err && err.message ? err.message : 'Failed to delete mission.');
        }
      } finally {
        if (confirmBtn.isAlive) confirmBtn.isLoading = false;
      }
    };

    const deleteBtn = new Button('Delete', { variant: 'danger', class: 'missions-action-btn--danger' });
    deleteBtn.onClickHandler = () => {
      if (!deleteDialog.isAlive) deleteDialog.render();
      deleteDialog.open();
    };
    actionBtns.push(deleteBtn);

    // --- Title cell ---
    const titleChildren = [];
    if (hidden) {
      titleChildren.push(new Text('Hidden', { type: 'span', class: 'missions-hidden-marker' }));
    }
    // Title links to editor
    titleChildren.push(
      new Button(String(item.Title || ''), {
        variant: 'secondary',
        class: 'missions-title-link',
        onClickHandler: () => {
          Router.navigateTo('admin/missions/edit', { query: { id: String(itemId) } });
        },
      }),
    );
    if (item.OrganizationName) {
      titleChildren.push(new Text(String(item.OrganizationName), { type: 'span', class: 'missions-org' }));
    }

    // Status cell with optional "Requires approval" note
    const statusCellChildren = [statusBadge(computedStatus)];
    if (item.RegistrationMode === REGISTRATION_MODES.VALIDATION) {
      statusCellChildren.push(new Text('Requires approval', { type: 'span', class: 'missions-warning' }));
    }

    return new Container(
      [
        new Container(titleChildren, { class: 'missions-cell missions-cell--title' }),
        new Text(dateRange || '-', { type: 'span', class: 'missions-cell' }),
        new Container(statusCellChildren, { class: 'missions-cell missions-cell--status' }),
        new Container([volBtn], { class: 'missions-cell' }),
        new Container([hpBtn], { class: 'missions-cell' }),
        new Container(actionBtns, { class: 'missions-actions' }),
      ],
      { class: `missions-row${hidden ? ' missions-row--hidden' : ''}` },
    );
  };

  // -------------------------------------------------------------------------
  // Table render
  // -------------------------------------------------------------------------

  const tableWrap = new Container([], { class: 'admin-missions-table-wrap' });

  const renderTable = () => {
    const visible = filteredMissions();

    if (allMissions.length === 0) {
      tableWrap.children = new Container(
        [
          new Text('No missions yet.', { type: 'p', class: 'empty-state-hint' }),
          new Text('Use Import to add missions from an Excel file.', { type: 'p', class: 'empty-state-hint' }),
        ],
        { class: 'empty-state' },
      );
      return;
    }

    if (visible.length === 0) {
      tableWrap.children = new Container(
        [new Text('No missions match the current filters.', { type: 'p', class: 'empty-state-hint' })],
        { class: 'empty-state' },
      );
      return;
    }

    const header = new Container(
      [
        new Text('Mission', { type: 'span', class: 'missions-col-header' }),
        new Text('Dates', { type: 'span', class: 'missions-col-header' }),
        new Text('Status', { type: 'span', class: 'missions-col-header' }),
        new Text('Volunteers', { type: 'span', class: 'missions-col-header' }),
        new Text('Homepage', { type: 'span', class: 'missions-col-header' }),
        new Text('Actions', { type: 'span', class: 'missions-col-header' }),
      ],
      { class: 'missions-row missions-row--header' },
    );

    const rows = visible.map((item) => buildManageRow(item));
    tableWrap.children = new Container([header, ...rows], { class: 'missions-table' });
  };

  // -------------------------------------------------------------------------
  // Load and reload
  // -------------------------------------------------------------------------

  const buildRegCounts = (regs) => {
    const map = new Map();
    for (const reg of regs) {
      const mid = String(reg.MissionId || '');
      if (!mid) continue;
      if (!map.has(mid)) map.set(mid, { accepted: 0, pending: 0 });
      const entry = map.get(mid);
      if (String(reg.Status) === REG_STATUSES.ACCEPTED) entry.accepted++;
      else if (String(reg.Status) === REG_STATUSES.PENDING) entry.pending++;
    }
    return map;
  };

  const reload = async () => {
    try {
      const [missions, regs] = await Promise.all([
        missionsList.getItems(),
        registrationsList.getItems(undefined, { viewFields: ['Id', 'MissionId', 'Status'] }),
      ]);
      allMissions = missions ?? [];
      regCounts = buildRegCounts(regs ?? []);
    } catch (err) {
      console.error('[admin/missions] data load failed', err);
      Toast.error(err && err.message ? err.message : 'Failed to load missions.');
      allMissions = [];
      regCounts = new Map();
    }
    if (!tableWrap.isAlive) return;
    renderTable();
  };

  // -------------------------------------------------------------------------
  // Toolbar
  // -------------------------------------------------------------------------

  const searchInput = new TextInput(searchField, {
    placeholder: 'Search by title or organization...',
    debounceMs: 250,
  });
  const statusCombo = new ComboBox(statusFilterField, statusOptions, {});

  let hiddenVisible = false;
  const hiddenToggle = new Button('Show hidden', { variant: 'secondary' });
  hiddenToggle.onClickHandler = () => {
    hiddenVisible = !hiddenVisible;
    showHiddenField.value = hiddenVisible;
    hiddenToggle.children = hiddenVisible ? 'Hide hidden' : 'Show hidden';
    renderTable();
  };

  const refreshBtn = new Button('Refresh', { variant: 'secondary' });
  refreshBtn.onClickHandler = async () => {
    refreshBtn.isLoading = true;
    const toastRef = Toast.loading('Refreshing...');
    try {
      await reload();
      toastRef.success('Refreshed.');
    } catch (err) {
      console.error('[admin/missions] refresh failed', err);
      toastRef.error(err && err.message ? err.message : 'Refresh failed.');
    } finally {
      if (refreshBtn.isAlive) refreshBtn.isLoading = false;
    }
  };

  searchField.subscribe(() => { if (tableWrap.isAlive) renderTable(); });
  statusFilterField.subscribe(() => { if (tableWrap.isAlive) renderTable(); });

  const toolbar = new Container(
    [searchInput, statusCombo, hiddenToggle, refreshBtn],
    { class: 'admin-missions-toolbar' },
  );

  // -------------------------------------------------------------------------
  // Initial load
  // -------------------------------------------------------------------------

  const initToast = Toast.loading('Loading missions...');
  try {
    const [missions, regs] = await Promise.all([
      missionsList.getItems(),
      registrationsList.getItems(undefined, { viewFields: ['Id', 'MissionId', 'Status'] }),
    ]);
    allMissions = missions ?? [];
    regCounts = buildRegCounts(regs ?? []);
    initToast.dismiss();
  } catch (err) {
    console.error('[admin/missions] initial data load failed', err);
    initToast.error('Failed to load missions.');
    allMissions = [];
    regCounts = new Map();
  }

  renderTable();

  // -------------------------------------------------------------------------
  // Page assembly
  // -------------------------------------------------------------------------

  const newMissionBtn = new Button('New mission', {
    variant: 'primary',
    onClickHandler: () => Router.navigateTo('admin/missions/edit'),
  });

  const content = new Container([toolbar, tableWrap], { class: 'admin-missions-content' });

  return adminPage(user, {
    section: 'missions',
    title: 'Manage missions',
    lead: 'View, filter, and manage mission visibility, status, and volunteers.',
    actions: [newMissionBtn],
    content,
  });
});
