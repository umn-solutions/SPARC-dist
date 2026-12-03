import {
  defineRoute,
  Container,
  Card,
  Text,
  Button,
  TextInput,
  TextArea,
  FieldLabel,
  LinkButton,
  Toast,
  SiteApi,
  Router,
  CurrentUser,
  SystemError,
} from '../../../libs/nofbiz/nofbiz.base.js';
import { loadFromFile } from '../../../libs/nofbiz/nofbiz.excelparser.js';
import { TEMPLATE_FIELDS, SECTIONS, VALUE_COL, buildItemSchema } from '../utils/templateMap.js';
import { readColumn, discoverSheetNames } from '../utils/labelValueAdapter.js';
import { requireAdmin } from '../../../utils/auth.js';
import { ensureAdminStyles, adminPage, setPageTitle } from '../utils/adminShell.js';
import { MISSIONS_LIST } from '../../../utils/constants.js';
import { buildMissionTitle, getAllMissions } from '../../../utils/missions.js';

export default defineRoute(async (config) => {
  setPageTitle(config, 'Import missions');

  const user = new CurrentUser();
  if (!requireAdmin(user)) return [];

  await ensureAdminStyles();

  // -------------------------------------------------------------------------
  // Local state
  // -------------------------------------------------------------------------

  const list = new SiteApi().list(MISSIONS_LIST);

  // Existing mission titles (lowercase) for dedup warning -- loaded once.
  let existingTitles = new Set();
  try {
    const all = await getAllMissions();
    existingTitles = new Set((all || []).map((m) => String(m.Title || '').toLowerCase().trim()));
  } catch (err) {
    console.error('[admin/import] could not load existing missions for dedup check', err);
  }

  const multilineFields = new Set([
    'OrganizationDescription',
    'MissionDescription',
    'VolunteerExpectations',
  ]);

  const itemSchema = buildItemSchema();

  const importRoot = new Container([], { class: 'admin-import-root' });

  // -------------------------------------------------------------------------
  // Helpers
  // -------------------------------------------------------------------------

  const assembleDraft = (cells) => {
    const draft = {};
    for (const field of TEMPLATE_FIELDS) {
      const value = cells.get(field.cell);
      draft[field.spField] = field.transform ? field.transform(value) : value;
    }
    return draft;
  };

  const buildField = (field, value, errorMessages) => {
    const stringValue = value === null || value === undefined ? '' : String(value);
    const control = multilineFields.has(field.spField)
      ? new TextArea(stringValue, { isDisabled: true, rows: 3, autoResize: true, resize: 'none' })
      : new TextInput(stringValue, { isDisabled: true });
    const fieldLabel = new FieldLabel(field.label, control, { position: 'top' });
    if (!errorMessages || errorMessages.length === 0) return fieldLabel;
    return new Container(
      [fieldLabel, new Text(errorMessages.join('; '), { class: 'admin-import-field-error' })],
      { class: 'admin-import-field' },
    );
  };

  const buildSection = (section, draft, errors) => {
    const fields = TEMPLATE_FIELDS.filter((f) => f.section === section.key);
    if (fields.length === 0) return null;
    const fieldNodes = fields.map((field) => {
      const fieldErrors = errors ? (errors[field.spField] ?? null) : null;
      const wide = multilineFields.has(field.spField);
      const node = buildField(field, draft[field.spField], fieldErrors);
      return new Container([node], {
        class: `admin-import-field${wide ? ' admin-import-field--wide' : ''}`,
      });
    });
    return new Container(
      [
        new Text(section.title, { type: 'h4', class: 'admin-import-section-title' }),
        new Container(fieldNodes, { class: 'admin-import-section-grid' }),
      ],
      { class: 'admin-import-section' },
    );
  };

  const buildSheetCard = (sheetName, draft, ok, errors, isDuplicate) => {
    const sectionNodes = SECTIONS.map((s) => buildSection(s, draft, errors)).filter(Boolean);
    const cardClass = ok
      ? 'admin-import-card admin-import-card--wide'
      : 'admin-import-card admin-import-card--wide admin-import-card--invalid';
    const headerChildren = [
      new Text(sheetName, { type: 'h3', class: 'admin-import-sheet-title' }),
    ];
    if (isDuplicate) {
      headerChildren.push(
        new Text(
          `Warning: a mission titled "${String(draft.Title || '')}" already exists. It will still be imported as a separate entry.`,
          { type: 'p', class: 'admin-import-dedup-warn' },
        ),
      );
    }
    return new Card(
      [
        new Container(headerChildren, { class: 'admin-import-sheet-header' }),
        new Container(sectionNodes, { class: 'admin-import-sections' }),
      ],
      { class: cardClass },
    );
  };

  // -------------------------------------------------------------------------
  // State machine: initial -> (optional sheet-fallback) -> preview -> initial
  // -------------------------------------------------------------------------

  const renderInitial = () => {
    const importButton = new Button('Import', {
      variant: 'primary',
      onClickHandler: () => handleImportClick(importButton),
    });
    importRoot.children = new Card(
      [
        new Text('Import Missions', { type: 'h2' }),
        new Text('Select an Excel file (.xlsx or .xls) to import sheets into the Missions list.', { type: 'p' }),
        new Container(
          [
            new LinkButton('View missions list', 'admin/missions', { variant: 'secondary' }),
            importButton,
          ],
          { class: 'admin-import-actions' },
        ),
      ],
      { class: 'admin-import-card' },
    );
  };

  const renderSheetFallback = (buffer) => {
    const sheetInput = new TextInput('', {
      placeholder: 'Sheet1, Sheet2',
      class: 'admin-import-sheet-input',
    });
    const continueButton = new Button('Continue', {
      variant: 'primary',
      onClickHandler: () => handleManualSheets(buffer, sheetInput, continueButton),
    });
    importRoot.children = new Card(
      [
        new Text('Sheet names not detected', { type: 'h2' }),
        new Text('No sheets were auto-detected. Enter sheet names separated by commas.', { type: 'p' }),
        new FieldLabel('Sheet names', sheetInput, { position: 'top' }),
        new Container(
          [
            new Button('Cancel', { variant: 'secondary', onClickHandler: renderInitial }),
            continueButton,
          ],
          { class: 'admin-import-actions' },
        ),
      ],
      { class: 'admin-import-card' },
    );
  };

  const renderPreview = (parsedSheets) => {
    const confirmButton = new Button('Confirm import', {
      variant: 'primary',
      onClickHandler: () => handleConfirm(parsedSheets, confirmButton),
    });
    const validCount = parsedSheets.filter((s) => s.ok).length;
    const dupCount = parsedSheets.filter((s) => s.isDuplicate).length;
    const sheetCards = parsedSheets.map((s) =>
      buildSheetCard(s.sheetName, s.draft, s.ok, s.errors, s.isDuplicate),
    );
    const summaryText = dupCount > 0
      ? `Preview -- ${parsedSheets.length} ${parsedSheets.length === 1 ? 'sheet' : 'sheets'}, ${validCount} valid, ${dupCount} with duplicate title`
      : `Preview -- ${parsedSheets.length} ${parsedSheets.length === 1 ? 'sheet' : 'sheets'}, ${validCount} valid`;
    importRoot.children = new Card(
      [
        new Text(summaryText, { type: 'h2' }),
        new Container(sheetCards, { class: 'admin-import-preview' }),
        new Container(
          [
            new Button('Cancel', { variant: 'secondary', onClickHandler: renderInitial }),
            confirmButton,
          ],
          { class: 'admin-import-actions' },
        ),
      ],
      { class: 'admin-import-card admin-import-card--wide' },
    );
  };

  const renderSuccess = (createdIds) => {
    const noteText = 'Missions created with basic data only. Open the editor to add dates, images, and publishing options.';
    const editLinks = createdIds.map(({ title, id }) =>
      new Container(
        [
          new Text(title || `Mission ${id}`, { type: 'span', class: 'admin-import-success-title' }),
          new Button('Edit', {
            variant: 'secondary',
            class: 'admin-import-success-edit',
            onClickHandler: () => Router.navigateTo('admin/missions/edit', { query: { id: String(id) } }),
          }),
        ],
        { class: 'admin-import-success-row' },
      ),
    );
    importRoot.children = new Card(
      [
        new Text(`Import complete -- ${createdIds.length} ${createdIds.length === 1 ? 'mission' : 'missions'} created`, { type: 'h2' }),
        new Text(noteText, { type: 'p', class: 'admin-import-success-note' }),
        new Container(editLinks, { class: 'admin-import-success-list' }),
        new Container(
          [
            new Button('Import another file', { variant: 'secondary', onClickHandler: renderInitial }),
            new LinkButton('Go to missions', 'admin/missions', { variant: 'primary' }),
          ],
          { class: 'admin-import-actions' },
        ),
      ],
      { class: 'admin-import-card admin-import-card--wide' },
    );
  };

  // -------------------------------------------------------------------------
  // Handlers
  // -------------------------------------------------------------------------

  const processSheets = async (buffer, sheetNames) => {
    const toastRef = Toast.loading('Reading sheets...');
    const parsedSheets = [];
    for (const sheetName of sheetNames) {
      let cells;
      try {
        cells = await readColumn(buffer, sheetName, VALUE_COL);
      } catch (err) {
        console.error(`[admin/import] readColumn failed for sheet "${sheetName}"`, err);
        Toast.error(err && err.message ? err.message : `Failed to read sheet "${sheetName}".`);
        continue;
      }
      const draft = assembleDraft(cells);
      const parsed = itemSchema.safeParse(draft);
      const computedTitle = buildMissionTitle(String(draft.OrganizationName || ''), String(draft.MissionName || ''));
      const isDuplicate = existingTitles.has(computedTitle.toLowerCase().trim());
      parsedSheets.push({
        sheetName,
        draft: { Title: computedTitle, ...draft },
        ok: parsed.success,
        errors: parsed.success ? null : parsed.error.flatten().fieldErrors,
        isDuplicate,
      });
    }
    if (parsedSheets.length === 0) {
      Toast.warning('No sheets could be read from the file.');
      toastRef.dismiss();
      renderInitial();
      return;
    }
    toastRef.success(`Parsed ${parsedSheets.length} ${parsedSheets.length === 1 ? 'sheet' : 'sheets'}.`);
    renderPreview(parsedSheets);
  };

  const handleImportClick = async (importButton) => {
    importButton.isLoading = true;
    try {
      const result = await loadFromFile({ accept: '.xlsx,.xls' });
      const buffer = await result.file.arrayBuffer();
      const sheetNames = await discoverSheetNames(buffer);
      if (sheetNames.length === 0) {
        renderSheetFallback(buffer);
        return;
      }
      await processSheets(buffer, sheetNames);
    } catch (err) {
      console.error('[admin/import] handleImportClick failed', err);
      if (err && err.message) Toast.error(err.message);
    } finally {
      if (importButton.isAlive) importButton.isLoading = false;
    }
  };

  const handleManualSheets = async (buffer, sheetInput, continueButton) => {
    const raw = sheetInput.value ?? '';
    const sheetNames = raw.split(',').map((s) => s.trim()).filter(Boolean);
    if (sheetNames.length === 0) {
      Toast.error('Enter at least one sheet name.');
      return;
    }
    continueButton.isLoading = true;
    try {
      await processSheets(buffer, sheetNames);
    } finally {
      if (continueButton.isAlive) continueButton.isLoading = false;
    }
  };

  const handleConfirm = async (parsedSheets, confirmButton) => {
    const validSheets = parsedSheets.filter((s) => s.ok);
    if (validSheets.length === 0) {
      Toast.error('No valid sheets to import.');
      return;
    }
    confirmButton.isLoading = true;

    const toastRef = Toast.loading(`Importing ${validSheets.length} ${validSheets.length === 1 ? 'sheet' : 'sheets'}...`);
    let createdTitles = [];
    let failed = 0;

    for (const sheet of validSheets) {
      const payload = Object.fromEntries(
        Object.entries({ ...sheet.draft, StatusOverride: '', Hidden: 'false', Highlighted: 'false' }).filter(
          ([, v]) => v !== undefined && v !== null && v !== '',
        ),
      );
      try {
        await list.createItem(payload);
        createdTitles.push(String(sheet.draft.Title || sheet.sheetName));
      } catch (err) {
        console.error(`[admin/import] createItem failed for "${sheet.sheetName}"`, err, { payload });
        failed++;
      }
    }

    if (confirmButton.isAlive) confirmButton.isLoading = false;

    if (createdTitles.length === 0) {
      toastRef.error('Import failed -- no missions were created.');
      return;
    }

    if (failed > 0) {
      toastRef.error(`Imported ${createdTitles.length} of ${validSheets.length}. ${failed} failed.`);
    } else {
      toastRef.dismiss();
    }

    // Find created missions by title to get their IDs for edit links.
    // Fetch all missions and match by title (most recent first per title).
    let createdIds = [];
    try {
      const all = await getAllMissions();
      const byTitle = new Map();
      for (const m of all) {
        const t = String(m.Title || '');
        if (!byTitle.has(t) || Number(m.Id ?? m.ID) > Number(byTitle.get(t).Id ?? byTitle.get(t).ID)) {
          byTitle.set(t, m);
        }
      }
      createdIds = createdTitles.map((title) => {
        const found = byTitle.get(title);
        return { title, id: found ? (found.Id ?? found.ID) : null };
      }).filter((e) => e.id !== null);
    } catch (err) {
      console.error('[admin/import] could not fetch created missions for edit links', err);
    }

    if (createdIds.length > 0) {
      renderSuccess(createdIds);
    } else {
      Toast.success(`Imported ${createdTitles.length} ${createdTitles.length === 1 ? 'mission' : 'missions'}.`);
      renderInitial();
    }
  };

  // -------------------------------------------------------------------------
  // Initial render
  // -------------------------------------------------------------------------

  renderInitial();

  // -------------------------------------------------------------------------
  // Page assembly
  // -------------------------------------------------------------------------

  return adminPage(user, {
    section: 'import',
    title: 'Import missions',
    lead: 'Import mission data from an Excel workbook. Each sheet becomes one mission.',
    content: importRoot,
  });
});
