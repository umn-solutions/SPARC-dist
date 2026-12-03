// ---------------------------------------------------------------------------
// adminShell.js
//
// Shared shell utilities for all admin routes.
//
// ensureAdminStyles() loads admin.css once at page lifetime -- subsequent
// calls are no-ops because StyleResource deduplicates by href.
//
// adminPage() assembles the standard two-band admin layout:
//   - Header band: title, optional lead text, optional action buttons
//   - Workspace band: left rail (ADMIN_SECTIONS nav links) + content area
//
// ADMIN_SECTIONS drives the left rail. Each entry has:
//   key     - unique string matching the Router hash path segment
//   label   - human-readable link text
//   path    - hash path that the link navigates to
//   disabled - optional; shows the item grayed out with no click handler
// ---------------------------------------------------------------------------

import { StyleResource, Container, Text, Button, LinkButton, resolvePath } from '../../../libs/nofbiz/nofbiz.base.js';
import { pageShell, setPageTitle } from '../../../utils/layout.js';

export { setPageTitle };

// Module-level StyleResource -- created once, shared across all admin routes
// on the same page lifetime.
const _adminStyles = new StyleResource(resolvePath('@/css/admin.css'));

/**
 * Awaits admin.css. Must be called at the top of every admin defineRoute
 * callback before returning children.
 *
 * @returns {Promise<void>}
 */
export async function ensureAdminStyles() {
  await _adminStyles.ready;
}

/**
 * Ordered registry of admin navigation sections.
 * Drives the left rail in every admin page.
 */
export const ADMIN_SECTIONS = [
  { key: 'overview',    label: 'Overview',          path: 'admin' },
  { key: 'missions',    label: 'Manage missions',    path: 'admin/missions' },
  { key: 'volunteers',  label: 'Volunteers',         path: 'admin/volunteers' },
  { key: 'homepage',    label: 'Homepage',           path: 'admin/homepage' },
  { key: 'import',      label: 'Import',             path: 'admin/import' },
  { key: 'hours',       label: 'Volunteering hours', path: 'admin/hours', disabled: true },
];

/**
 * Builds the left rail navigation for admin pages.
 * Applies --active class to the current section and uses data-link navigation.
 *
 * @param {string} activeSection - The key of the current section.
 * @param {string} [activeRouteHash] - Full hash to compare (unused; key sufficient).
 * @returns {Container}
 */
function _buildAdminRail(activeSection) {
  const sectionItems = ADMIN_SECTIONS.map((sec) => {
    if (sec.disabled) {
      // Disabled items (coming soon) stay as Button so they are non-interactive
      // and not treated as a navigable link by SPARC.
      return new Button(sec.label, {
        variant: 'secondary',
        class: 'admin-rail__item admin-rail__item--disabled',
        isDisabled: true,
      });
    }
    const isActive = sec.key === activeSection;
    // Use LinkButton for declarative navigation. SPARC auto-applies
    // form-control--disabled when the link matches the current route;
    // admin.css restores full opacity and default cursor for active items
    // while keeping them unclickable (pointer-events:none remains from SPARC).
    return new LinkButton(sec.label, sec.path, {
      variant: 'secondary',
      class: `admin-rail__item${isActive ? ' admin-rail__item--active' : ''}`,
    });
  });

  return new Container(
    [new Container(sectionItems, { class: 'admin-rail__sections' })],
    { class: 'admin-rail' },
  );
}

/**
 * Builds the two-band admin page layout and wraps it in the full page shell.
 *
 * @param {object} user - Initialized CurrentUser instance.
 * @param {object} opts
 * @param {string}  opts.section  - Active ADMIN_SECTIONS key.
 * @param {string}  opts.title    - Page heading (h1).
 * @param {string}  [opts.lead]   - Optional lead paragraph below the heading.
 * @param {Array}   [opts.actions] - Optional action buttons in the header band.
 * @param {object|Array} opts.content - Main content component(s) for the workspace area.
 * @returns {Array} Children array suitable for `return` from defineRoute.
 */
export function adminPage(user, { section, title, lead, actions = [], content }) {
  // Header band
  const textChildren = [
    new Text(title, { type: 'h1', class: 'section-title' }),
  ];
  if (lead) {
    textChildren.push(new Text(lead, { type: 'p', class: 'section-lead' }));
  }

  const headerInnerChildren = [
    new Container(textChildren, { class: 'admin-header-band__text' }),
  ];
  if (actions.length > 0) {
    headerInnerChildren.push(
      new Container(actions, { class: 'admin-header-band__actions' }),
    );
  }

  const headerBand = new Container(
    [new Container(headerInnerChildren, { class: 'admin-header-band__inner shell' })],
    { class: 'admin-header-band' },
  );

  // Workspace band
  const rail = _buildAdminRail(section);
  const contentArray = Array.isArray(content) ? content : [content];
  const contentArea = new Container(contentArray, { class: 'admin-workspace__content' });
  const workspace = new Container(
    [new Container([rail, contentArea], { class: 'admin-workspace shell' })],
    { class: 'admin-workspace-band' },
  );

  return pageShell(user, 'admin', [headerBand, workspace]);
}
