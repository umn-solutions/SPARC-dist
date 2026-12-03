// Site-wide configurable constants.
// No imports -- safe to load in any context.

/** Display title of the site's default document library (the SharePoint "Title" field, not the URL slug). */
export const DOC_LIBRARY_TITLE = 'Team Documents';

/**
 * Display title of the Site Assets library (its URL segment is always SiteAssets, but the
 * title is localized on non-English sites -- change this constant here if the target site
 * differs). Site-content images (hero, banner, about, footer sign-off) and homepage resource
 * documents are stored here.
 */
export const SITE_ASSETS_LIBRARY_TITLE = 'Site Assets';

/** Subfolder (relative to the Site Assets library root) where homepage media files are uploaded. */
export const HOME_MEDIA_FOLDER = 'media';

/** Subfolder (relative to the Site Assets library root) where homepage resource documents are uploaded. */
export const HOME_RESOURCES_FOLDER = 'public/homepage/resources';

/**
 * Subfolder (relative to library root) where mission image files are uploaded.
 * Images are resolved at runtime against the Team Documents library root.
 */
export const MISSION_IMAGES_FOLDER = 'media/missions';

/**
 * Title of the SharePoint group that grants admin access to this portal.
 * Set this to the exact group title on the target site before deployment.
 */
export const ADMIN_GROUP = 'Events Portal Admins';

/**
 * accessLevel label assigned to the admin group via CurrentUser group hierarchy.
 * Used as the primary isAdmin check; keep in sync with index.js initialization.
 */
export const ADMIN_ACCESS_LEVEL = 'ADMIN';

// SharePoint list names -- single source of truth; used in list(...) calls.
export const MISSIONS_LIST = 'Missions';
export const REGISTRATIONS_LIST = 'Registrations';
export const VOLUNTEER_HOURS_LIST = 'VolunteerHours';
export const PROFILES_LIST = 'UserProfiles';
