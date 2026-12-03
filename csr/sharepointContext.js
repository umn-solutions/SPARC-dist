/**
 * Mock SharePoint context for local development.
 * Provides the minimum _spPageContextInfo fields required by the SPARC framework.
 */
var _spPageContextInfo = {
  webAbsoluteUrl: `${location.origin}/site`,
  webTitle: 'SPARC Application',
  formDigestValue: '0x1234MOCK_DIGEST_VALUE_FOR_SANDBOX',
  formDigestTimeoutSeconds: 1800,
  userLoginName: 'i:0#.w|SANDBOX\\john.doe',
};

/**
 * Additional local-dev mock handlers for endpoints not covered by spInterceptor.js:
 *   - Document library root resolution (lists/getbytitle('.../RootFolder')
 *   - File listings (GetFolderByServerRelativeUrl)
 * These are registered in site/spMockHandlers.js, which is loaded after spInterceptor.js.
 * This file (sharepointContext.js) cannot reference SPInterceptor because it loads before it.
 */

/**
 * Mock data for SPInterceptor.
 * Define seed data here -- spInterceptor reads this on initialization.
 * This file is project-specific and NOT overwritten by update-environment.
 */
var _spMockData = {
  // Override default mock user identity (partial -- only specified fields are merged).
  // NOTE: this patches store.user only; CurrentUser's displayName/email come from the
  // profile properties (John Doe / john.doe@example.com), so seed data below is keyed
  // to that identity rather than overriding it here.
  // user: {
  //   Title: 'John Doe',
  //   Email: 'john.doe@example.com',
  // },

  // Override default mock user profile (partial -- deep merge)
  // profile: {
  //   Title: 'Software Developer',
  // },

  // Groups override -- gives john.doe admin access in local dev.
  groups: [
    { Id: 1, Title: 'App Members',           Description: 'Members group',  OwnerTitle: 'Admin' },
    { Id: 2, Title: 'App Owners',            Description: 'Owners group',   OwnerTitle: 'Admin' },
    { Id: 3, Title: 'Events Portal Admins',  Description: 'Admin group',    OwnerTitle: 'Admin' },
  ],

  // Pre-populate SharePoint lists with seed data. The dataset lives in
  // SiteAssets/setup/mockData.js (loaded right before this file) so the setup
  // app's 'Load sample data' action can write the same data to the real lists.
  // Deep copy: SPInterceptor mutates its store in place, and the setup app's
  // 'Load sample data' must always read the pristine dataset.
  lists: JSON.parse(JSON.stringify(window.SPARC_MOCK_LISTS)),
};
