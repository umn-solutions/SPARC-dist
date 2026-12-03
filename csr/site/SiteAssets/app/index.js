import {
  pageReset,
  Router,
  CurrentUser,
  resolvePath,
  StyleResource,
} from './libs/nofbiz/nofbiz.base.js';
import { ADMIN_GROUP, ADMIN_ACCESS_LEVEL } from './utils/constants.js';
import { installQueryResetOnNavigate } from './utils/routerFixes.js';

await pageReset({
  themePath: resolvePath('@/libs/nofbiz/nofbiz.base.css'),
  clearConsole: false,
});

const appStyles = new StyleResource('@/css/styles.css');
await appStyles.ready;

// Initialize with the group hierarchy so accessLevel is resolved correctly
// across duplicate on-prem principals (the groupTitle union logic runs in
// initialize when a hierarchy is provided).
const user = await new CurrentUser().initialize([
  { groupTitle: ADMIN_GROUP, groupLabel: ADMIN_ACCESS_LEVEL },
]);

installQueryResetOnNavigate();

new Router([
  'admin',
  'admin/missions',
  'admin/missions/edit',
  'admin/volunteers',
  'admin/homepage',
  'admin/import',
  'missions',
  'missions/detail',
  'profile',
]);
