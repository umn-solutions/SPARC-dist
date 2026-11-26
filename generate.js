import { SITE_CONTENT_LIST, SITE_CONTENT } from '../app/utils/siteContentDefaults.js';
import { log } from './log.js';

export const GENERATE_CONFIG = {
  list: SITE_CONTENT_LIST,
  label: 'Seed Site Content',
  usesCount: false,
};

export async function generateData(siteApi) {
  log('--- Seed Site Content ---', 'info');

  const listApi = siteApi.list(SITE_CONTENT_LIST);

  let existingTitles;
  try {
    const existing = await listApi.getItems(undefined, { viewFields: ['Title'] });
    existingTitles = new Set(existing.map(item => item.Title));
  } catch (err) {
    console.error('[generate] failed to read existing SiteContent rows', err);
    log('Could not read existing rows -- aborting to avoid duplicates.', 'error');
    return;
  }

  let created = 0;
  let skipped = 0;
  let failed = 0;

  for (const [key, { text, placement }] of Object.entries(SITE_CONTENT)) {
    if (existingTitles.has(key)) {
      log(`Skip: "${key}" already exists`, 'info');
      skipped++;
      continue;
    }

    try {
      await listApi.createItem({ Title: key, Content: text, Placement: placement });
      log(`Created: "${key}"`, 'success');
      created++;
    } catch (err) {
      console.error('[generate] createItem failed', { key, err });
      log(`Failed to create "${key}": ${err.message || err}`, 'error');
      failed++;
    }
  }

  const summary = `Done. Created ${created}, skipped ${skipped}, failed ${failed}.`;
  log(summary, failed > 0 ? 'error' : 'success');
}
