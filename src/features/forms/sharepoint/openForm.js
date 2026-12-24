import { OPEN_FORM_KEY, parseOpenForm } from '../links/openForm.js';
import { provisionLinks } from './checklistLinks.js';
import { readSettingValue, saveSettingValue } from './settingsRow.js';

const SETTING = { key: OPEN_FORM_KEY, what: 'the public form\'s settings' };

export async function readOpenForm(access) {
  return parseOpenForm(await readSettingValue({ ...access, ...SETTING }));
}

/**
 * Everything the public form writes to is made ready HERE, by somebody who
 * can: the server may write rows but not add a list, a column or an entity.
 */
export async function saveOpenForm(access, { paused, options }) {
  await provisionLinks(access.siteUrl, access.token, {
    entities: (options?.entities ?? []).map((entity) => entity.value),
  });
  await saveSettingValue({ ...access, ...SETTING, value: JSON.stringify({ paused, options }) });
  return { paused, options };
}
