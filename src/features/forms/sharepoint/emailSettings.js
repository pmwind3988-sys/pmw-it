import { EMAIL_SETTING_KEY, normaliseEmailSettings, serialiseEmailSettings } from '../links/emailSettings.js';
import { provisionLinks } from './checklistLinks.js';
import { readSettingValue, saveSettingValue } from './settingsRow.js';

/**
 * Reading and saving who is emailed when a checklist is signed, as the
 * signed-in person. The server only ever reads it.
 */

const SETTING = { key: EMAIL_SETTING_KEY, what: 'the email settings' };

export async function readEmailSettings({ siteUrl, token }) {
  return normaliseEmailSettings(await readSettingValue({ siteUrl, token, ...SETTING }));
}

/**
 * Saved as given, after normalising. The links list is provisioned too: the
 * server records each email on the link row, in a column that only exists
 * once the portal has added it.
 */
export async function saveEmailSettings({ siteUrl, token, settings }) {
  await provisionLinks(siteUrl, token);
  const value = serialiseEmailSettings(settings);
  await saveSettingValue({ siteUrl, token, ...SETTING, value });
  return normaliseEmailSettings(value);
}
