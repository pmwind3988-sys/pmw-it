import { readSettingValue, saveSettingValue } from '../forms/sharepoint/settingsRow.js';
import { newLinkCode } from '../forms/links/linkCode.js';
import { LOG_LINK_KEY, linkCodeOf } from './logRules.js';

/**
 * The one link to the public form, saved in `IT Portal Settings` under
 * `serverLogLink` as the signed-in person. The server reads it on every visit,
 * so replacing it stops the old link at once.
 */

const SETTING = { key: LOG_LINK_KEY, what: 'the form\'s link' };

export const logUrl = (code) => `${window.location.origin}/log/${code}`;

/** The current link's code, or null when none has been made yet. */
export async function readLogLink({ siteUrl, token }) {
  return linkCodeOf(await readSettingValue({ siteUrl, token, ...SETTING }));
}

/** A new code, replacing any before it. */
export async function makeLogLink({ siteUrl, token }) {
  const code = newLinkCode();
  await saveSettingValue({ siteUrl, token, ...SETTING, value: JSON.stringify({ code }) });
  return code;
}
