import { FORM_MODES } from '../src/features/forms/checklistForm.js';
import { validateChecklist, hasErrors } from '../src/features/forms/validate.js';
import { isLinkCode } from '../src/features/forms/links/linkCode.js';
import { mergeSubmission } from '../src/features/forms/links/linkRules.js';
import { toLinkItem } from '../src/features/forms/links/linkSchema.js';
import { OPEN_FORM_KEY, PUBLIC_FORM, parseOpenForm } from '../src/features/forms/links/openForm.js';

/**
 * The open checklist: anybody may fill it in, as often as they like.
 *
 * A submission makes a link row of its own and is then signed through
 * `createLinkApi`, exactly like one IT shared. So there is one path that writes
 * a signed checklist, and IT sees, corrects and deletes these the same way.
 *
 * The code comes from the browser and stays the same when it tries again, so
 * a form sent twice is one checklist.
 */

const MAX_PER_MINUTE = 20;
// Only outlives the request if signing failed halfway, for the visitor's retry.
const RETRY_MS = 60 * 60 * 1000;
const PAUSED = { status: 403, body: { state: 'paused', error: 'IT is not taking this form right now. Please contact IT.' } };

export function createOpenChecklistApi({ graph, api, now = Date.now }) {
  let recent = [];
  const setting = async () => parseOpenForm(await graph.readSetting(OPEN_FORM_KEY));

  return {
    async open() {
      const { paused, options } = await setting();
      return paused ? PAUSED : { status: 200, body: { state: 'open', options } };
    },

    async submit(body, { origin = '' } = {}) {
      const { paused, options } = await setting();
      if (paused) return PAUSED;

      const code = body?.code;
      const formMode = body?.values?.formMode;
      if (!isLinkCode(code)) {
        return { status: 400, body: { error: 'The form could not be read. Please reload the page and try again.' } };
      }
      if (!FORM_MODES.some((mode) => mode.value === formMode)) {
        return { status: 422, body: { errors: { formMode: 'Form type is required.' } } };
      }

      if (!await graph.findLink(code)) {
        const link = { code, formMode, preset: {}, editable: [], options, expiresOn: now() + RETRY_MS };
        const values = mergeSubmission(link, body.values);
        const errors = validateChecklist(values);
        // Checked before the row is made, or every slip would leave one behind.
        if (hasErrors(errors)) return { status: 422, body: { errors } };

        recent = recent.filter((at) => now() - at < 60000);
        if (recent.length >= MAX_PER_MINUTE) {
          return { status: 429, body: { error: 'Too many forms at once. Your answers are still here — please wait a minute and try again.' } };
        }
        recent.push(now());

        await graph.createLink({
          ...toLinkItem(link, { createdByName: PUBLIC_FORM }),
          EmployeeName: values.employeeName,
        });
      }

      const answer = await api.submit(code, { values: body.values }, { origin });
      return answer.status === 200 ? { ...answer, body: { ...answer.body, code } } : answer;
    },
  };
}
