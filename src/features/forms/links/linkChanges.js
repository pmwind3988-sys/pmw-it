import { LINK_STATUS } from './linkSchema.js';
import { linkState, cleanPreset, editableFields, isBlankValue } from './linkRules.js';
import {
  fieldsFor, FORM_MODES, IN, OUT, INDIVIDUAL, isRequest, modeLabel, orderChecked,
} from '../checklistForm.js';
import { validateChecklist } from '../validate.js';
import { toChecklistItem } from '../toChecklistItem.js';
import { formatMYT } from '../../../utils/malaysiaTime.js';

/**
 * What IT can do to a link after sharing it — change when it expires, reopen
 * it, correct what was signed, remove it — as pure decisions. The portal
 * carries them out (`sharepoint/checklistLinks.js`); nothing here knows about
 * SharePoint or React.
 */

const ACTIONS = {
  open: ['copy', 'open', 'change', 'expiry', 'expireNow', 'cancel', 'delete'],
  // Somebody is submitting it this second. Changing it under them would make
  // their submission land on a link that no longer says what they saw.
  busy: ['open'],
  signed: ['view', 'edit', 'reopen', 'delete'],
  expired: ['reopen', 'delete'],
  cancelled: ['reopen', 'delete'],
};

export function linkActions(link, now = Date.now()) {
  return ACTIONS[linkState(link, now)] ?? [];
}

export function expiryFields(at) {
  const time = typeof at === 'number' ? at : Date.parse(at);
  if (!Number.isFinite(time)) throw new Error('That is not a date the link can expire on');
  return { ExpiresOn: new Date(time).toISOString() };
}

/**
 * A picked calendar day as the instant a link stops: the END of that day,
 * locally — "works until 19 October" means through the 19th, not up to its
 * first second.
 */
export function endOfDay(day) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(day ?? ''));
  if (!match) return NaN;
  const [, year, month, date] = match.map(Number);
  return new Date(year, month - 1, date, 23, 59, 59).getTime();
}

/** An instant as the `yyyy-mm-dd` a date input shows, in the local day. */
export function dayOf(at) {
  const time = typeof at === 'number' ? at : Date.parse(at);
  if (!Number.isFinite(time)) return '';
  const local = new Date(time);
  const pad = (value) => String(value).padStart(2, '0');
  return `${local.getFullYear()}-${pad(local.getMonth() + 1)}-${pad(local.getDate())}`;
}

/** A reopened link updates the record it already made instead of adding one. */
export const isReopened = (link) => Boolean(link.checklistId);

/**
 * Back to waiting, with a new expiry. A link that was signed reopens filled
 * with what was SIGNED — IT's corrections included — so what the employee
 * sees is the record as it stands, not IT's first draft of it. The signed row
 * and its signature are left exactly where they are until they sign again.
 */
export function reopenFields(link, expiresAt) {
  if (!link.submitted) return { LinkStatus: LINK_STATUS.WAITING, ...expiryFields(expiresAt) };

  // Everything the employee could change the first time stays theirs to
  // change. Without this, the answers they gave would come back as IT's
  // pre-filled values, locked, and a reopen could correct nothing.
  const editable = [...new Set([...(link.editable ?? []), ...editableFields(link)])];
  return {
    LinkStatus: LINK_STATUS.WAITING,
    ...expiryFields(expiresAt),
    Preset: JSON.stringify(link.submitted),
    Editable: JSON.stringify(editable),
  };
}

export function editNote(by, at) {
  return `Edited by ${by || 'IT'} on ${formatMYT(at, 'datetime12')} (Malaysia time), after signing`;
}

// The columns an edit may change. Not the signature, not the form type, and
// not when it was submitted: those are what the employee did.
const EDITABLE_COLUMNS = [
  'Title', 'EmployeeName', 'EmployeeNo', 'Position', 'Entity', 'Department',
  'FormDate', 'AssetMatrix', 'RequestedItems', 'SerialNumbers', 'OtherRemarks',
];

/**
 * IT correcting a checklist after the employee signed it.
 *
 * Allowed, and never silent: the row and the signed copy both say who edited
 * it and when, and the values as originally signed are kept on the link the
 * first time it is edited — later edits never overwrite that copy.
 */
export function planEdit(link, values, { by, at = Date.now() }) {
  if (link.status !== LINK_STATUS.SIGNED) {
    throw new Error('Only a signed checklist can be edited');
  }

  const clean = cleanPreset(values, link.options ?? null);
  // What the employee agreed to when they signed stays on the record; IT's
  // correction neither gives nor takes it away.
  if (link.submitted?.acknowledged === true) clean.acknowledged = true;
  const full = { ...clean, formMode: link.formMode };
  // The signature and the agreement are not being changed, so they are not
  // what is being checked.
  const errors = validateChecklist({ ...full, signature: 'kept', acknowledged: true });

  const row = toChecklistItem(full);
  const checklist = Object.fromEntries(
    EDITABLE_COLUMNS.filter((column) => column in row).map((column) => [column, row[column]]),
  );
  checklist.EditedAfterSigning = editNote(by, at);

  const linkFields = {
    Submitted: JSON.stringify(clean),
    EmployeeName: clean.employeeName,
    EditedBy: by,
    EditedOn: new Date(at).toISOString(),
  };
  if (!link.originalSubmitted && link.submitted) {
    linkFields.OriginalSubmitted = JSON.stringify(link.submitted);
  }

  return { errors, values: clean, checklist, link: linkFields };
}

/**
 * The form types a waiting link may be switched to. A link made at the till
 * is tied to what the till did: a hand-out can be IN or a request, never OUT,
 * and a take-back is only ever OUT -- its signature lands on the RETURN.
 */
export function modesForLink(link) {
  const kind = link?.handovers?.kind;
  if (kind === 'return') return [OUT];
  if (kind) return [IN, INDIVIDUAL];
  return FORM_MODES.map((mode) => mode.value);
}

const itemLine = (row) => `${row.item}${Number(row.quantity) > 1 ? ` x${row.quantity}` : ''}`;

/**
 * The pre-filled values carried from one form type to another. Everything
 * but the items is shared. IN and OUT tick a list where a request names items
 * and quantities, so ticks become one of each, and every requested item
 * becomes a tick -- one with no box of its own (a desktop, a Wi-Fi adapter)
 * is ticked under its own name. A quantity above one has no place on a tick,
 * so that line is also kept in Other remarks. "Employee can edit" on the items follows them.
 */
export function switchFormMode(values, editable, toMode) {
  const fromRequest = isRequest(values.formMode);
  const toRequest = isRequest(toMode);
  const next = { ...values, formMode: toMode };
  let open = [...editable];
  const moved = [];

  if (!fromRequest && toRequest) {
    const ticked = values.checkedItems ?? [];
    next.items = ticked.length ? ticked.map((item) => ({ item, quantity: 1 })) : values.items;
    next.checkedItems = [];
    open = open.map((field) => (field === 'checkedItems' ? 'items' : field));
  } else if (fromRequest && !toRequest) {
    const rows = (values.items ?? []).filter((row) => String(row?.item ?? '').trim());
    // Every item keeps a tick, the checklist's own or one of its own name; only
    // a quantity above one has nowhere to go, so that line also goes to remarks.
    next.checkedItems = orderChecked(rows.map((row) => row.item));
    const homeless = rows.filter((row) => Number(row.quantity) > 1).map(itemLine);
    if (homeless.length) {
      next.otherRemarks = [values.otherRemarks, ...homeless].filter((line) => String(line ?? '').trim()).join('\n');
      moved.push(...homeless);
    }
    next.items = [];
    open = open.map((field) => (field === 'items' ? 'checkedItems' : field));
  }

  return { values: next, editable: [...new Set(open)], moved };
}

/**
 * IT changing what a link pre-fills, and what the employee may change, before
 * anybody has signed it. Same link, same code, same QR: nothing to resend.
 * The form type may change too (`formMode`), within `modesForLink`: the
 * server reads the type off the link when it is opened and signed, so a link
 * switched before signing makes the right checklist.
 *
 * Only while it WAITS. Mid-signing, the employee's submission would land on a
 * link that no longer says what they saw; once signed, it is "Edit" instead,
 * which leaves a note on the record.
 */
export function planPresetChange(link, { values, editable = [], formMode }, now = Date.now()) {
  if (linkState(link, now) !== 'open') {
    throw new Error('Only a link still waiting to be signed can be changed — reload to see it as it is now');
  }
  const mode = formMode || link.formMode;
  if (mode !== link.formMode && !modesForLink(link).includes(mode)) {
    throw new Error(`This link cannot become ${modeLabel(mode)}: it was made at the till for a ${link.handovers?.kind === 'return' ? 'take-back' : 'hand-out'}`);
  }
  const preset = cleanPreset(values, link.options ?? null);
  const shown = new Set(fieldsFor(mode));
  return {
    preset,
    formMode: mode,
    fields: {
      ...(mode !== link.formMode ? { FormMode: mode } : {}),
      EmployeeName: String(preset.employeeName ?? '').trim(),
      Preset: JSON.stringify(preset),
      // A blank field is the employee's anyway; listing it would say nothing.
      Editable: JSON.stringify(editable.filter((field) => shown.has(field) && !isBlankValue(field, preset[field]))),
    },
  };
}
