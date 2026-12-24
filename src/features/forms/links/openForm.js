/**
 * The open checklist: `/asset-checklist` for anybody, with no link made first.
 *
 * Its setting is one JSON value in `IT Portal Settings`, written by the portal
 * and read by the server on every visit. Nothing saved yet means the form is
 * open, with the built-in entities and a typed department.
 *
 * Pure, and shared by both sides.
 */

export const OPEN_FORM_PATH = '/asset-checklist';
export const OPEN_FORM_KEY = 'openChecklist';
/** `CreatedByName` on the link row a public submission makes for itself. */
export const PUBLIC_FORM = 'Public form';

export const fromPublicForm = (link) => link?.createdByName === PUBLIC_FORM && !link.createdByEmail;

const isObject = (value) => value !== null && typeof value === 'object' && !Array.isArray(value);

export function parseOpenForm(raw) {
  let value = null;
  try {
    value = JSON.parse(raw);
  } catch {
    // Never saved, or not ours: the defaults below.
  }
  const options = isObject(value?.options) && Array.isArray(value.options.entities) ? value.options : null;
  return { paused: value?.paused === true, options };
}
