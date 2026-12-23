import { emailOf } from './detectedEmail.js';

/**
 * Employee numbers, out of HR's own `Approval Directory` list. Pure.
 *
 * There is one number and HR has it: the portal keeps no copy. A machine is
 * matched by its Detected email and by nothing else -- never by name.
 *
 * HR's forms run on this list (`pmw-hrform/src/utils/approvalDirectory.ts`):
 * they route approvals on it, and match forms filled in without sign-in to a
 * person by this number. So a write here touches the number and nothing else,
 * and a person added here arrives UNCONFIRMED, which that portal reads as
 * "waiting for HR's review" and never routes on.
 */
export const DIRECTORY_LIST = 'Approval Directory';

export const EMPLOYEE_STATUS = {
  found: 'Has a number',
  blank: 'No number in HR',
  missing: 'Not in HR',
  several: 'More than one in HR',
  noEmail: 'No email',
  // Loading, or HR's list could not be opened. Never to be read as "Not in HR".
  unread: 'HR not read',
};

/** What the filter offers; `unread` is a state of the page, not of a machine. */
export const EMPLOYEE_STATUSES = [
  EMPLOYEE_STATUS.found, EMPLOYEE_STATUS.blank, EMPLOYEE_STATUS.missing,
  EMPLOYEE_STATUS.several, EMPLOYEE_STATUS.noEmail,
];

const WANTED = {
  email: 'PersonEmail',
  name: 'PersonName',
  employeeNo: 'EmployeeId',
  isActive: 'IsActive',
  source: 'Source',
  confirmed: 'Confirmed',
};

const columnKey = (name) => String(name ?? '').toLowerCase().replace(/_x0020_/g, '').replace(/[\s_-]/g, '');

/**
 * Which real column holds each field, or null. A column made by hand as
 * "Employee ID" is really `Employee_x0020_ID`, and naming one that does not
 * exist fails the whole request, so they are looked up rather than assumed.
 */
export function mapColumns(fields) {
  const real = new Map();
  for (const field of fields ?? []) {
    const key = field.EntityPropertyName || field.InternalName;
    for (const alias of [field.Title, field.StaticName, field.InternalName, field.EntityPropertyName]) {
      if (alias && key) real.set(columnKey(alias), key);
    }
  }
  return Object.fromEntries(Object.entries(WANTED)
    .map(([field, name]) => [field, real.get(columnKey(name)) ?? null]));
}

const text = (value) => String(value ?? '').trim();

export function toPerson(item, columns) {
  const read = (field) => (columns[field] ? item[columns[field]] : undefined);
  const active = read('isActive');
  return {
    id: item.Id ?? item.ID ?? null,
    email: text(read('email')).toLowerCase(),
    name: text(read('name')),
    employeeNo: text(read('employeeNo')),
    // Blank reads as active, as HR's portal reads it.
    isActive: active === undefined || active === null || active === '' ? true : Boolean(active),
  };
}

/** `PC 069` and `pc069` are one number. */
export const numberKey = (value) => String(value ?? '').replace(/\s+/g, '').toUpperCase();

function lookup(matches) {
  if (!matches?.length) return { employeeStatus: EMPLOYEE_STATUS.missing };
  const person = matches.find((row) => row.employeeNo) ?? matches[0];
  const known = { hrName: person.name || null, hrInactive: matches.every((row) => !row.isActive), hrRows: matches.length };
  const numbers = new Set(matches.map((row) => numberKey(row.employeeNo)).filter(Boolean));
  if (numbers.size > 1) return { ...known, employeeStatus: EMPLOYEE_STATUS.several };
  if (!numbers.size) return { ...known, employeeStatus: EMPLOYEE_STATUS.blank };
  return { ...known, employeeStatus: EMPLOYEE_STATUS.found, employeeNo: person.employeeNo };
}

const NOTHING = { employeeNo: null, hrName: null, hrInactive: false, hrRows: 0 };

/** Every machine with its owner's number. `people` is null until HR's list has been read. */
export function joinEmployees(devices, people) {
  const byEmail = new Map();
  for (const person of people ?? []) {
    if (person.email) byEmail.set(person.email, [...(byEmail.get(person.email) ?? []), person]);
  }
  return devices.map((device) => {
    const email = emailOf(device.detectedEmail);
    if (!email) return { ...device, ...NOTHING, employeeStatus: EMPLOYEE_STATUS.noEmail };
    if (!people) return { ...device, ...NOTHING, employeeStatus: EMPLOYEE_STATUS.unread };
    return { ...device, ...NOTHING, ...lookup(byEmail.get(email)) };
  });
}

const MAX = 255;

/**
 * What saving a number writes to HR's list, or why it may not. `people` must
 * have been read just now, and `expected` is the number the screen showed: if
 * HR's differs, somebody changed it meanwhile and is not overwritten.
 * A blank number removes it; the person stays.
 */
export function planEmployeeNo({
  people, columns, email: rawEmail, name, employeeNo, expected = '',
}) {
  const email = emailOf(rawEmail);
  const next = text(employeeNo);
  if (!email) return { error: 'This machine has no email to find its owner in HR’s directory with.' };
  if (!columns.email || !columns.employeeNo) {
    return { error: 'HR’s directory has no email or employee no. column, so there is nowhere to save it.' };
  }
  if (next.length > MAX) return { error: 'That number is too long.' };

  const mine = people.filter((person) => person.email === email);
  if (mine.length > 1) return { error: `HR lists ${email} more than once. HR has to fix that first.` };
  const [person] = mine;
  const current = person?.employeeNo ?? '';
  if (current !== text(expected)) {
    return { error: `HR’s directory changed since this page loaded. The number there is now ${current || 'blank'}.` };
  }

  if (next) {
    const holder = people.find((other) => other !== person && numberKey(other.employeeNo) === numberKey(next));
    if (holder) {
      return { error: `${next} already belongs to ${holder.name || holder.email || 'someone else'} in HR’s directory.` };
    }
  }
  if (next === current) return { action: 'none' };
  if (person) return { action: 'update', id: person.id, body: { [columns.employeeNo]: next } };

  if (!columns.source || !columns.confirmed) {
    return { error: 'This person is not in HR’s directory, and it cannot mark a new person for review. Ask HR to add them.' };
  }
  const personName = text(name);
  if (!personName) return { error: 'Type the person’s name, so HR knows who this is.' };
  return {
    action: 'create',
    body: {
      Title: personName,
      [columns.email]: email,
      [columns.employeeNo]: next,
      ...(columns.name ? { [columns.name]: personName } : {}),
      ...(columns.isActive ? { [columns.isActive]: true } : {}),
      [columns.source]: 'auto',
      [columns.confirmed]: false,
    },
  };
}
