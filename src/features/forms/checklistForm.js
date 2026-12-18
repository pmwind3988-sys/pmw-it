/**
 * The asset checklist, declared as data.
 *
 * This is the employee's own signed record of what they received or handed
 * back — not a request, and not connected to the asset register, which is IT's
 * own. It follows the IT ASSET TRACKING FORM supplied as the reference: its
 * fields, its order, and its branching.
 *
 * Kept apart from the page so that "an OUT checklist needs a signature" and
 * "an individual request needs at least one item" can be tested without
 * rendering anything. Those rules are the part that can be wrong without
 * looking wrong.
 */

/**
 * What the form READS and what it STORES are deliberately different.
 *
 * The reference form says IN / OUT / INDIVIDUAL REQUEST. The list already holds
 * `In` / `Out` / `Individual Request` on every checklist ever signed, and
 * changing the stored strings would orphan all of them. So the label is the
 * reference's and the value is the list's, mapped in one place.
 */
export const FORM_MODES = [
  {
    value: 'In',
    label: 'IN',
    description: 'New Joiner Provisioning',
  },
  {
    value: 'Out',
    label: 'OUT',
    description: 'Exit / Offboarding',
  },
  {
    value: 'Individual Request',
    label: 'INDIVIDUAL REQUEST',
    description: '(Ad-Hoc) Request',
  },
];

export const IN = 'In';
export const OUT = 'Out';
export const INDIVIDUAL = 'Individual Request';

export const ENTITIES = ['PMW', 'PCI', 'PML', 'WB'];

/**
 * What an IN or OUT checklist ticks off. Shorter than the request list below
 * and that is the reference form's own distinction, not an oversight: a
 * handover checklist covers what a person is issued, where an ad-hoc request
 * can also be for a cable or a spare desktop.
 */
export const CHECKLIST_ITEMS = [
  'Laptop',
  'Mouse',
  'Monitor',
  'Keyboard',
  'Speaker',
  'Earphone',
  'Phone & Simcard',
  'Locker Key',
];

export const REQUESTABLE_ITEMS = [
  'Laptop',
  'Desktop',
  'Mouse',
  'Monitor',
  'Keyboard',
  'HDMI Cable',
  'VGA Cable',
  'Speaker',
  'Earphone',
  'Phone & Simcard',
  'Locker Key',
];

/**
 * Anything else can be named too -- a Wi-Fi adapter, a docking station. The
 * lists above are the boxes the form offers; they are not a limit on what can
 * be handed over, and a handover of something unlisted must still be signable.
 */
export const MAX_ITEM_NAME = 80;
export const MAX_OTHER_ITEMS = 10;

export const cleanItemName = (value) =>
  String(value ?? '').replace(/\s+/g, ' ').trim().slice(0, MAX_ITEM_NAME);

const sameName = (a, b) => a.toLowerCase() === b.toLowerCase();

/** A listed item named the way the list spells it, or null for one of the employee's own. */
export const listedName = (name, list = CHECKLIST_ITEMS) => list.find((item) => sameName(item, name)) ?? null;

/**
 * The ticked items of an IN/OUT checklist, tidied: the listed ones in the
 * form's order, then up to MAX_OTHER_ITEMS others as typed, with no repeats.
 */
export function orderChecked(values) {
  const names = (Array.isArray(values) ? values : []).map(cleanItemName).filter(Boolean);
  const known = CHECKLIST_ITEMS.filter((item) => names.some((name) => sameName(name, item)));
  const others = [];
  for (const name of names) {
    if (listedName(name) || others.some((other) => sameName(other, name))) continue;
    if (others.length < MAX_OTHER_ITEMS) others.push(name);
  }
  return [...known, ...others];
}

export const modeLabel = (value) =>
  FORM_MODES.find((mode) => mode.value === value)?.label ?? value ?? '';

/** IN and OUT tick a list; an individual request names items and quantities. */
export const isRequest = (mode) => mode === INDIVIDUAL;

/**
 * What the employee agrees to when they RECEIVE something: shown above the
 * signature on IN and INDIVIDUAL REQUEST, ticked before signing, and printed
 * on the signed copy. OUT is handing things back, so it has none.
 */
export const needsAcknowledgement = (mode) => mode === IN || mode === INDIVIDUAL;

export const ACKNOWLEDGEMENT = {
  title: 'Employee acknowledgement',
  agree: 'I have read and agree to the above.',
  agreed: 'Read and agreed by the employee before signing.',
  points: [
    'The equipment remains the property of PMW Group and is issued to me for company work only.',
    'I am responsible for its safekeeping and proper use. I will not lend, sell or give it to anyone else without IT’s approval.',
    'I will not install unlicensed software, or remove or switch off the security settings IT has put on it.',
    'I will report any loss, theft or damage to IT straight away. Loss or damage caused by my negligence may be charged to me, as decided by management.',
    'I will return all of it, with its chargers and accessories, in good condition when I leave the company or when IT asks for it.',
  ],
};

export const acknowledgementIntro = (mode) => (isRequest(mode)
  ? 'By signing below, I confirm I have received the items I requested above in good working order, and I agree that:'
  : 'By signing below, I confirm I have received the items listed above in good working order, and I agree that:');

export function newItemRow() {
  return { item: '', quantity: 1 };
}

export function emptyChecklist() {
  return {
    formMode: '',
    employeeName: '',
    employeeNo: '',
    position: '',
    entity: '',
    department: '',
    // The date the employee says it happened on, which is theirs to change.
    // The instant it was actually submitted is stamped separately at save.
    formDate: todayValue(),
    checkedItems: [],
    items: [newItemRow()],
    serialNumbers: '',
    otherRemarks: '',
    // Ticked by the employee themself, never pre-filled by IT.
    acknowledged: false,
    signature: null,
  };
}

/** `yyyy-mm-dd` in the LOCAL day, not UTC — near midnight those differ. */
export function todayValue(now = new Date()) {
  const offset = now.getTimezoneOffset() * 60000;
  return new Date(now.getTime() - offset).toISOString().slice(0, 10);
}

/**
 * The fields step two shows, given the mode. The page renders whatever this
 * returns rather than deciding for itself, so the branching is one testable
 * answer instead of conditions scattered through JSX.
 */
export const CHECKLIST_STEPS = ['Form type', 'Details'];

export function fieldsFor(mode) {
  const common = ['employeeName', 'employeeNo', 'position', 'entity', 'department', 'formDate'];
  const closing = ['serialNumbers', 'otherRemarks', 'signature'];

  if (isRequest(mode)) return [...common, 'items', ...closing];
  return [...common, 'checkedItems', ...closing];
}
