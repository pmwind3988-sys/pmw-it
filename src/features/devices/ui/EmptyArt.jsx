/**
 * Flat, friendly illustrations for the places a machine page has nothing to
 * show -- an empty tab, a search with no match, a field the scan left blank.
 * Drawn inline in the "corporate Memphis" manner: a soft blob behind, one
 * long-limbed figure with a small head, one object that names the subject.
 * Colours come from the theme (`--ea-*` in devices-machine.css), so dark mode
 * gets darker blobs rather than a white card. Decorative: the words beside
 * every illustration carry the message.
 */

/** The figure: small head, big body, long arms. `reach` lifts the right arm. */
function Figure({ x = 0, y = 0, reach = false, flip = false }) {
  return (
    <g transform={`translate(${x} ${y})${flip ? ' scale(-1 1)' : ''}`}>
      <path d="M-14 62 q-4 22 -2 34 M14 62 q6 20 10 34" className="ea-limb" />
      <path d="M-18 24 q18 -10 36 0 l4 40 q-22 8 -44 0 z" className="ea-body" />
      {reach
        ? <path d="M16 30 q16 -6 26 -24" className="ea-limb" />
        : <path d="M16 30 q12 14 8 30" className="ea-limb" />}
      <path d="M-16 30 q-14 12 -10 30" className="ea-limb" />
      <circle cx="0" cy="10" r="9" className="ea-skin" />
      <path d="M-9 8 q4 -12 16 -6 q4 2 2 6 q-8 -4 -18 0 z" className="ea-hair" />
    </g>
  );
}

const SCENES = {
  // An empty box: no programs listed.
  software: (
    <>
      <path d="M22 70 q-6 -40 34 -48 q40 -8 70 14 q26 22 8 50 q-20 30 -66 22 q-40 -6 -46 -38z" className="ea-blob" />
      <rect x="86" y="58" width="44" height="34" rx="3" className="ea-thing" />
      <path d="M86 58 l10 -12 h44 l-10 12 z" className="ea-thing-top" />
      <circle cx="108" cy="75" r="4" className="ea-dot" />
      <Figure x={56} y={18} reach />
    </>
  ),
  // A clock face: nothing has happened to this machine yet.
  history: (
    <>
      <path d="M18 60 q4 -42 52 -42 q56 0 70 30 q12 30 -22 48 q-34 18 -72 4 q-30 -12 -28 -40z" className="ea-blob" />
      <circle cx="112" cy="46" r="20" className="ea-thing" />
      <path d="M112 34 v12 l8 6" className="ea-hand" />
      <Figure x={58} y={20} reach />
    </>
  ),
  // A magnifier over nothing: the search matched no field.
  search: (
    <>
      <path d="M26 54 q10 -36 56 -36 q48 2 58 34 q8 32 -30 46 q-40 14 -70 -4 q-22 -14 -14 -40z" className="ea-blob" />
      <circle cx="112" cy="48" r="16" className="ea-ring" />
      <path d="M124 60 l14 14" className="ea-hand" />
      <Figure x={62} y={20} reach />
    </>
  ),
  // A blank sheet: no scan report stored.
  report: (
    <>
      <path d="M20 62 q0 -44 50 -46 q52 -2 68 28 q14 30 -18 50 q-34 20 -74 6 q-28 -10 -26 -38z" className="ea-blob" />
      <rect x="96" y="22" width="34" height="46" rx="3" className="ea-thing" />
      <path d="M103 34 h20 M103 42 h14 M103 50 h18" className="ea-line" />
      <Figure x={58} y={20} reach />
    </>
  ),
  // A chip with nothing in it: no parts listed.
  parts: (
    <>
      <path d="M24 58 q6 -40 52 -40 q50 0 62 30 q10 30 -26 46 q-36 14 -68 0 q-26 -12 -20 -36z" className="ea-blob" />
      <rect x="96" y="30" width="30" height="30" rx="4" className="ea-thing" />
      <path d="M100 26 v-6 M110 26 v-6 M120 26 v-6 M100 64 v6 M110 64 v6 M120 64 v6" className="ea-line" />
      <Figure x={58} y={20} />
    </>
  ),
  // Two chairs, one empty: nobody recorded against the machine.
  owners: (
    <>
      <path d="M18 58 q8 -40 58 -40 q48 0 62 32 q12 30 -24 44 q-38 16 -72 0 q-28 -12 -24 -36z" className="ea-blob" />
      <path d="M100 52 h26 v8 h-26 z M104 60 v24 M122 60 v24 M100 52 v-22" className="ea-chair" />
      <Figure x={58} y={20} flip />
    </>
  ),
};

/** A large illustration over a line of text, for an empty tab or panel. */
export function EmptyArt({ kind = 'software', children }) {
  return (
    <div className="ea">
      <svg viewBox="0 0 160 120" width="180" height="135" aria-hidden="true" focusable="false">
        {SCENES[kind] ?? SCENES.software}
      </svg>
      <p className="ea-text">{children}</p>
    </div>
  );
}

/** The inline version for one blank field: a tiny blob-and-dash mark and words. */
export function BlankValue({ label = 'Not in the scan' }) {
  return (
    <span className="ea-blank">
      <svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true" focusable="false">
        <path d="M4 12 q0 -8 9 -8 q8 0 8 7 q0 9 -9 9 q-8 0 -8 -8z" className="ea-blob" />
        <path d="M8 12 h8" className="ea-hand" />
      </svg>
      {label}
    </span>
  );
}
