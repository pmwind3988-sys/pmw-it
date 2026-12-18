/**
 * Warranties out of the text of a maker's warranty page, copied with Ctrl+A /
 * Ctrl+C and pasted into the portal. Pure: nothing is fetched, nothing leaves
 * the browser.
 *
 * Dell and HP word their pages differently and change them, so this reads
 * SHAPES rather than one layout: a line (or a table row) with a date in it,
 * named by the text beside it or by the nearest line above that sounds like a
 * warranty. Start, purchase and ship dates are skipped; on a row with two
 * dates the later one is the end. When nothing is found it says so -- it
 * never guesses a date.
 */

const MONTHS = {
  jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11,
};
const MONTH = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';

// Each returns [year, monthIndex, day] from its match.
const PATTERNS = [
  // 2027-03-12, 2027/03/12
  { re: /\b(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\b/g, parts: (m) => [+m[1], +m[2] - 1, +m[3]] },
  // 12 Mar 2027, 12-MAR-2027, 12 March, 2027
  { re: new RegExp(`\\b(\\d{1,2})(?:st|nd|rd|th)?[\\s-]+${MONTH}\\.?[\\s,-]+(\\d{4})\\b`, 'gi'), parts: (m) => [+m[3], MONTHS[m[2].slice(0, 3).toLowerCase()], +m[1]] },
  // March 12, 2027, Mar 12 2027
  { re: new RegExp(`\\b${MONTH}\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?,?\\s+(\\d{4})\\b`, 'gi'), parts: (m) => [+m[3], MONTHS[m[1].slice(0, 3).toLowerCase()], +m[2]] },
  // 12/03/2027: day first, as Malaysia writes it, unless the first number cannot be a month day pair that way.
  {
    re: /\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\b/g,
    parts: (m) => (+m[2] > 12 ? [+m[3], +m[1] - 1, +m[2]] : [+m[3], +m[2] - 1, +m[1]]),
  },
];

/** Every date in a line, at local noon (a picked day never shifts), in the order written. */
export function datesIn(line) {
  const found = [];
  const taken = [];
  for (const { re, parts } of PATTERNS) {
    re.lastIndex = 0;
    let m;
    while ((m = re.exec(line)) !== null) {
      const start = m.index;
      const end = start + m[0].length;
      if (taken.some(([a, b]) => start < b && end > a)) continue;
      const [y, mo, d] = parts(m);
      if (y < 1990 || y > 2100 || mo < 0 || mo > 11 || d < 1 || d > 31) continue;
      const date = new Date(y, mo, d, 12);
      if (date.getMonth() !== mo) continue; // 31 Feb
      taken.push([start, end]);
      found.push({ at: start, endsOn: date.getTime(), text: m[0] });
    }
  }
  return found.sort((a, b) => a.at - b.at);
}

const SKIP = /\b(start(?:ed|s)?|purchase[ds]?|bought|ship(?:ped|s)?|manufactur\w*|registered|last updated|as of|today|printed|copyright|©)\b/i;
const END = /\b(end(?:s|ed)?|expir\w*|until|valid (?:to|till|thru|through)|coverage ends?)\b/i;
const NAMEY = /\b(warranty|support|service|care|protect\w*|coverage|onsite|on-site|next business day|nbd|accidental|damage|premium|basic|base|limited|keep your|parts|labou?r|depot|carry[- ]in|pick[- ]?up|return|extended|plus|pro\w*|hardware|battery)\b/i;
const NOISE = /^(warranty|warranties|details?|status|active|expired|in warranty|out of warranty|service tag|serial( number)?|product|end date|start date|dates?|type|coverage|view details|show more|learn more|see details)$/i;

const tidy = (text) => text
  .replace(/\b(start|end)\s*date\b/gi, '')
  .replace(/\b(expir\w*|ends?|until|from|to)\b/gi, '')
  .replace(/[|\t:•·,–—-]+/g, ' ')
  .replace(/\s+/g, ' ')
  .trim();

const nameLike = (text) => {
  const t = tidy(text);
  return t.length >= 3 && t.length <= 80 && !NOISE.test(t) && /[a-z]/i.test(t) && NAMEY.test(t) ? t : null;
};

/**
 * `[{ name, endsOn, main }]`, the main one the warranty that lasts longest.
 * Empty when the text holds no end date.
 */
export function readPastedPage(text) {
  const lines = String(text ?? '').split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const entries = [];
  let lastName = null;
  let pendingEnd = false;
  let pendingStart = false;
  // A start date read on its own line, waiting for the end date it belongs to.
  let startDate = null;

  lines.forEach((line) => {
    const dates = datesIn(line);
    if (dates.length === 0) {
      const name = nameLike(line);
      if (name) lastName = name;
      // "End date" alone on a line: the date is on the next one.
      pendingEnd = END.test(line) && line.length < 40;
      // "Start date" alone on a line: the next line's date is a start, not an end.
      pendingStart = !pendingEnd && SKIP.test(line) && line.length < 40;
      return;
    }

    let rest = line;
    dates.forEach((d) => { rest = rest.replace(d.text, ' '); });
    const ownName = nameLike(rest);

    // A line that is only a start / purchase / ship date is not an end.
    const isSkip = SKIP.test(rest) && !END.test(rest) && dates.length === 1;
    if ((isSkip || (pendingStart && !ownName && dates.length === 1)) && !pendingEnd) {
      // Only a start date is kept; purchase and ship dates are not a warranty's.
      if (/\bstart/i.test(rest) || pendingStart) startDate = dates[0].endsOn;
      pendingStart = false;
      return;
    }

    const endsOn = Math.max(...dates.map((d) => d.endsOn));
    const earliest = Math.min(...dates.map((d) => d.endsOn));
    const startsOn = dates.length > 1 ? earliest : (startDate !== null && startDate < endsOn ? startDate : null);
    const name = ownName ?? lastName ?? 'Warranty';
    entries.push({ name, ...(startsOn !== null ? { startsOn } : {}), endsOn });
    startDate = null;
    pendingEnd = false;
    pendingStart = false;
  });

  // The same warranty is often printed twice (summary and table): keep one.
  const seen = new Map();
  for (const entry of entries) {
    const key = `${entry.name.toLowerCase()}|${entry.endsOn}`;
    if (!seen.has(key)) seen.set(key, entry);
  }
  // A summary line ("Warranty · 28 Feb 2026") that repeats a named entry's date adds nothing.
  const named = [...seen.values()];
  const kept = named.filter((e) => e.name !== 'Warranty' || !named.some((o) => o !== e && o.endsOn === e.endsOn));

  if (kept.length === 0) return [];
  const longest = kept.reduce((best, e) => (e.endsOn > best.endsOn ? e : best));
  return kept.map((e) => ({ ...e, main: e === longest }));
}
