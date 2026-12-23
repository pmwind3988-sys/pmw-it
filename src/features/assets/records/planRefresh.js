/**
 * What one refresh has to write. Pure.
 *
 * Matched on the Power App's own record id and nothing else: names repeat, and
 * employee numbers there include "-" and "INTERN".
 */

export function planRefresh(incoming, existing) {
  const copies = new Map();
  // Two refreshes at the same moment could copy a record twice; the first copy is the one kept up.
  for (const row of existing) if (!copies.has(row.sourceId)) copies.set(row.sourceId, row);

  const add = [];
  const update = [];
  let unchanged = 0;
  const seen = new Set();

  for (const record of incoming) {
    if (!record.sourceId || seen.has(record.sourceId)) continue;
    seen.add(record.sourceId);
    const copy = copies.get(record.sourceId);
    if (!copy) add.push({ record, copy: null });
    else if (!record.version || copy.version !== record.version || copy.gone || copy.signaturePending) update.push({ record, copy });
    else unchanged += 1;
  }

  const absent = [...copies.values()].filter((copy) => !copy.gone && !seen.has(copy.sourceId));
  // Somebody whose Power App role shows them only some records reads a short
  // list that looks complete. Most of the list vanishing at once is that, not
  // a clear-out, so nothing is marked and the person is told.
  const suspicious = absent.length > 5 && absent.length > copies.size / 2;

  return {
    add, update, unchanged, total: seen.size,
    remove: suspicious ? [] : absent,
    held: suspicious ? absent.length : 0,
  };
}
