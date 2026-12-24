import { ConflictError, LockedError } from './errors.js';
import { readLogFile, writeLogFile } from '../src/features/serverlog/logFile.js';
import {
  LOG_LINK_KEY, BY_VISITOR, byIt, byTimeIn, checkVisit, checkOldRecord, editedBy, linkCodeOf, toForm,
} from '../src/features/serverlog/logRules.js';
import { isLinkCode, newLinkCode } from '../src/features/forms/links/linkCode.js';

/**
 * The server log: who entered the server room, when and why, kept in one
 * Excel file in the IT helpdesk site's document library.
 *
 * SharePoint refuses a save while somebody has the file open in Excel, and two
 * visitors can submit in the same second. So a record is never written to the
 * Excel file first. It is saved as a small file of its own in a "waiting"
 * folder -- from then on it cannot be lost -- and then moved into the Excel
 * file. Whatever could not be moved goes in with the next visit, or the next
 * time IT opens the page. A waiting file is deleted only once its record is
 * SEEN in the Excel file, on a later read, so a save that was overwritten by
 * another puts itself right.
 *
 * An edit or a removal is different: it has to happen in the Excel file or not
 * at all. While somebody has the file open it is refused and nothing changes.
 */

export const LOG_FILE = 'IT Portal/Server Log Access.xlsx';
export const WAITING_FOLDER = 'IT Portal/Server Log Access - waiting';
const ATTEMPTS = 3;
// The form is anonymous. Nobody visits a server room this often.
const MAX_PER_MINUTE = 30;

const waitingPath = (ref) => `${WAITING_FOLDER}/${ref}.json`;
const GONE = { status: 404, body: { state: 'gone' } };
const NOT_THERE = { status: 404, body: { error: 'This record is no longer in the log. Press Refresh to see the latest.' } };
const FILE_OPEN = { status: 423, body: { error: 'Nothing was changed, because somebody has the Excel file open. Close it and try again.' } };
const BUSY = { status: 409, body: { error: 'Nothing was changed, because the log was being saved by somebody else. Please try again.' } };

/** Every line gets a ref of its own: one typed into Excel has none, and a copied one has another's. */
function withRefs(records) {
  const seen = new Set();
  return records.map((record) => {
    const own = isLinkCode(record.ref) && !seen.has(record.ref) ? record : { ...record, ref: newLinkCode() };
    seen.add(own.ref);
    return own;
  });
}

export function createServerLogApi({ graph, now = Date.now }) {
  let recent = [];

  async function readWaiting() {
    const names = (await graph.listDocuments(WAITING_FOLDER)).filter((name) => isLinkCode(name.replace(/\.json$/, '')));
    const files = await Promise.all(names.map((name) => graph.readDocument(`${WAITING_FOLDER}/${name}`)));
    return files.flatMap((file) => {
      try {
        return file ? [JSON.parse(new TextDecoder().decode(file.bytes))] : [];
      } catch {
        return [];
      }
    });
  }

  /** The Excel file, and the waiting records that are not in it yet. */
  async function readAll() {
    const [file, waiting] = await Promise.all([graph.readDocument(LOG_FILE), readWaiting()]);
    const from = file ? await readLogFile(file.bytes) : null;
    const records = from?.records ?? [];
    const saved = new Set(records.map((record) => record.ref));
    return { file, waiting, from, records, saved, fresh: waiting.filter((record) => !saved.has(record.ref)) };
  }

  const save = async (records, { file, from }) => graph.writeDocument(
    LOG_FILE, await writeLogFile(records, { from, madeOn: new Date(now()) }), { eTag: file?.eTag },
  );

  /** Moves every waiting record into the Excel file, and answers the whole log. */
  async function settle() {
    for (let attempt = 1; ; attempt += 1) {
      const read = await readAll();
      const { file, waiting, records, saved, fresh } = read;

      await Promise.all(waiting.filter((record) => saved.has(record.ref))
        .map((record) => graph.deleteDocument(waitingPath(record.ref))));

      const all = [...records, ...fresh].sort(byTimeIn);
      const answer = { records: all, fileUrl: file?.webUrl ?? null, waiting: 0 };
      const named = withRefs(all);
      if (!fresh.length && named.every((record, i) => record === all[i])) return answer;
      try {
        await save(named, read);
        return { ...answer, records: named };
      } catch (error) {
        if (error instanceof ConflictError && attempt < ATTEMPTS) continue;
        if (error instanceof ConflictError || error instanceof LockedError) return { ...answer, waiting: fresh.length };
        throw error;
      }
    }
  }

  /**
   * Changes one record in the Excel file: `alter` answers its replacement, or
   * null to take it out. Everything else in the file is saved as it was read.
   */
  async function change(ref, alter) {
    if (!isLinkCode(ref)) return NOT_THERE;
    for (let attempt = 1; ; attempt += 1) {
      const read = await readAll();
      const all = [...read.records, ...read.fresh];
      const found = all.find((record) => record.ref === ref);
      if (!found) return NOT_THERE;
      const next = alter(found);
      // Its waiting copy goes first, or the next visit would bring it back.
      if (!next && read.waiting.some((record) => record.ref === ref)) {
        await graph.deleteDocument(waitingPath(ref));
        if (!read.saved.has(ref)) return { status: 200, body: { record: null } };
      }
      try {
        await save(all.flatMap((record) => (record === found ? next ?? [] : [record])), read);
        return { status: 200, body: { record: next } };
      } catch (error) {
        if (error instanceof LockedError) return FILE_OPEN;
        if (!(error instanceof ConflictError)) throw error;
        if (attempt >= ATTEMPTS) return BUSY;
      }
    }
  }

  /** Keeps one record for good. The same `ref` sent twice is one visit, not two. */
  async function keep(record) {
    try {
      await graph.writeDocument(waitingPath(record.ref), new TextEncoder().encode(JSON.stringify(record)));
    } catch (error) {
      if (!(error instanceof ConflictError)) throw error;
    }
    try {
      await settle();
    } catch (error) {
      // The record is safe in the waiting folder; only the Excel file is behind.
      console.error('[server-log] kept, but not yet in the Excel file', error);
    }
  }

  const isCurrent = async (code) => isLinkCode(code) && linkCodeOf(await graph.readSetting(LOG_LINK_KEY)) === code;
  const refOf = (input) => (isLinkCode(input?.ref) ? input.ref : newLinkCode());

  return {
    /** The public form: is this still the link IT is using? */
    async open(code) {
      return await isCurrent(code) ? { status: 200, body: { state: 'open' } } : GONE;
    },

    /** A visitor's own entry. The time is the server's, never the visitor's. */
    async submit(code, input) {
      if (!await isCurrent(code)) return GONE;
      const { name, purpose, errors } = checkVisit(input);
      if (Object.keys(errors).length) return { status: 422, body: { errors } };

      recent = recent.filter((at) => now() - at < 60000);
      if (recent.length >= MAX_PER_MINUTE) {
        return { status: 429, body: { error: 'Too many entries at once. Please wait a minute and try again.' } };
      }
      recent.push(now());

      const at = new Date(now()).toISOString();
      await keep({ ref: refOf(input), timeIn: at, name, purpose, recordedBy: BY_VISITOR, recordedOn: at });
      return { status: 200, body: { state: 'recorded', timeIn: at, name } };
    },

    async list() {
      return { status: 200, body: await settle() };
    },

    /** An old record typed in by IT, with its own time. */
    async add(input, caller) {
      const { name, purpose, epoch, errors } = checkOldRecord(input, now());
      if (Object.keys(errors).length) return { status: 422, body: { errors } };
      const record = {
        ref: refOf(input), timeIn: new Date(epoch).toISOString(), name, purpose,
        recordedBy: byIt(caller.name), recordedOn: new Date(now()).toISOString(),
      };
      await keep(record);
      return { status: 200, body: { record } };
    },

    /** IT correcting a record. It then says who edited it; nothing else in it changes. */
    async edit(input, caller) {
      const { name, purpose, epoch, errors } = checkOldRecord(input, now());
      if (Object.keys(errors).length) return { status: 422, body: { errors } };
      return change(input.ref, (record) => ({
        ...record,
        name,
        purpose,
        // The form holds minutes; a time left alone keeps its seconds.
        ...(toForm(record).timeIn === input.timeIn ? null : { timeIn: new Date(epoch).toISOString(), timeText: '' }),
        recordedBy: editedBy(record.recordedBy, caller.name),
      }));
    },

    async remove(input) {
      return change(input?.ref, () => null);
    },
  };
}
