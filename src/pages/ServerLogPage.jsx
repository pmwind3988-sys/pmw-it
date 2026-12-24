import { useCallback, useEffect, useMemo, useState } from 'react';
import { useSearchParams } from 'react-router-dom';
import { useIsAuthenticated } from '@azure/msal-react';
import AppShell from '../components/AppShell';
import Button from '../components/ui/Button';
import Pager from '../components/ui/Pager';
import { paginate } from '../components/ui/paginate';
import { EmptyState, ErrorBanner } from '../components/ui/Surfaces';
import { ExternalLink, Plus, QrCode, RefreshCw, Search } from '../components/ui/Icons';
import ExportMenu from '../features/devices/ui/ExportMenu';
import { SHAREPOINT_SITE_URL, useSharePointToken } from '../hooks/useRequests';
import { fetchLog, addOldRecord } from '../features/serverlog/logApi';
import { readLogLink, makeLogLink } from '../features/serverlog/logLink';
import { logTable } from '../features/serverlog/logFile';
import { filterLog, shownTime, BY_VISITOR } from '../features/serverlog/logRules';
import OldRecordDialog from '../features/serverlog/ui/OldRecordDialog';
import FormLinkDialog from '../features/serverlog/ui/FormLinkDialog';

const countOf = (list) => `${list.length} ${list.length === 1 ? 'record' : 'records'}`;
const EMPTY = { records: [], waiting: 0, fileUrl: null, canAdd: false };

/** Who entered the server room, when and why. The records live in an Excel file on SharePoint. */
export default function ServerLogPage() {
  const isAuthenticated = useIsAuthenticated();
  const acquire = useSharePointToken();
  // MSAL answers with an object; everything here wants the token string in it.
  const getToken = useCallback(async () => (await acquire()).accessToken, [acquire]);
  const [params, setParams] = useSearchParams();
  const [log, setLog] = useState(EMPTY);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [nonce, setNonce] = useState(0);
  const [open, setOpen] = useState('');
  const [size, setSize] = useState(25);
  const [at, setAt] = useState({ of: '', page: 1 });

  const [q, setQ] = useState(() => params.get('q') || '');
  const [from, setFrom] = useState(() => params.get('from') || '');
  const [to, setTo] = useState(() => params.get('to') || '');

  useEffect(() => { document.title = 'PMW IT — Server Log Access'; }, []);

  useEffect(() => {
    const next = new URLSearchParams(Object.entries({ q, from, to }).filter(([, value]) => value));
    setParams(next, { replace: true });
  }, [q, from, to, setParams]);

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let live = true;
    getToken().then(fetchLog).then(
      (found) => { if (live) { setLog(found); setError(''); setLoading(false); } },
      (failure) => { if (live) { setError(failure.message); setLoading(false); } },
    );
    return () => { live = false; };
  }, [isAuthenticated, getToken, nonce]);

  const reload = useCallback(() => { setLoading(true); setNonce((n) => n + 1); }, []);

  const add = async (values) => {
    const { record } = await addOldRecord(await getToken(), values);
    // Shown at once; the list is read again when the dialog closes.
    setLog((current) => ({ ...current, records: [...current.records, record] }));
    return record;
  };

  const loadLink = useCallback(async () => {
    const access = { siteUrl: SHAREPOINT_SITE_URL, token: await getToken() };
    return await readLogLink(access) ?? makeLogLink(access);
  }, [getToken]);

  const replaceLink = useCallback(
    async () => makeLogLink({ siteUrl: SHAREPOINT_SITE_URL, token: await getToken() }),
    [getToken],
  );

  const shown = useMemo(() => filterLog(log.records, { q, from, to }), [log.records, q, from, to]);
  const filtered = Boolean(q || from || to);
  const listKey = `${q}|${from}|${to}`;
  const page = paginate(shown, at.of === listKey ? at.page : 1, size);
  const clear = () => { setQ(''); setFrom(''); setTo(''); };

  const scope = (id, label, detail, title, records) => ({
    id, label, detail, title, empty: records.length === 0, build: () => logTable(records, { title }),
  });

  return (
    <AppShell
      title="Server Log Access"
      subtitle={loading && !log.records.length ? 'Loading the server log…' : countOf(log.records)}
      search={{ value: q, onChange: setQ, placeholder: 'Search name or purpose…' }}
      actions={(
        <>
          <Button variant="ghost" icon={RefreshCw} onClick={reload} loading={loading}>Refresh</Button>
          {log.fileUrl && (
            <Button variant="ghost" icon={ExternalLink} onClick={() => window.open(log.fileUrl, '_blank', 'noopener')}>
              Open Excel file
            </Button>
          )}
          <ExportMenu
            disabled={log.records.length === 0}
            scopes={[
              scope('view', 'What the list shows now', `${countOf(shown)}, with your filters`, 'Server log access, as viewed', shown),
              scope('all', 'Everything', `${countOf(log.records)}, filters ignored`, 'Server log access', filterLog(log.records)),
            ]}
          />
          {log.canAdd && <Button variant="secondary" icon={Plus} onClick={() => setOpen('old')}>Add old record</Button>}
          <Button icon={QrCode} onClick={() => setOpen('form')}>Show form QR</Button>
        </>
      )}
    >
      {error && <ErrorBanner message={error} onRetry={reload} busy={loading} />}
      {log.waiting > 0 && (
        <p className="sl-waiting" role="status">
          {log.waiting === 1 ? '1 record is' : `${log.waiting} records are`} shown here but not in the Excel file yet,
          because somebody has the file open. Close it, then press Refresh.
        </p>
      )}

      <div className="sl-filters">
        <label className="sl-find only-narrow-flex">
          <Search size={18} />
          <input className="ff-input" value={q} onChange={(event) => setQ(event.target.value)}
            placeholder="Search name or purpose…" aria-label="Search name or purpose" />
        </label>
        <label>From<input className="ff-input" type="date" value={from} max={to || undefined}
          onChange={(event) => setFrom(event.target.value)} /></label>
        <label>To<input className="ff-input" type="date" value={to} min={from || undefined}
          onChange={(event) => setTo(event.target.value)} /></label>
        {filtered && <Button variant="ghost" onClick={clear}>Clear filters</Button>}
      </div>

      {loading && !log.records.length ? (
        <div className="loading-card"><div className="spinner" /><p>Loading the server log…</p></div>
      ) : shown.length === 0 ? (
        !error && (
          <div className="ui-card">
            <EmptyState>
              <p>{filtered ? 'No records match these filters.' : 'No records yet. Print the form\'s QR code and put it on the server room door.'}</p>
              {filtered
                ? <Button variant="secondary" onClick={clear}>Clear filters</Button>
                : <Button icon={QrCode} onClick={() => setOpen('form')}>Show form QR</Button>}
            </EmptyState>
          </div>
        )
      ) : (
        <>
          <div className="list-table sl-table">
            <table>
              <thead><tr><th>Date time in</th><th>Name</th><th>Purpose of visit</th></tr></thead>
              <tbody>
                {page.rows.map((record, index) => (
                  <tr key={record.ref || `${page.from + index}`}>
                    <td className="sl-when">{shownTime(record)}</td>
                    <td className="sl-name">
                      {record.name || '—'}
                      {record.recordedBy && record.recordedBy !== BY_VISITOR && <small>{record.recordedBy}</small>}
                    </td>
                    <td className="sl-why">{record.purpose || '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <Pager page={page} onPage={(next) => setAt({ of: listKey, page: next })} size={size} onSize={setSize} label="records" />
        </>
      )}

      {open === 'old' && <OldRecordDialog onAdd={add} onClose={() => { setOpen(''); reload(); }} />}
      {open === 'form' && (
        <FormLinkDialog load={loadLink} replace={replaceLink} canReplace={log.canAdd} onClose={() => setOpen('')} />
      )}
    </AppShell>
  );
}
