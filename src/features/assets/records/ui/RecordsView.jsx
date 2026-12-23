import { useCallback, useMemo, useState } from 'react';
import { useSearchParams } from 'react-router-dom';
import { ErrorBanner, EmptyState } from '../../../../components/ui/Surfaces';
import Pager from '../../../../components/ui/Pager';
import { paginate } from '../../../../components/ui/paginate';
import { FILTER_KEYS, filterOptions, filterRecords, typeCounts } from '../recordFilters';
import RecordFilters from './RecordFilters';
import RecordPanel from './RecordPanel';
import RecordTable from './RecordTable';

/** IN, OUT and Request records in one list. Filters live in the address. */
export default function RecordsView({ records, filters, loading, error, onReload, onRemove }) {
  const [, setParams] = useSearchParams();
  const [openKey, setOpenKey] = useState(null);
  const [size, setSize] = useState(50);
  const [at, setAt] = useState({ of: '', page: 1 });

  const shown = useMemo(() => filterRecords(records, filters), [records, filters]);
  const counts = useMemo(() => typeCounts(records, filters), [records, filters]);
  const options = useMemo(() => filterOptions(records), [records]);

  // The page number belongs to one filtered list; any other list starts at its first page.
  const of = `${JSON.stringify(filters)}|${size}`;
  const page = paginate(shown, at.of === of ? at.page : 1, size);
  const open = shown.find((record) => record.key === openKey) ?? null;

  const set = (changes) => setParams((current) => {
    const next = new URLSearchParams(current);
    for (const [key, value] of Object.entries(changes)) {
      if (value) next.set(key, value);
      else next.delete(key);
    }
    return next;
  }, { replace: true });

  const close = useCallback(() => {
    setOpenKey(null);
    // Back to the name that opened it, so a keyboard keeps its place in the list.
    if (openKey) document.querySelector(`[data-record="${CSS.escape(openKey)}"]`)?.focus();
  }, [openKey]);

  return (
    <div className="ior">
      {error && <ErrorBanner message={error} onRetry={onReload} />}
      <RecordFilters
        filters={filters} options={options} counts={counts} shown={shown.length}
        onSet={set} onClear={() => set(Object.fromEntries(FILTER_KEYS.map((key) => [key, ''])))}
      />
      {loading && !records.length && <div className="spinner" />}
      {!loading && !shown.length && !(error && !records.length) && (
        <EmptyState>
          {records.length
            ? 'No record matches. Clear a filter or choose All.'
            : 'No records yet. Press "Refresh from Power App" to bring them in.'}
        </EmptyState>
      )}
      {shown.length > 0 && (
        <div className={`ior-body${open ? ' ior-body-open' : ''}`}>
          <div className="ior-list">
            <RecordTable rows={page.rows} openKey={openKey} onOpen={setOpenKey} />
            <Pager page={page} onPage={(next) => setAt({ of, page: next })} size={size} onSize={setSize} label="records" />
          </div>
          {open && <RecordPanel record={open} onClose={close} onRemove={onRemove} />}
        </div>
      )}
    </div>
  );
}
