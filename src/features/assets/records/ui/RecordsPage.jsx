import { useMemo, useState } from 'react';
import { useSearchParams } from 'react-router-dom';
import AppShell from '../../../../components/AppShell';
import Button from '../../../../components/ui/Button';
import { Plus, RefreshCw } from '../../../../components/ui/Icons';
import ExportMenu from '../../../devices/ui/ExportMenu';
import { formatMYT } from '../../../../utils/malaysiaTime';
import { buildRecordExport } from '../recordExport';
import { describeFilters, filterRecords, readFilters } from '../recordFilters';
import { useDeviceAdmin } from '../../../devices/useDeviceAdmin';
import { useAddedOut } from '../useAddedOut';
import { useRecords } from '../useRecords';
import { useRefresh } from '../useRefresh';
import HoldingTabs from './HoldingTabs';
import MissingOutDialog from './MissingOutDialog';
import RecordsView from './RecordsView';
import RefreshDialog from './RefreshDialog';

const countOf = (list) => `${list.length} record${list.length === 1 ? '' : 's'}`;

/** The In / Out records tab of "Who has what". */
export default function RecordsPage() {
  const [params] = useSearchParams();
  const { records, refreshedAt, loading, error, reload } = useRecords();
  const refresh = useRefresh({ onChanged: reload });
  // Owners of the IT helpdesk site only. Nobody else is shown that this exists.
  const admin = useDeviceAdmin();
  const addedOut = useAddedOut({ onChanged: reload });
  const [adding, setAdding] = useState(false);
  const filters = useMemo(() => readFilters(params), [params]);
  const shown = useMemo(() => filterRecords(records, filters), [records, filters]);

  const scope = (id, label, detail, title, list, note) => ({
    id, label, detail, title, empty: list.length === 0, build: () => buildRecordExport(list, { title, note }),
  });

  return (
    <AppShell
      title="Who has what"
      subtitle={refreshedAt
        ? `Power App records last updated ${formatMYT(refreshedAt, 'datetime12')}`
        : 'What people received, handed back or asked for'}
      actions={(
        <>
          {admin && (
            <Button variant="ghost" size="sm" icon={Plus} disabled={!records.length || Boolean(error)} onClick={() => setAdding(true)}>
              Add missing OUT
            </Button>
          )}
          <Button
            variant="secondary" size="sm" icon={RefreshCw}
            loading={refresh.state.phase === 'running'} onClick={refresh.start}
          >
            Refresh from Power App
          </Button>
          <ExportMenu
            disabled={records.length === 0}
            scopes={[
              scope('view', 'What the list shows now', `${countOf(shown)}, with your filters`,
                'In Out records, as viewed', shown, describeFilters(filters)),
              scope('all', 'Everything', `${countOf(records)}, filters ignored`,
                'In Out records, everything', records, 'every record'),
            ]}
          />
        </>
      )}
    >
      <HoldingTabs view="records" />
      <RecordsView records={records} filters={filters} loading={loading} error={error} onReload={reload} onRemove={admin ? addedOut.remove : undefined} />
      {adding && <MissingOutDialog records={records} onAdd={addedOut.add} onClose={() => setAdding(false)} />}
      {refresh.state.phase !== 'idle' && (
        <RefreshDialog state={refresh.state} onStart={refresh.start} onStop={refresh.stop} onClose={refresh.close} />
      )}
    </AppShell>
  );
}
