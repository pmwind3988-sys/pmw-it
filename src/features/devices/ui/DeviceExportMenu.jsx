import { useState } from 'react';
import { ALL_COLUMNS } from '../columnSets';
import { buildDeviceExport } from '../export/deviceExport';
import { buildPrinterExport } from '../export/printerExport';
import { pickPrinters } from '../printers/printerSheet';
import ExportMenu from './ExportMenu';
import IncludePrintersDialog, { ALL_PRINTERS, NO_PRINTERS } from './IncludePrintersDialog';

const machines = (n) => `${n} machine${n === 1 ? '' : 's'}`;

/**
 * Export the List, as Excel or CSV, in one of two scopes: what is in view (the
 * rows the filters keep, on every page, in the order and columns on screen) or
 * everything (every machine, spares and retired included, and every column).
 * Excel then asks which printers to add, on a sheet of their own; a CSV is one
 * table, so it holds the machines only and asks nothing.
 */
export default function DeviceExportMenu({ rows, columns, devices, filterNote, loadPrinters }) {
  const [asking, setAsking] = useState(null); // { printers, error, answer } while the dialog is open

  const askPrinters = async () => {
    let printers = [];
    let error = '';
    try {
      printers = await loadPrinters();
    } catch (failure) {
      error = failure.message;
    }
    if (!printers.length && !error) return { printers, choice: NO_PRINTERS };
    const choice = await new Promise((answer) => { setAsking({ printers, error, answer }); });
    setAsking(null);
    return { printers, choice };
  };

  const scope = (id, label, detail, title, list, cols, note) => ({
    id, label, detail, title, empty: list.length === 0,
    build: async (format) => {
      const exported = () => buildDeviceExport(list, cols, { title, note });
      if (format !== 'xlsx' || !loadPrinters) return exported();
      const { printers, choice } = await askPrinters();
      if (choice === null) return null;
      if (choice === NO_PRINTERS) return exported();
      const wanted = choice === ALL_PRINTERS ? printers : pickPrinters(printers, { region: choice });
      const which = choice === ALL_PRINTERS ? 'All printers' : `${choice} only`;
      return { ...exported(), moreSheets: [buildPrinterExport(wanted, { note: which })] };
    },
  });

  return (
    <>
      <ExportMenu
        disabled={devices.length === 0}
        scopes={[
          scope('view', 'What the list shows now', `${machines(rows.length)} on all pages, ${columns.length} columns`,
            'Device list, as viewed', rows, columns, filterNote),
          scope('all', 'Everything', `${machines(devices.length)} including spare and retired, all ${ALL_COLUMNS.length} columns`,
            'Device list, everything', devices, ALL_COLUMNS, 'every machine, every column'),
        ]}
        footnote={loadPrinters && 'Excel asks whether to add the printers. A CSV holds machines only.'}
      />
      {asking && <IncludePrintersDialog printers={asking.printers} error={asking.error} onAnswer={asking.answer} />}
    </>
  );
}
