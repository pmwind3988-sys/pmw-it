import { ALL_COLUMNS } from '../columnSets';
import { buildDeviceExport } from '../export/deviceExport';
import { buildPrinterExport } from '../export/printerExport';
import ExportMenu from './ExportMenu';

const machines = (n) => `${n} machine${n === 1 ? '' : 's'}`;

/**
 * Export the List, as Excel or CSV, in one of two scopes: what is in view (the
 * rows the filters keep, on every page, in the order and columns on screen) or
 * everything (every machine, spares and retired included, and every column).
 * Everything as Excel also carries the printers, on a sheet of their own; a CSV
 * is one table, so it holds the machines only.
 */
export default function DeviceExportMenu({ rows, columns, devices, filterNote, loadPrinters }) {
  const scope = (id, label, detail, title, list, cols, note) => ({
    id, label, detail, title, empty: list.length === 0, build: () => buildDeviceExport(list, cols, { title, note }),
  });
  const everything = scope('all', 'Everything',
    `${machines(devices.length)} including spare and retired, all ${ALL_COLUMNS.length} columns. Excel adds a Printers sheet.`,
    'Device list, everything', devices, ALL_COLUMNS, 'every machine, every column');

  const withPrinters = async (format) => {
    const exported = everything.build();
    if (format !== 'xlsx' || !loadPrinters) return exported;
    const printers = await loadPrinters();
    return printers.length ? { ...exported, moreSheets: [buildPrinterExport(printers)] } : exported;
  };

  return (
    <ExportMenu
      disabled={devices.length === 0}
      scopes={[
        scope('view', 'What the list shows now', `${machines(rows.length)} on all pages, ${columns.length} columns`,
          'Device list, as viewed', rows, columns, filterNote),
        { ...everything, build: withPrinters },
      ]}
    />
  );
}
