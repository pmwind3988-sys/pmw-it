import { plural } from '../../../utils/plural';
import { buildPrinterExport } from '../export/printerExport';
import ExportMenu from './ExportMenu';

/** Export the printers, as Excel or CSV: the ones the filters leave, or all of them. */
export default function PrinterExportMenu({ shown, printers, picked, query }) {
  const note = [
    ...Object.values(picked).map((value) => value || 'Not recorded'),
    ...(query.trim() ? [`Search: ${query.trim()}`] : []),
  ].join(', ');
  return (
    <ExportMenu
      disabled={printers.length === 0}
      scopes={[
        {
          id: 'view', label: 'What the list shows now', detail: plural(shown.length, 'printer'), empty: shown.length === 0,
          title: 'Printers, as viewed', build: () => buildPrinterExport(shown, { title: 'Printers, as viewed', note }),
        },
        {
          id: 'all', label: 'All printers', detail: plural(printers.length, 'printer'), empty: false,
          title: 'Printers', build: () => buildPrinterExport(printers),
        },
      ]}
    />
  );
}
