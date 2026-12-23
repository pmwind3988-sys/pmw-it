import { dayText, itemTexts } from '../recordModel';
import TypeBadge from './TypeBadge';

const Lines = ({ values }) => values.map((value, i) => <div key={`${i}:${value}`}>{value}</div>);

export default function RecordTable({ rows, openKey, onOpen }) {
  return (
    <div className="ior-tablewrap">
      <table className="ior-table">
        <thead>
          <tr>
            <th scope="col">Type</th>
            <th scope="col">Date</th>
            <th scope="col">Person</th>
            <th scope="col">Entity</th>
            <th scope="col">Items</th>
            <th scope="col">Serial numbers</th>
            <th scope="col">Source</th>
          </tr>
        </thead>
        <tbody>
          {rows.map((record) => (
            <tr
              key={record.key}
              className={`ior-row-${record.type.toLowerCase()}${record.key === openKey ? ' ior-row-open' : ''}`}
            >
              <td className="ior-c-type"><TypeBadge type={record.type} /></td>
              <td className="ior-c-date">{dayText(record.day)}</td>
              <td className="ior-c-person">
                <button
                  type="button"
                  className="ior-name"
                  data-record={record.key}
                  aria-expanded={record.key === openKey}
                  onClick={() => onOpen(record.key)}
                >
                  {record.name}
                </button>
                <div className="ior-sub">{[record.employeeNo, record.position].filter(Boolean).join(', ')}</div>
              </td>
              <td className="ior-c-entity">{record.entity}</td>
              <td className="ior-c-items"><Lines values={itemTexts(record)} /></td>
              <td className={`ior-c-serial${record.serials.length ? ' ior-mono' : ' ior-none'}`}>
                {record.serials.length ? <Lines values={record.serials} /> : 'None'}
              </td>
              <td className="ior-c-source">
                {record.source}
                <div className="ior-sub">{record.signed ? 'Signed' : 'Not signed'}</div>
                {record.gone && <div className="ior-sub">No longer in Power App</div>}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
