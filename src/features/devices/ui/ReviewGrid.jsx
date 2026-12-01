import { Fragment } from 'react';
import { formatMYT } from '../../../utils/malaysiaTime';
import { issuesFor } from '../reviewIssues';
import ReplacementPrompt from './ReplacementPrompt';
import ImportTarget from './ImportTarget';
import { SCAN_BADGES, scanKindOf } from '../fleetFacts.js';

/**
 * `editable: true` marks a column whose value was DERIVED rather than read
 * verbatim out of the file. Those are the only ones worth correcting by hand —
 * editing a parsed value would put the register out of step with the report
 * that produced it.
 */
const COLUMNS = [
  { key: 'computerName', label: 'Computer' },
  { key: 'scanVersion', label: 'Scan' },
  { key: 'owner', label: 'Owner', editable: true },
  { key: 'location', label: 'Location', editable: true },
  { key: 'department', label: 'Department', editable: true },
  { key: 'deviceType', label: 'Type', editable: true, options: ['Laptop', 'Desktop', 'Unknown'] },
  { key: 'computerModel', label: 'Model' },
  { key: 'cpuModel', label: 'CPU' },
  { key: 'installedRamGB', label: 'RAM (GB)' },
  { key: 'storageTotalGB', label: 'Storage (GB)' },
  { key: 'storageType', label: 'Disks' },
  { key: 'windowsVersion', label: 'Windows' },
  { key: 'antivirusStatus', label: 'Antivirus' },
  { key: 'riskLevel', label: 'Risk' },
];

/**
 * Row order is fixed by the caller at import time, never recomputed here.
 * Sorting on every render would move a row out from under the cursor the
 * moment an edit cleared its last issue -- which is exactly when someone is
 * typing into it.
 */
export default function ReviewGrid({
  devices, excluded, onChange, onToggleRow, prompts = [], answers = {}, onAnswer, notices = new Map(),
  scanLine = null, matches = new Map(), machines = [], onTarget,
}) {
  const rows = devices;

  return (
    <div className="rg-wrap">
      {scanLine && <p className="rg-scan-line">{scanLine}</p>}
      <div className="rg-scroll">
        <table className="rg">
          <thead>
            <tr>
              <th className="rg-check"><span className="sr-only">Include</span></th>
              {COLUMNS.map((column) => (
                <Fragment key={column.key}>
                  <th>{column.label}</th>
                  {column.key === 'computerName' && onTarget && <th>Saves as</th>}
                </Fragment>
              ))}
              <th>Scanned</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((device) => {
              const issues = issuesFor(device);
              const id = device.sourceFileName;
              const isExcluded = excluded.has(id);

              const className = [
                issues.length ? 'rg-flagged' : '',
                isExcluded ? 'rg-excluded' : '',
              ].filter(Boolean).join(' ');

              return (
                <Fragment key={id}>
                  <tr className={className || undefined}>
                    <td className="rg-check">
                      <input
                        type="checkbox"
                        checked={!isExcluded}
                        onChange={() => onToggleRow(id)}
                        aria-label={`Include ${device.computerName}`}
                      />
                    </td>

                    {COLUMNS.map((column) => {
                      const value = device[column.key];

                      if (column.key === 'computerName' && onTarget) {
                        const match = matches.get(id);
                        return (
                          <Fragment key={column.key}>
                            <td>{value ?? '—'}</td>
                            <td className="rg-editable">
                              {match && (
                                <ImportTarget match={match} machines={machines}
                                  onChoose={(choice) => onTarget(id, choice)} />
                              )}
                            </td>
                          </Fragment>
                        );
                      }

                      if (column.key === 'scanVersion') {
                        const kind = scanKindOf(device.scanVersion);
                        return (
                          <td key={column.key}>
                            <span className={`rg-scan rg-scan-${kind}`} title={`Scan version ${device.scanVersion ?? 'unknown'}`}>
                              {SCAN_BADGES[kind]}
                            </span>
                          </td>
                        );
                      }

                      if (!column.editable) {
                        const riskClass = column.key === 'riskLevel'
                          ? `rg-risk rg-risk-${String(value).toLowerCase()}`
                          : undefined;
                        return <td key={column.key} className={riskClass}>{value ?? '—'}</td>;
                      }

                      return (
                        <td key={column.key} className="rg-editable">
                          {column.options ? (
                            <select
                              value={value ?? 'Unknown'}
                              aria-label={`${column.label} for ${device.computerName}`}
                              onChange={(event) => onChange(id, column.key, event.target.value)}
                            >
                              {column.options.map((option) => (
                                <option key={option} value={option}>{option}</option>
                              ))}
                            </select>
                          ) : (
                            <input
                              type="text"
                              value={value ?? ''}
                              placeholder="—"
                              aria-label={`${column.label} for ${device.computerName}`}
                              onChange={(event) =>
                                onChange(id, column.key, event.target.value || null)}
                            />
                          )}
                        </td>
                      );
                    })}

                    <td title="Malaysia time">
                      {/* A masterlist row was never scanned, and 0 is not a date. */}
                      {device.scannedOn ? formatMYT(device.scannedOn, 'datetime12') : (device.status === 'Spare' ? 'Not scanned · to IT Stash' : 'Not scanned')}
                    </td>
                  </tr>
                  {notices.get(id) && (
                    <tr className="rg-notice-row">
                      <td colSpan={COLUMNS.length + (onTarget ? 3 : 2)}>{notices.get(id)}</td>
                    </tr>
                  )}
                  {!isExcluded && prompts.filter((p) => p.sourceFileName === id).map((prompt) => (
                    <tr key={prompt.key} className="rg-prompt-row">
                      <td colSpan={COLUMNS.length + (onTarget ? 3 : 2)}>
                        <ReplacementPrompt prompt={prompt} answer={answers[prompt.key]} onAnswer={onAnswer} />
                      </td>
                    </tr>
                  ))}
                </Fragment>
              );
            })}
          </tbody>
        </table>
      </div>

      <ul className="rg-issues">
        {rows.flatMap((device) =>
          issuesFor(device).map((issue) => (
            <li key={`${device.sourceFileName}-${issue}`}>
              <strong>{device.computerName}</strong> — {issue}
            </li>
          )))}
      </ul>
    </div>
  );
}
