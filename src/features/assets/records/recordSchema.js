import { formatMYT } from '../../../utils/malaysiaTime.js';
import { TYPES, SOURCES, itemLine, parseItems, serialLines } from './recordModel.js';

/** The copy of the Power App's records, on the IT helpdesk site. */
export const RECORDS_LIST_NAME = 'IT In Out Records';
/** Marks a record IT added here itself, which the Power App has never heard of. */
export const ADDED_PREFIX = 'added:';

const text = (StaticName, Title) => ({ StaticName, Title, kind: 'text' });
const note = (StaticName, Title) => ({ StaticName, Title, kind: 'note' });
const bool = (StaticName, Title) => ({ StaticName, Title, kind: 'boolean' });

export const RECORD_COLUMNS = [
  text('SourceId', 'Power App ID'),
  text('SourceVersion', 'Power App version'),
  { StaticName: 'RecordType', Title: 'Type', kind: 'choice', choices: TYPES },
  // Text, 2026-12-07: a day with no time, so no time zone can move it.
  text('RecordDay', 'Date'),
  text('EmployeeName', 'Employee Name'),
  text('EmployeeNo', 'Employee No'),
  text('Position', 'Position'),
  text('Entity', 'Entity'),
  note('RecordItems', 'Items'),
  note('SerialNumbers', 'Serial Numbers'),
  note('Remarks', 'Remarks'),
  bool('Signed', 'Signed'),
  text('SignatureUrl', 'Signature URL'),
  text('ItSignatureUrl', 'IT Signature URL'),
  bool('SignaturePending', 'Signature still to copy'),
  bool('NotInPowerApp', 'No longer in Power App'),
  text('AddedBy', 'Added by'),
];

export const RECORDS_LIST = {
  title: RECORDS_LIST_NAME,
  description: 'IN / OUT / Request records copied from the IT Inventory Power App',
  columns: RECORD_COLUMNS,
};

/** Who added it and when, from SharePoint's own stamp. The record's date is the day the person left. */
function addedNote(item) {
  const at = Date.parse(item.Created ?? '');
  return `Added by ${item.AddedBy || 'IT'}${Number.isFinite(at) ? ` on ${formatMYT(at, 'date')}` : ''}`;
}

export const RECORD_VIEWS = [{
  list: RECORDS_LIST_NAME,
  isDefault: true,
  title: 'All Items',
  fields: [
    'LinkTitle', 'RecordType', 'RecordDay', 'EmployeeNo', 'Position', 'Entity', 'RecordItems',
    'SerialNumbers', 'Remarks', 'Signed', 'NotInPowerApp', 'AddedBy',
  ],
  query: '<OrderBy><FieldRef Name="RecordDay" Ascending="FALSE" /></OrderBy>',
}];

/** SharePoint refuses a longer line of text, and would lose the whole record over it. */
const short = (value) => String(value ?? '').slice(0, 255);

/** A whole record. Writes every column, so it is only for a record just read from the Power App. */
export function toListItem(record, { signatureUrl = '', itSignatureUrl = '', signaturePending = false } = {}) {
  return {
    Title: short(record.name),
    SourceId: record.sourceId,
    SourceVersion: record.version,
    RecordType: record.type,
    RecordDay: record.day,
    EmployeeName: short(record.name),
    EmployeeNo: short(record.employeeNo),
    Position: short(record.position),
    Entity: short(record.entity),
    RecordItems: record.items.map(itemLine).join('\n'),
    SerialNumbers: record.serials.join('\n'),
    Remarks: record.remarks,
    Signed: record.signed,
    SignatureUrl: signatureUrl,
    ItSignatureUrl: itSignatureUrl,
    SignaturePending: signaturePending,
    NotInPowerApp: false,
  };
}

export function fromListItem(item) {
  const added = String(item.SourceId ?? '').startsWith(ADDED_PREFIX);
  return {
    key: `app:${item.SourceId}`,
    id: item.Id ?? item.ID,
    source: added ? SOURCES.IT : SOURCES.APP,
    added,
    sourceId: item.SourceId ?? '',
    version: item.SourceVersion ?? '',
    type: TYPES.includes(item.RecordType) ? item.RecordType : 'Request',
    day: item.RecordDay ?? '',
    at: 0,
    name: item.EmployeeName || item.Title || 'No name',
    employeeNo: item.EmployeeNo ?? '',
    position: item.Position ?? '',
    entity: item.Entity ?? '',
    department: '',
    items: parseItems(item.RecordItems),
    serials: serialLines(item.SerialNumbers),
    remarks: item.Remarks ?? '',
    signed: item.Signed === true,
    signatureUrl: item.SignatureUrl ?? '',
    itSignatureUrl: item.ItSignatureUrl ?? '',
    signaturePending: item.SignaturePending === true,
    gone: item.NotInPowerApp === true,
    edited: added ? addedNote(item) : '',
  };
}
