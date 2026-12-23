/** A row as the Power App's table answers it. Shared by the tests; invented people only. */
const LABEL = '@OData.Community.Display.V1.FormattedValue';

export function appRow({ id = 'a1', version = 1, type = 'IN', entity = 'PMW', ...fields } = {}) {
  const row = {
    cr336_itassetinoutid: id,
    versionnumber: version,
    [`cr336_type${LABEL}`]: type,
    [`cr336_entity${LABEL}`]: entity,
    cr336_name: 'Sample Person',
    cr336_employeeno: 'PMW101',
    cr336_datesubmitted: '2026-12-07T09:00:00Z',
  };
  for (const [key, value] of Object.entries(fields)) row[`cr336_${key}`] = value;
  return row;
}
