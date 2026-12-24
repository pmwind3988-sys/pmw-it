import { describe, it, expect, vi } from 'vitest';
import { createFakeGraph } from './fakeGraph.js';
import { createLinkApi } from './checklistLinkApi.js';
import { createOpenChecklistApi } from './openChecklistApi.js';
import { fromLinkItem } from '../src/features/forms/links/linkSchema.js';
import { filterLinks, linkSteps } from '../src/features/forms/links/linkFilter.js';

const CODE = 'Ab3dE5gH9k';
const options = {
  entities: [{ value: 'PMW', label: 'PMW Industries' }],
  departments: { PMW: [{ value: 'ENG', label: 'Engineering' }] },
};
const values = {
  formMode: 'In', employeeName: 'Amir Hakim', employeeNo: 'E-1', position: 'Engineer', entity: 'PMW',
  department: 'ENG', formDate: '2026-12-24', checkedItems: ['Laptop'], acknowledged: true,
  signature: 'data:image/png;base64,iVBORw0KGgo=',
};

const setup = ({ setting = { options }, fail } = {}) => {
  const graph = createFakeGraph({ settings: { openChecklist: setting }, fail });
  const log = { error: vi.fn(), warn: vi.fn() };
  const api = createLinkApi({ graph, log });
  return { graph, api, open: createOpenChecklistApi({ graph, api }) };
};
const rowOf = async (graph) => {
  const row = await graph.findLink(CODE);
  return fromLinkItem({ ...row.fields, id: row.id });
};

describe('the open checklist', () => {
  it('opens with the choices IT saved, and with none saved yet', async () => {
    expect((await setup().open.open()).body).toEqual({ state: 'open', options });
    expect((await setup({ setting: 'nonsense' }).open.open()).body).toEqual({ state: 'open', options: null });
  });

  it('records a signed checklist, marked as the public form', async () => {
    const { graph, api, open } = setup();
    const { status, body } = await open.submit({ code: CODE, values });
    expect(status).toBe(200);
    expect(body).toMatchObject({ state: 'signed', code: CODE });
    expect(graph.checklists).toHaveLength(1);

    const link = await rowOf(graph);
    expect(link).toMatchObject({ status: 'Signed', employeeName: 'Amir Hakim', createdByName: 'Public form' });
    expect(filterLinks([link], { source: 'public' })).toHaveLength(1);
    expect(filterLinks([link], { source: 'share' })).toHaveLength(0);
    expect(linkSteps(link).map((step) => step.label)).toEqual(['Signed']);
    // Their own copy, at the same link a shared checklist would have.
    expect((await api.get(CODE)).body.state).toBe('signed');
  });

  it('is one checklist however often the same form is sent', async () => {
    const { graph, open } = setup();
    await open.submit({ code: CODE, values });
    expect((await open.submit({ code: CODE, values })).status).toBe(409);
    expect(graph.checklists).toHaveLength(1);
  });

  it('can be sent again after a failed save, without a second row', async () => {
    const fail = { createChecklist: true };
    const { graph, open } = setup({ fail });
    expect((await open.submit({ code: CODE, values })).status).toBe(502);
    fail.createChecklist = false;
    expect((await open.submit({ code: CODE, values })).status).toBe(200);
    expect(graph.rows.size).toBe(1);
    expect(graph.checklists).toHaveLength(1);
  });

  it('leaves nothing behind when answers are missing or the code is not one', async () => {
    const { graph, open } = setup();
    expect((await open.submit({ code: CODE, values: { ...values, signature: null } })).status).toBe(422);
    expect((await open.submit({ code: CODE, values: { ...values, department: 'Made up' } })).body.errors)
      .toHaveProperty('department');
    expect((await open.submit({ code: CODE, values: { ...values, formMode: 'Other' } })).status).toBe(422);
    expect((await open.submit({ code: "x' or 1", values })).status).toBe(400);
    expect((await open.submit(null)).status).toBe(400);
    expect(graph.rows.size).toBe(0);
  });

  it('takes nothing while paused', async () => {
    const { graph, open } = setup({ setting: { options, paused: true } });
    expect((await open.open()).body.state).toBe('paused');
    expect((await open.submit({ code: CODE, values })).status).toBe(403);
    expect(graph.rows.size).toBe(0);
  });

  it('refuses a flood', async () => {
    const { open } = setup();
    const statuses = [];
    for (let i = 0; i < 21; i += 1) {
      statuses.push((await open.submit({ code: `Code${String(i).padStart(6, '0')}`, values })).status);
    }
    expect(statuses.slice(0, 20).every((status) => status === 200)).toBe(true);
    expect(statuses[20]).toBe(429);
  });
});
