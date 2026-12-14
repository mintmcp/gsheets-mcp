import { describe, it, expect, afterEach, vi } from 'vitest';
import { z } from 'zod';
import { filterTools } from '../tools/filters.js';
import { requestContext } from '../auth.js';

/**
 * Drives the filter handlers against a stubbed Sheets API and asserts the
 * batchUpdate request each one sends.
 */

function jsonResponse(body: unknown) {
  return new Response(JSON.stringify(body), {
    status: 200,
    headers: { 'content-type': 'application/json' },
  });
}

const VIEWS = [
  {
    filterViewId: 77, title: 'Open', range: { sheetId: 11, startRowIndex: 0, endRowIndex: 50, endColumnIndex: 4 },
    filterSpecs: [{ columnIndex: 2 }], sortSpecs: [{ dimensionIndex: 0 }],
  },
  { filterViewId: 78, title: 'Whole tab', range: { sheetId: 11 } },
  { filterViewId: 79, title: 'Pricing', namedRangeId: 'nr1' },
  { filterViewId: 80, title: 'Orders view', tableId: 't1' },
  { filterViewId: 82, title: 'Orphan', tableId: 'gone' },
  { filterViewId: 81, title: 'From B2', range: { sheetId: 11, startRowIndex: 1, startColumnIndex: 1 } },
];

/** `rejectWith` makes every write fail as Google does, with a 400 carrying that message. */
function stubSheets(replies: unknown[] = [{}], rejectWith?: string) {
  const writes: any[] = [];
  vi.stubGlobal('fetch', async (input: any, init?: any) => {
    const url = decodeURIComponent(typeof input === 'string' ? input : String(input?.url ?? input));
    if (init?.method === 'POST') {
      writes.push(JSON.parse(init.body));
      if (rejectWith) {
        return new Response(JSON.stringify({ error: { code: 400, message: rejectWith, status: 'INVALID_ARGUMENT' } }), { status: 400 });
      }
      return jsonResponse({ replies });
    }
    // one spreadsheet state for every read, trimmed as Google trims it to the
    // basicFilter fields asked for: a filter with none of them is left out
    if (!url.includes('fields=sheets')) throw new Error(`unexpected request ${url}`);
    const asked = /basicFilter\(([^)]*)\)/.exec(url)?.[1].split(',') ?? [];
    const trim = (sheet: any) => {
      const kept = Object.fromEntries(Object.entries(sheet.basicFilter ?? {}).filter(([k]) => asked.includes(k)));
      const { basicFilter, ...rest } = sheet;
      return Object.keys(kept).length ? { ...rest, basicFilter: kept } : rest;
    };
    return jsonResponse({
      sheets: [
        {
          properties: { sheetId: 11, title: 'Data', index: 0, gridProperties: { rowCount: 100, columnCount: 6 } },
          basicFilter: { range: { sheetId: 11 } },
          filterViews: VIEWS,
          tables: [{ tableId: 't1', name: 'Orders', range: { sheetId: 11, startRowIndex: 4, endRowIndex: 30, startColumnIndex: 0, endColumnIndex: 2 } }],
        },
        { properties: { sheetId: 22, title: 'Other', index: 1, gridProperties: { rowCount: 100, columnCount: 6 } } },
        { properties: { sheetId: 33, title: 'Chart1', index: 2, sheetType: 'OBJECT' } },
        { properties: { sheetId: 44, title: 'Warehouse', index: 3, sheetType: 'DATA_SOURCE', gridProperties: { rowCount: 500, columnCount: 4 } } },
        {
          properties: { sheetId: 55, title: 'Ledger', index: 4, gridProperties: { rowCount: 100, columnCount: 6 } },
          basicFilter: { tableId: 't9' },
        },
      ].map(trim),
      namedRanges: [{ namedRangeId: 'nr1', range: { sheetId: 11, startRowIndex: 0, endRowIndex: 20, startColumnIndex: 1, endColumnIndex: 3 } }],
    });
  });
  return writes;
}

const call = (tool: string, args: Record<string, unknown>) =>
  requestContext.run({ accessToken: 'test-token' }, () =>
    (filterTools as any)[tool].handler(args),
  );

const payload = (res: any) => res.structuredContent ?? JSON.parse(res.content[0].text);
const error = (res: any) => JSON.parse(res.content[0].text).error as string;

afterEach(() => vi.unstubAllGlobals());

describe('basic filter', () => {
  it('sets a filter that hides values and tests a condition', async () => {
    const writes = stubSheets();
    const out = payload(await call('set_basic_filter', {
      spreadsheet_id: 's', sheet_name: 'Data', range: 'A1:D50',
      criteria: [
        { column: 'C', hidden_values: ['Closed'] },
        { column: 'D', condition: { type: 'NUMBER_GREATER', values: ['10'] } },
      ],
    }));
    expect(writes[0].requests).toEqual([{
      setBasicFilter: {
        filter: {
          range: { sheetId: 11, startRowIndex: 0, endRowIndex: 50, startColumnIndex: 0, endColumnIndex: 4 },
          filterSpecs: [
            { columnIndex: 2, filterCriteria: { hiddenValues: ['Closed'] } },
            { columnIndex: 3, filterCriteria: { condition: { type: 'NUMBER_GREATER', values: [{ userEnteredValue: '10' }] } } },
          ],
        },
      },
    }]);
    expect(out.message).toBe('Basic filter set on A1:D50 of "Data"');
  });

  it('takes no sort, so it never reorders rows', async () => {
    expect(filterTools.set_basic_filter.schema).not.toHaveProperty('sort_by');
    const writes = stubSheets();
    await call('set_basic_filter', {
      spreadsheet_id: 's', sheet_name: 'Data', range: 'A1:D50', sort_by: [{ column: 'B' }],
    });
    expect(writes[0].requests[0].setBasicFilter.filter).not.toHaveProperty('sortSpecs');
  });

  it('covers the whole tab when no range is given', async () => {
    const writes = stubSheets();
    await call('set_basic_filter', { spreadsheet_id: 's', sheet_name: 'Data' });
    expect(writes[0].requests).toEqual([{ setBasicFilter: { filter: { range: { sheetId: 11 } } } }]);
  });

  it('refuses a criteria column outside the range', async () => {
    const writes = stubSheets();
    const res = await call('set_basic_filter', {
      spreadsheet_id: 's', sheet_name: 'Data', range: 'A1:B5', criteria: [{ column: 'F', hidden_values: ['x'] }],
    });
    expect(res.isError).toBe(true);
    expect(error(res)).toMatch(/column F is outside/);
    expect(writes).toHaveLength(0);
  });

  it('refuses a validation-only condition type and a non-letter column at the schema', () => {
    const schema = z.object(filterTools.set_basic_filter.schema);
    for (const type of ['BOOLEAN', 'ONE_OF_LIST', 'DATE_BETWEEN', 'TEXT_IS_EMAIL', 'FILTER_EXPRESSION']) {
      expect(schema.safeParse({
        spreadsheet_id: 's', sheet_name: 'Data', criteria: [{ column: 'A', condition: { type } }],
      }).success).toBe(false);
    }
    expect(schema.safeParse({
      spreadsheet_id: 's', sheet_name: 'Data', criteria: [{ column: 'A1', hidden_values: ['x'] }],
    }).success).toBe(false);
  });

  it('refuses at the schema a criterion with nothing to filter on, a repeated column, and a wrong value count', () => {
    const schema = z.object(filterTools.set_basic_filter.schema);
    const parse = (criteria: unknown) => schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', criteria }).success;
    expect(parse([{ column: 'A' }])).toBe(false);
    expect(parse([{ column: 'a', hidden_values: ['x'] }, { column: 'A', hidden_values: ['y'] }])).toBe(false);
    expect(parse([{ column: 'A', condition: { type: 'NUMBER_BETWEEN', values: ['1'] } }])).toBe(false);
    expect(parse([{ column: 'A', condition: { type: 'NUMBER_GREATER' } }])).toBe(false);
    expect(parse([{ column: 'A', condition: { type: 'BLANK', values: ['x'] } }])).toBe(false);
    expect(parse([{ column: 'A', condition: { type: 'NUMBER_BETWEEN', values: ['1', '9'] } }])).toBe(true);
    expect(parse([{ column: 'A', condition: { type: 'NOT_BLANK' } }])).toBe(true);
    expect(parse([])).toBe(false);
  });

  it.each([
    ...['BLANK', 'NOT_BLANK'].map((type) => [type, 0] as const),
    ...['NUMBER_BETWEEN', 'NUMBER_NOT_BETWEEN'].map((type) => [type, 2] as const),
    ...['NUMBER_GREATER', 'NUMBER_GREATER_THAN_EQ', 'NUMBER_LESS', 'NUMBER_LESS_THAN_EQ', 'NUMBER_EQ', 'NUMBER_NOT_EQ',
      'TEXT_CONTAINS', 'TEXT_NOT_CONTAINS', 'TEXT_EQ', 'TEXT_STARTS_WITH', 'TEXT_ENDS_WITH',
      'DATE_EQ', 'DATE_BEFORE', 'DATE_AFTER', 'CUSTOM_FORMULA'].map((type) => [type, 1] as const),
  ])('accepts %s with exactly %i value(s)', (type, count) => {
    const schema = z.object(filterTools.set_basic_filter.schema);
    const parse = (n: number) => schema.safeParse({
      spreadsheet_id: 's', sheet_name: 'Data',
      criteria: [{ column: 'A', condition: { type, values: Array.from({ length: n }, (_, i) => (type === 'CUSTOM_FORMULA' ? `=A${i + 2}>0` : String(i))) } }],
    }).success;
    for (const n of [0, 1, 2, 3]) expect(parse(n)).toBe(n === count);
  });

  it('refuses a column past the grid on a whole-tab filter, sending nothing', async () => {
    const writes = stubSheets();
    const res = await call('set_basic_filter', {
      spreadsheet_id: 's', sheet_name: 'Data', criteria: [{ column: 'AA', hidden_values: ['x'] }],
    });
    expect(error(res)).toBe('criteria column AA is outside "Data" (columns A to F)');
    expect(writes).toHaveLength(0);
  });

  it('refuses at the schema empty hidden_values, an empty value, and a custom formula without "="', () => {
    const schema = z.object(filterTools.set_basic_filter.schema);
    const ok = (criteria: unknown) => schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', criteria }).success;
    expect(ok([{ column: 'A', hidden_values: [] }])).toBe(false);
    expect(ok([{ column: 'A', condition: { type: 'TEXT_EQ', values: [''] } }])).toBe(false);
    expect(ok([{ column: 'A', condition: { type: 'CUSTOM_FORMULA', values: ['LEN(A2)>0'] } }])).toBe(false);
    expect(ok([{ column: 'A', condition: { type: 'CUSTOM_FORMULA', values: [' =LEN(A2)>0'] } }])).toBe(false);
    expect(ok([{ column: 'A', condition: { type: 'CUSTOM_FORMULA', values: ['=LEN(A2)>0'] } }])).toBe(true);
  });

  it('refuses a chart sheet before writing', async () => {
    const writes = stubSheets();
    for (const [tool, args] of [
      ['set_basic_filter', { sheet_name: 'Chart1' }],
      ['add_filter_view', { sheet_name: 'Chart1', title: 'V' }],
      ['clear_basic_filter', { sheet_name: 'Chart1' }],
    ] as const) {
      expect(error(await call(tool, { spreadsheet_id: 's', ...args }))).toBe('"Chart1" is a chart sheet and has no cells');
    }
    expect(writes).toHaveLength(0);
  });

  it.each([
    ['NUMBER_GREATER', 'abc', 'Google could not read "abc" as a number for NUMBER_GREATER'],
    ['DATE_AFTER', '15/03/2024', 'Google could not read "15/03/2024" as a date in the spreadsheet\'s locale, e.g. 2024-03-15 for DATE_AFTER'],
    ['CUSTOM_FORMULA', '=A2>', 'Google could not read "=A2>" as a formula that parses for CUSTOM_FORMULA'],
  ])('restates Google\'s rejection of a %s value', async (type, value, message) => {
    // Google's own text, captured live
    stubSheets([], `Invalid requests[0].setBasicFilter: Invalid ConditionValue.userEnteredValue: ${value} for ConditionType: ${type}`);
    const res = await call('set_basic_filter', {
      spreadsheet_id: 's', sheet_name: 'Data', criteria: [{ column: 'A', condition: { type, values: [value] } }],
    });
    expect(error(res)).toBe(message);
  });

  it('refuses a connected data source sheet before writing', async () => {
    const writes = stubSheets();
    const res = await call('set_basic_filter', { spreadsheet_id: 's', sheet_name: 'Warehouse' });
    expect(error(res)).toBe('"Warehouse" is a connected data source sheet; its cells come from the data source and cannot be edited here');
    expect(writes).toHaveLength(0);
  });

  it('refuses a view title with nothing visible in it', () => {
    const schema = z.object(filterTools.add_filter_view.schema);
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', title: '   ' }).success).toBe(false);
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', title: ' Q1 ' }).success).toBe(true);
  });

  it('checks a named-range view\'s columns against the named range, not the whole tab', async () => {
    const writes = stubSheets();
    const outside = await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 79, criteria: [{ column: 'E', condition: { type: 'NOT_BLANK' } }],
    });
    expect(error(outside)).toMatch(/column E is outside B1:C20 of "Data"/);
    expect(writes).toHaveLength(0);
    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 79, criteria: [{ column: 'C', condition: { type: 'NOT_BLANK' } }] });
    expect(writes[0].requests[0].updateFilterView.fields).toBe('filterSpecs');
  });

  it('bounds a table-backed view by its table, and clears the table when moving it onto a range', async () => {
    const writes = stubSheets();
    const outside = await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 80, sort_by: [{ column: 'C' }],
    });
    expect(error(outside)).toMatch(/column C is outside A5:B30 of "Data"/);
    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 80, range: 'A1:D9' });
    expect(writes).toHaveLength(1);
    expect(writes[0].requests[0].updateFilterView.fields).toBe('range,tableId');
  });

  it('restates a taken view title, and passes other Google errors through', async () => {
    stubSheets([], 'Invalid requests[0].addFilterView: This view name already exists. Please try another.');
    const taken = await call('add_filter_view', { spreadsheet_id: 's', sheet_name: 'Data', title: 'open' });
    expect(error(taken)).toBe('"Data" already has a filter view titled "open" (titles are compared ignoring case)');
    stubSheets([], 'Invalid requests[0].addFilterView: something else');
    const other = await call('add_filter_view', { spreadsheet_id: 's', sheet_name: 'Data', title: 'x' });
    expect(error(other)).toBe('Invalid requests[0].addFilterView: something else');
  });

  it('clears the filter', async () => {
    const writes = stubSheets();
    await call('clear_basic_filter', { spreadsheet_id: 's', sheet_name: 'Data' });
    expect(writes[0].requests).toEqual([{ clearBasicFilter: { sheetId: 11 } }]);
  });

  it('clears a table\'s filter, which has a tableId and no range', async () => {
    const writes = stubSheets();
    await call('clear_basic_filter', { spreadsheet_id: 's', sheet_name: 'Ledger' });
    expect(writes[0].requests).toEqual([{ clearBasicFilter: { sheetId: 55 } }]);
  });

  it('says so, and writes nothing, when the tab has no filter to clear', async () => {
    const writes = stubSheets();
    const out = payload(await call('clear_basic_filter', { spreadsheet_id: 's', sheet_name: 'Other' }));
    expect(out.message).toBe('"Other" has no basic filter; nothing to clear');
    expect(writes).toHaveLength(0);
  });
});

describe('add_filter_view and delete_filter_view', () => {
  it('adds a view and reports its id', async () => {
    const writes = stubSheets([{ addFilterView: { filter: { filterViewId: 80, title: 'Open' } } }]);
    const out = payload(await call('add_filter_view', {
      spreadsheet_id: 's', sheet_name: 'Data', title: 'Open', range: 'A1:D50',
      sort_by: [{ column: 'B', descending: true }],
      criteria: [{ column: 'C', hidden_values: ['Closed'] }],
    }));
    expect(writes[0].requests).toEqual([{
      addFilterView: {
        filter: {
          title: 'Open',
          range: { sheetId: 11, startRowIndex: 0, endRowIndex: 50, startColumnIndex: 0, endColumnIndex: 4 },
          sortSpecs: [{ dimensionIndex: 1, sortOrder: 'DESCENDING' }],
          filterSpecs: [{ columnIndex: 2, filterCriteria: { hiddenValues: ['Closed'] } }],
        },
      },
    }]);
    expect(out).toMatchObject({ filterViewId: 80, title: 'Open' });
  });

  it('deletes a view by id, naming it', async () => {
    const writes = stubSheets();
    const out = payload(await call('delete_filter_view', { spreadsheet_id: 's', filter_view_id: 77 }));
    expect(writes[0].requests).toEqual([{ deleteFilterView: { filterId: 77 } }]);
    expect(out.message).toBe('Filter view "Open" deleted from "Data"');
  });

  it('refuses to delete a view that does not exist, sending nothing', async () => {
    const writes = stubSheets();
    const res = await call('delete_filter_view', { spreadsheet_id: 's', filter_view_id: 5 });
    expect(error(res)).toBe('Filter view 5 not found');
    expect(writes).toHaveLength(0);
  });
});

describe('update_filter_view', () => {
  it('still repairs, renames and deletes a view whose table is missing, but will not guess its bounds', async () => {
    const writes = stubSheets();
    const refused = await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 82, criteria: [{ column: 'F', hidden_values: ['x'] }] });
    expect(refused.isError).toBe(true);
    expect(refused.content[0].text).toContain('could not be found; pass range along with criteria or sort_by');
    expect(writes).toHaveLength(0);

    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 82, title: 'Kept' });
    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 82, range: 'A1:B9', criteria: [{ column: 'A', hidden_values: ['x'] }] });
    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 82, criteria: [], sort_by: [] });
    await call('delete_filter_view', { spreadsheet_id: 's', filter_view_id: 82 });
    expect(writes.map((w) => w.requests[0].updateFilterView?.fields ?? 'delete'))
      .toEqual(['title', 'range,filterSpecs,tableId', 'filterSpecs,sortSpecs', 'delete']);
  });

  it('reports a bad criteria column before a bad sort column, as add_filter_view does', async () => {
    stubSheets();
    const bad = { spreadsheet_id: 's', range: 'A1:B9', criteria: [{ column: 'ZZ', hidden_values: ['x'] }], sort_by: [{ column: 'ZY' }] };
    const results = [
      await call('add_filter_view', { ...bad, sheet_name: 'Data', title: 'New' }),
      await call('update_filter_view', { ...bad, filter_view_id: 77 }),
    ];
    for (const res of results) expect(res.content[0].text).toContain('criteria column ZZ is outside A1:B9');
  });

  it('refuses a sheet prefix on the range without pointing at a sheet argument it lacks', async () => {
    stubSheets();
    const res = await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77, range: 'Other!A1:B2' });
    expect(error(res)).toMatch(/do not include a sheet prefix\.$/);
  });

  it('refuses a move that would leave the view\'s kept criteria or sort keys outside the new range', async () => {
    const writes = stubSheets();
    const res = await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77, range: 'B1:B9' });
    expect(error(res)).toBe(
      'Filter view "Open" filters on column C and sorts on column A, outside B1:B9 of "Data"; pass criteria and sort_by for the new range, or [] to drop them',
    );
    const onlySort = await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77, range: 'B1:C9', criteria: [] });
    expect(error(onlySort)).toMatch(/^Filter view "Open" sorts on column A, outside B1:C9/);
    expect(writes).toHaveLength(0);
    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77, range: 'A1:C9' });
    expect(writes).toHaveLength(1);
  });

  it('renames a view, masking only the title', async () => {
    const writes = stubSheets();
    const out = payload(await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77, title: 'Still open' }));
    expect(writes[0].requests).toEqual([{
      updateFilterView: { filter: { filterViewId: 77, title: 'Still open' }, fields: 'title' },
    }]);
    expect(out).toEqual({
      id: 's', filterViewId: 77, title: 'Still open',
      message: 'Filter view "Still open" on "Data" updated (title)',
    });
  });

  it('moves a view within its tab and replaces criteria and sort against the new range', async () => {
    const writes = stubSheets();
    await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 77, range: 'A1:F20',
      criteria: [{ column: 'F', condition: { type: 'NOT_BLANK' } }],
      sort_by: [{ column: 'E' }],
    });
    expect(writes[0].requests).toEqual([{
      updateFilterView: {
        filter: {
          filterViewId: 77,
          range: { sheetId: 11, startRowIndex: 0, endRowIndex: 20, startColumnIndex: 0, endColumnIndex: 6 },
          filterSpecs: [{ columnIndex: 5, filterCriteria: { condition: { type: 'NOT_BLANK' } } }],
          sortSpecs: [{ dimensionIndex: 4, sortOrder: 'ASCENDING' }],
        },
        fields: 'range,filterSpecs,sortSpecs',
      },
    }]);
  });

  it('checks criteria columns against the view\'s current range when no range is passed', async () => {
    const writes = stubSheets();
    const res = await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 77, criteria: [{ column: 'E', hidden_values: ['x'] }],
    });
    expect(res.isError).toBe(true);
    expect(error(res)).toMatch(/column E is outside A1:D50 of "Data"/);
    expect(writes).toHaveLength(0);
  });

  it('keeps the start column of a view open to the tab edge, and names its range from the grid size', async () => {
    const writes = stubSheets();
    const res = await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 81, criteria: [{ column: 'A', hidden_values: ['x'] }],
    });
    expect(res.isError).toBe(true);
    expect(error(res)).toMatch(/column A is outside B2:F100 of "Data"/);
    expect(writes).toHaveLength(0);
    await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 81, criteria: [{ column: 'F', hidden_values: ['x'] }] });
    expect(writes[0].requests[0].updateFilterView.filter.filterSpecs[0].columnIndex).toBe(5);
  });

  it('accepts any column of the grid on a view over the whole tab, and refuses one past it', async () => {
    const writes = stubSheets();
    await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 78, criteria: [{ column: 'F', hidden_values: ['x'] }],
    });
    expect(writes[0].requests[0].updateFilterView.filter.filterSpecs[0].columnIndex).toBe(5);
    const res = await call('update_filter_view', {
      spreadsheet_id: 's', filter_view_id: 78, sort_by: [{ column: 'G' }],
    });
    expect(error(res)).toMatch(/sort_by column G is outside "Data"/);
    expect(writes).toHaveLength(1);
  });

  it('clears the named range when moving a view onto a plain range', async () => {
    const writes = stubSheets();
    const out = payload(await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 79, range: 'B2:C9' }));
    expect(writes[0].requests[0].updateFilterView.fields).toBe('range,namedRangeId');
    expect(out.message).toBe('Filter view "Pricing" on "Data" updated (range)');
  });

  it('removes all criteria and sorting with empty arrays, keeping the view', async () => {
    const writes = stubSheets();
    const out = payload(await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77, criteria: [], sort_by: [] }));
    expect(writes[0].requests).toEqual([{
      updateFilterView: { filter: { filterViewId: 77, filterSpecs: [], sortSpecs: [] }, fields: 'filterSpecs,sortSpecs' },
    }]);
    expect(out.filterViewId).toBe(77);
    expect(z.object(filterTools.update_filter_view.schema).safeParse({ spreadsheet_id: 's', filter_view_id: 77, criteria: [] }).success).toBe(true);
  });

  it('names an unknown view without sending anything', async () => {
    const writes = stubSheets();
    const res = await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 5, title: 'X' });
    expect(res.isError).toBe(true);
    expect(error(res)).toBe('Filter view 5 not found');
    expect(writes).toHaveLength(0);
  });

  it('refuses a call that changes nothing', async () => {
    const writes = stubSheets();
    const res = await call('update_filter_view', { spreadsheet_id: 's', filter_view_id: 77 });
    expect(res.isError).toBe(true);
    expect(error(res)).toMatch(/at least one of/);
    expect(writes).toHaveLength(0);
  });
});
