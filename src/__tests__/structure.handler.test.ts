import { describe, it, expect, afterEach, vi } from 'vitest';
import { z } from 'zod';
import { structureTools } from '../tools/structure.js';
import { formatTools } from '../tools/format.js';
import { requestContext } from '../auth.js';

/**
 * Drives the tab and copy-formatting handlers against a stubbed Sheets API
 * and asserts the batchUpdate request each one sends, since the request body
 * is the whole behaviour of these tools.
 */

function jsonResponse(body: unknown) {
  return new Response(JSON.stringify(body), {
    status: 200,
    headers: { 'content-type': 'application/json' },
  });
}

let reads = 0;

function stubSheets(replies: unknown[] = [{}]) {
  const writes: any[] = [];
  reads = 0;
  vi.stubGlobal('fetch', async (input: any, init?: any) => {
    const url = typeof input === 'string' ? input : String(input?.url ?? input);
    if (init?.method !== 'POST') reads += 1;
    if (init?.method === 'POST') {
      writes.push(JSON.parse(init.body));
      return jsonResponse({ replies });
    }
    if (url.includes('fields=sheets(properties(')) {
      return jsonResponse({
        sheets: [
          { properties: { sheetId: 11, title: 'Data', index: 0, gridProperties: { rowCount: 1000, columnCount: 26 } } },
          { properties: { sheetId: 22, title: 'Other', index: 1, gridProperties: { rowCount: 1000, columnCount: 26 } } },
          {
            properties: { sheetId: 33, title: 'Notes', index: 2, gridProperties: { rowCount: 1000, columnCount: 26 } },
            // returned only when asked for, as Google does
            ...(url.includes(',merges)') && { merges: [{ sheetId: 33, startRowIndex: 1, endRowIndex: 3, startColumnIndex: 1, endColumnIndex: 4 }] }),
          },
          { properties: { sheetId: 44, title: 'Archive', index: 3, gridProperties: { rowCount: 1000, columnCount: 26 } } },
          { properties: { sheetId: 55, title: 'Chart1', index: 4, sheetType: 'OBJECT' } },
        ],
      });
    }
    throw new Error(`unexpected request ${url}`);
  });
  return writes;
}

const tools = { ...structureTools, ...formatTools } as any;

const call = (tool: string, args: Record<string, unknown>) =>
  requestContext.run({ accessToken: 'test-token' }, () => tools[tool].handler(args));

const payload = (res: any) => res.structuredContent ?? JSON.parse(res.content[0].text);
const error = (res: any) => JSON.parse(res.content[0].text).error as string;

afterEach(() => vi.unstubAllGlobals());

describe('duplicate_sheet', () => {
  it('copies the tab next to the original and reports the name Google assigned', async () => {
    const writes = stubSheets([{ duplicateSheet: { properties: { sheetId: 55, title: 'Copy of Other' } } }]);
    const out = payload(await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Other' }));
    expect(writes[0].requests).toEqual([{ duplicateSheet: { sourceSheetId: 22, insertSheetIndex: 2 } }]);
    expect(out.sheetTitle).toBe('Copy of Other');
  });

  it('passes a requested name through', async () => {
    const writes = stubSheets([{ duplicateSheet: { properties: { sheetId: 55, title: 'Backup' } } }]);
    await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'Backup' });
    expect(writes[0].requests[0].duplicateSheet).toEqual({ sourceSheetId: 11, insertSheetIndex: 1, newSheetName: 'Backup' });
  });

  it('names an unknown tab without sending anything', async () => {
    const writes = stubSheets();
    const res = await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Nope' });
    expect(res.isError).toBe(true);
    expect(error(res)).toBe('Sheet tab "Nope" not found');
    expect(writes).toHaveLength(0);
  });
});

describe('duplicate_sheet position', () => {
  it('places the copy at a 1-based position', async () => {
    const writes = stubSheets([{ duplicateSheet: { properties: { sheetId: 55, title: 'Copy of Notes' } } }]);
    await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Notes', position: 1 });
    expect(writes[0].requests[0].duplicateSheet).toEqual({ sourceSheetId: 33, insertSheetIndex: 0 });
  });

  it('can append the copy after the last tab', async () => {
    const writes = stubSheets([{ duplicateSheet: { properties: { sheetId: 55, title: 'Copy of Data' } } }]);
    await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Data', position: 6 });
    expect(writes[0].requests[0].duplicateSheet.insertSheetIndex).toBe(5);
  });

  it('refuses a position past the end', async () => {
    const writes = stubSheets();
    const res = await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Data', position: 7 });
    expect(res.isError).toBe(true);
    expect(writes).toHaveLength(0);
  });
});

describe('update_sheet', () => {
  it('renames a tab, masking only the title', async () => {
    const writes = stubSheets();
    const out = payload(await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'Sales' }));
    expect(writes[0].requests).toEqual([{
      updateSheetProperties: { properties: { sheetId: 11, title: 'Sales' }, fields: 'title' },
    }]);
    expect(out.message).toBe('Sheet tab "Data" renamed to "Sales", at position 1 of 5');
  });

  it('moves a tab left to the index it lands at', async () => {
    const writes = stubSheets();
    await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Notes', position: 1 });
    expect(writes[0].requests).toEqual([{
      updateSheetProperties: { properties: { sheetId: 33, index: 0 }, fields: 'index' },
    }]);
  });

  it('moves a tab right one slot past where it lands, as Google counts before the move', async () => {
    const writes = stubSheets();
    await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', position: 3 });
    expect(writes[0].requests[0].updateSheetProperties.properties).toEqual({ sheetId: 11, index: 3 });
  });

  it('moves a tab to the end', async () => {
    const writes = stubSheets();
    await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Other', position: 4 });
    expect(writes[0].requests[0].updateSheetProperties.properties).toEqual({ sheetId: 22, index: 4 });
  });

  it('renames and moves in one request', async () => {
    const writes = stubSheets();
    await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Archive', new_name: 'Old', position: 1 });
    expect(writes[0].requests[0].updateSheetProperties).toEqual({
      properties: { sheetId: 44, title: 'Old', index: 0 }, fields: 'title,index',
    });
  });

  it('sends nothing when nothing would change', async () => {
    const writes = stubSheets();
    const out = payload(await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Other', new_name: 'Other', position: 2 }));
    expect(writes).toHaveLength(0);
    expect(out.message).toMatch(/Nothing to change: "Other" is already at position 2 of 5/);
  });

  it('needs new_name or position', async () => {
    const writes = stubSheets();
    const res = await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data' });
    expect(res.isError).toBe(true);
    expect(writes).toHaveLength(0);
  });

  it('refuses a position past the last tab', async () => {
    const writes = stubSheets();
    const res = await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', position: 6 });
    expect(res.isError).toBe(true);
    expect(error(res)).toMatch(/past the end; the highest is 5/);
    expect(writes).toHaveLength(0);
  });

  it('refuses position 0 at the schema', () => {
    const schema = z.object(structureTools.update_sheet.schema);
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', position: 0 }).success).toBe(false);
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', position: '2' }).success).toBe(true);
  });
});

describe('grid edge and limits', () => {
  it('refuses a range ending past the grid, which Google would silently clamp', async () => {
    const writes = stubSheets();
    for (const target_range of ['A1:ZZZ999999', 'AA1', 'A1001']) {
      const res = await call('copy_formatting', { spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'A1:B1', target_range });
      expect(error(res)).toMatch(/runs past the edge of "Data", which spans A1:Z1000/);
    }
    expect(writes).toHaveLength(0);
  });

  it('refuses a paste whose whole source block would spill past the target tab, which Google would grow', async () => {
    const writes = stubSheets();
    const tall = await call('copy_formatting', { spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'A1:A1000', target_sheet_name: 'Other', target_range: 'B500' });
    expect(error(tall)).toBe('Pasting A1:A1000 at B500 would cover B500:B1499, past the edge of "Other", which spans A1:Z1000');
    const wide = await call('copy_formatting', { spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'A1:Z1', target_sheet_name: 'Other', target_range: 'B1' });
    expect(error(wide)).toMatch(/would cover B1:AA1, past the edge/);
    expect(writes).toHaveLength(0);
    await call('copy_formatting', { spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'A1:A2', target_sheet_name: 'Other', target_range: 'B999' });
    expect(writes).toHaveLength(1);
  });

  it('refuses a source touching merged cells, which would merge the target and erase its values', async () => {
    const writes = stubSheets();
    const copy = (source_sheet_name: string, source_range: string, target_sheet_name: string) =>
      call('copy_formatting', { spreadsheet_id: 's', source_sheet_name, source_range, target_sheet_name, target_range: 'A10' });
    for (const range of ['B2:D3', 'A1:B2', 'C3', 'D3:F9', 'A1:Z50']) {
      expect(error(await copy('Notes', range, 'Data'))).toBe(
        `source_range ${range} of "Notes" includes merged cells (B2:D3); copying them would merge the target and could erase values there, so pass a source without merged cells`,
      );
    }
    expect(writes).toHaveLength(0);
    // cells touching the merge on each side, and the same cells on another tab
    for (const range of ['A1:D1', 'A2:A3', 'E2:E3', 'B4:D4']) await copy('Notes', range, 'Data');
    await copy('Data', 'B2:D3', 'Notes');
    expect(writes).toHaveLength(5);
  });

  it('refuses a tab name with nothing visible in it', () => {
    const schema = z.object(structureTools.update_sheet.schema);
    for (const new_name of ['   ', '\u200b', ' \u2060 ']) {
      expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', new_name }).success).toBe(false);
    }
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', new_name: ' Q1 ' }).success).toBe(true);
  });

  it('refuses an empty spreadsheet id at the schema', () => {
    expect(z.object(structureTools.duplicate_sheet.schema).safeParse({ spreadsheet_id: '', sheet_name: 'Data' }).success).toBe(false);
  });

  it('refuses a tab name over 100 characters at the schema', () => {
    const schema = z.object(structureTools.duplicate_sheet.schema);
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', new_name: 'x'.repeat(100) }).success).toBe(true);
    expect(schema.safeParse({ spreadsheet_id: 's', sheet_name: 'Data', new_name: 'x'.repeat(101) }).success).toBe(false);
  });

  it('names the tab in format_cells messages and where a duplicate landed', async () => {
    stubSheets([{ duplicateSheet: { properties: { title: 'Copy of Data' } } }]);
    const dup = payload(await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Data' }));
    expect(dup.message).toBe('Sheet tab "Data" duplicated as "Copy of Data" at position 2 of 6');
    stubSheets();
    const fmt = payload(await call('format_cells', { spreadsheet_id: 's', sheet_name: 'Data', range: 'A1', format: { textFormat: { bold: true } } }));
    expect(fmt.message).toBe('Formatting applied to A1 of "Data"');
  });
});

describe('chart sheets and name folding', () => {
  it('refuses a chart sheet as a formatting source or target, but lets it be moved', async () => {
    const writes = stubSheets();
    for (const args of [
      { source_sheet_name: 'Chart1', source_range: 'A1', target_sheet_name: 'Data', target_range: 'A1' },
      { source_sheet_name: 'Data', source_range: 'A1', target_sheet_name: 'Chart1', target_range: 'A1' },
    ]) {
      expect(error(await call('copy_formatting', { spreadsheet_id: 's', ...args }))).toBe('"Chart1" is a chart sheet and has no cells');
    }
    expect(error(await call('format_cells', { spreadsheet_id: 's', sheet_name: 'Chart1', range: 'A1', format: { textFormat: { bold: true } } })))
      .toBe('"Chart1" is a chart sheet and has no cells');
    expect(writes).toHaveLength(0);
    await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Chart1', position: 1 });
    expect(writes).toHaveLength(1);
  });

  it('treats İ, I and i as the same letter, as Google does, but not ß and ss', async () => {
    const writes = stubSheets([{ duplicateSheet: { properties: { title: 'x' } } }]);
    expect(error(await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'NOTES' }))).toBe('A tab named "Notes" already exists');
    vi.stubGlobal('fetch', async (_: any, init?: any) => {
      if (init?.method === 'POST') { writes.push(JSON.parse(init.body)); return jsonResponse({ replies: [{ duplicateSheet: { properties: { title: 'x' } } }] }); }
      return jsonResponse({ sheets: [
        { properties: { sheetId: 1, title: 'İstanbul', index: 0, gridProperties: { rowCount: 1, columnCount: 1 } } },
        { properties: { sheetId: 2, title: 'Straße', index: 1, gridProperties: { rowCount: 1, columnCount: 1 } } },
      ] });
    });
    for (const new_name of ['istanbul', 'Istanbul', 'İSTANBUL', 'ıstanbul']) {
      expect(error(await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Straße', new_name }))).toBe('A tab named "İstanbul" already exists');
    }
    expect(writes).toHaveLength(0);
    await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Straße', new_name: 'STRASSE' });
    expect(writes).toHaveLength(1);
  });
});

describe('tab name clashes', () => {
  it('refuses a taken name before writing, on duplicate and rename', async () => {
    const writes = stubSheets();
    const dup = await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'Other' });
    expect(error(dup)).toBe('A tab named "Other" already exists');
    const ren = await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'Notes' });
    expect(error(ren)).toBe('A tab named "Notes" already exists');
    const caseOnly = await call('duplicate_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'OTHER' });
    expect(error(caseOnly)).toBe('A tab named "Other" already exists');
    expect(writes).toHaveLength(0);
  });

  it('lets a tab change only the case of its own name', async () => {
    const writes = stubSheets();
    await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', new_name: 'DATA' });
    expect(writes[0].requests[0].updateSheetProperties).toEqual({ properties: { sheetId: 11, title: 'DATA' }, fields: 'title' });
  });

  it('reports a plain move without claiming a rename', async () => {
    stubSheets();
    const out = payload(await call('update_sheet', { spreadsheet_id: 's', sheet_name: 'Data', position: 3 }));
    expect(out.message).toBe('Sheet tab "Data" moved to position 3 of 5');
  });
});

describe('copy_formatting', () => {
  it('names its own sheet argument when a range carries a sheet prefix', async () => {
    stubSheets();
    const res = await call('copy_formatting', {
      spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'Data!A1:B1', target_range: 'A2',
    });
    expect(error(res)).toMatch(/source_sheet_name argument/);
  });

  it('pastes format only from one range onto another on the same tab', async () => {
    const writes = stubSheets();
    const out = payload(await call('copy_formatting', {
      spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'A1:D1', target_range: 'A2:D100',
    }));
    expect(writes[0].requests).toEqual([{
      copyPaste: {
        source: { sheetId: 11, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 4 },
        destination: { sheetId: 11, startRowIndex: 1, endRowIndex: 100, startColumnIndex: 0, endColumnIndex: 4 },
        pasteType: 'PASTE_FORMAT',
        pasteOrientation: 'NORMAL',
      },
    }]);
    expect(out.message).toBe('Formatting copied from A1:D1 of "Data" to A2:D100 of "Data"');
    expect(reads).toBe(1);
  });

  it('pastes onto another tab', async () => {
    const writes = stubSheets();
    const out = payload(await call('copy_formatting', {
      spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'B2:C3',
      target_sheet_name: 'Archive', target_range: 'E5',
    }));
    expect(writes[0].requests[0].copyPaste.destination).toEqual({
      sheetId: 44, startRowIndex: 4, endRowIndex: 5, startColumnIndex: 4, endColumnIndex: 5,
    });
    expect(out.message).toBe('Formatting copied from B2:C3 of "Data" to E5 of "Archive"');
    expect(reads).toBe(1);
  });

  it('names the bad parameter and sends nothing', async () => {
    const writes = stubSheets();
    const res = await call('copy_formatting', {
      spreadsheet_id: 's', source_sheet_name: 'Data', source_range: 'A1:B2', target_range: 'A:B',
    });
    expect(res.isError).toBe(true);
    expect(error(res)).toMatch(/^target_range "A:B" is not a bounded A1 range/);
    expect(writes).toHaveLength(0);
  });
});
