/**
 * A spreadsheet's tabs and the ranges tools address on them: which tab a name
 * means, whether it has cells, and how a range on it reads in messages.
 */

import { makeSheetsRequest } from './google.js';
import { assertBareA1Range, describeFilterRange, gridRangeToA1, parseA1Range, type ColumnBounds, type GridRangeBounds, type GridSize } from './a1.js';

/** GRID for a tab of cells, OBJECT for a chart sheet, DATA_SOURCE for a connected data source. */
export type SheetType = 'GRID' | 'OBJECT' | 'DATA_SOURCE';

export interface Tab {
  sheetId: number;
  title: string;
  /** 0-based position among the spreadsheet's tabs. */
  index: number;
  sheetType: SheetType;
  /** Absent on a chart sheet, which has no cells. */
  size?: GridSize;
}

/** The `sheets.properties` fields a Tab is read from. */
export const TAB_FIELDS = 'sheetId,title,index,sheetType,gridProperties(rowCount,columnCount)';

export interface RawTabProperties {
  sheetId: number;
  title: string;
  index: number;
  sheetType?: SheetType;
  gridProperties?: GridSize;
}

export function toTab({ sheetId, title, index, sheetType = 'GRID', gridProperties }: RawTabProperties): Tab {
  return { sheetId, title, index, sheetType, ...(gridProperties && { size: gridProperties }) };
}

export interface RawSheet {
  properties: RawTabProperties;
}

/**
 * The spreadsheet masked to every tab's properties, plus whatever per-tab
 * (`sheets`) and spreadsheet-level (`top`) fields the caller also needs.
 * `R` is the shape those fields come back in.
 */
export async function readTabs<R extends { sheets?: RawSheet[] } = { sheets?: RawSheet[] }>(
  spreadsheetId: string,
  fields: { sheets?: string; top?: string },
  accessToken: string,
): Promise<R> {
  const perTab = [`properties(${TAB_FIELDS})`, ...(fields.sheets ? [fields.sheets] : [])].join(',');
  const mask = [`sheets(${perTab})`, ...(fields.top ? [fields.top] : [])].join(',');
  return await makeSheetsRequest(`/${encodeURIComponent(spreadsheetId)}?fields=${mask}`, accessToken, { method: 'GET' }) as R;
}

export async function listTabs(spreadsheetId: string, accessToken: string): Promise<Tab[]> {
  const { sheets = [] } = await readTabs(spreadsheetId, {}, accessToken);
  return sheets.map((s) => toTab(s.properties));
}

export function findTab(tabs: Tab[], sheetName: string): Tab {
  const tab = tabs.find((t) => t.title === sheetName);
  if (!tab) {
    throw new Error(`Sheet tab "${sheetName}" not found`);
  }
  return tab;
}

/** A tab with cells, whose size is known. */
export type GridTab = Tab & { size: Required<GridSize> };

function isGridTab(tab: Tab): tab is GridTab {
  return tab.sheetType === 'GRID' && tab.size?.rowCount !== undefined && tab.size.columnCount !== undefined;
}

/** The whole grid of a tab in A1, e.g. "A1:Z1000". */
export function gridSpan(tab: GridTab): string {
  return gridRangeToA1({ startRowIndex: 0, endRowIndex: tab.size.rowCount, startColumnIndex: 0, endColumnIndex: tab.size.columnCount });
}

/**
 * Google answers a cell request on a chart sheet with a bare "No grid with
 * id"; a connected data source sheet's cells belong to its data source.
 */
export function findGridTab(tabs: Tab[], sheetName: string): GridTab {
  const tab = findTab(tabs, sheetName);
  if (isGridTab(tab)) return tab;
  if (tab.sheetType === 'DATA_SOURCE') {
    throw new Error(`"${sheetName}" is a connected data source sheet; its cells come from the data source and cannot be edited here`);
  }
  throw new Error(`"${sheetName}" is a chart sheet and has no cells`);
}

export async function getSheetId(
  spreadsheetId: string,
  sheetName: string,
  accessToken: string,
): Promise<number> {
  return findTab(await listTabs(spreadsheetId, accessToken), sheetName).sheetId;
}

export interface GridRange extends Partial<GridRangeBounds> {
  sheetId: number;
}

export interface Target {
  tab: GridTab;
  /** Just `{ sheetId }` when the target is the whole tab, as Google reads it. */
  grid: GridRange;
  /** How messages name it: `A1:D5 of "Data"`, or `"Data"` for the whole tab. */
  label: string;
  /** The columns a filter on this target may name. */
  columns: ColumnBounds;
}

export interface RangeTarget extends Target {
  a1: string;
  grid: GridRange & GridRangeBounds;
}

/** `what` is the message's subject and verb, e.g. `range A1:D50 runs`. */
export function assertWithinGrid(bounds: GridRangeBounds, tab: GridTab, what: string): void {
  if (bounds.endRowIndex > tab.size.rowCount || bounds.endColumnIndex > tab.size.columnCount) {
    throw new Error(`${what} past the edge of "${tab.title}", which spans ${gridSpan(tab)}`);
  }
}

/** A range already checked by assertBareA1Range, as the GridRange on `tab` a batchUpdate request wants. */
export function rangeTarget(a1: string, tab: GridTab, paramName = 'range'): RangeTarget {
  const bounds = parseA1Range(a1);
  // Google rejects a range starting past the grid but silently clamps one ending past it
  assertWithinGrid(bounds, tab, `${paramName} ${a1} runs`);
  return {
    tab,
    a1,
    grid: { sheetId: tab.sheetId, ...bounds },
    label: `${a1} of "${tab.title}"`,
    columns: { startColumnIndex: bounds.startColumnIndex, endColumnIndex: bounds.endColumnIndex },
  };
}

/** A GridRange Google reported, which may be open on its far side or cover the whole tab. */
export function gridTarget(tab: GridTab, grid: GridRange): Target {
  const a1 = describeFilterRange(grid, tab.size);
  return {
    tab,
    grid,
    label: a1 ? `${a1} of "${tab.title}"` : `"${tab.title}"`,
    columns: {
      startColumnIndex: grid.startColumnIndex ?? 0,
      endColumnIndex: grid.endColumnIndex ?? tab.size.columnCount,
    },
  };
}

/** A bounded range when one is given, else the whole of `sheetName`. */
export function tabOrRangeTarget(tabs: Tab[], sheetName: string, range: string | undefined): Target {
  const a1 = range === undefined ? undefined : assertBareA1Range(range);
  const tab = findGridTab(tabs, sheetName);
  return a1 === undefined ? gridTarget(tab, { sheetId: tab.sheetId }) : rangeTarget(a1, tab);
}

export async function resolveGridRange(
  spreadsheetId: string,
  sheetName: string,
  range: string,
  accessToken: string,
): Promise<RangeTarget> {
  const tabs = await listTabs(spreadsheetId, accessToken);
  return rangeTarget(assertBareA1Range(range), findGridTab(tabs, sheetName));
}
