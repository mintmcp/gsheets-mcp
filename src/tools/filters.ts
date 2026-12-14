/**
 * The tab's basic filter and its saved filter views. Each tool is a single
 * `batchUpdate` request, so all are native-only.
 */

import { z } from 'zod';
import { ApiError, toolResponse } from '../lib/errors.js';
import { assertBareA1Range, columnIndexToLetter } from '../lib/a1.js';
import {
  findGridTab,
  listTabs,
  readTabs,
  gridTarget,
  rangeTarget,
  tabOrRangeTarget,
  toTab,
  type GridRange,
  type GridTab,
  type RawSheet as RawTabSheet,
  type Target,
} from '../lib/tabs.js';
import { applyBatchUpdate } from '../lib/batch.js';
import {
  sortBySchema,
  sortByUpdateSchema,
  buildSortSpecs,
  filterCriteriaSchema,
  filterCriteriaUpdateSchema,
  buildFilterSpecs,
  filterBacking,
  type BasicFilterResource,
  type FilterViewResource,
  type SortKey,
  type FilterCriterion,
  type TableResource,
} from '../lib/criteria.js';
import { editTool, hasVisibleCharacter, spreadsheetIdSchema, sheetNameSchema, idAndMessage } from './common.js';

const viewTitleSchema = z.string().min(1).refine(hasVisibleCharacter, 'must contain a visible character');

const filterViewIdSchema = z.coerce.number().int().describe('The filter view\'s id, from add_filter_view or get_metadata');

const filterInputs = {
  spreadsheet_id: spreadsheetIdSchema,
  sheet_name: sheetNameSchema,
  range: z.string().optional()
    .describe('Bounded A1 range the filter covers, header row included, e.g. "A1:D50". Omit to cover the whole tab.'),
  criteria: filterCriteriaSchema.optional(),
};

const addFilterViewInputs = {
  ...filterInputs,
  sort_by: sortBySchema.optional(),
  title: viewTitleSchema.describe('Name shown in the filter views menu; unique on its tab, ignoring case'),
};

const updateFilterViewInputs = {
  spreadsheet_id: spreadsheetIdSchema,
  filter_view_id: filterViewIdSchema,
  title: viewTitleSchema.optional().describe('New name for the view'),
  range: z.string().optional().describe('New bounded A1 range on the view\'s tab, header row included, e.g. "A1:D50"'),
  criteria: filterCriteriaUpdateSchema.optional(),
  sort_by: sortByUpdateSchema.optional(),
};

/**
 * The specs a basic filter and a filter view share, for whichever of criteria
 * and sort keys were passed. Column letters are checked against the target's
 * range, since Google's answer to an out-of-range column is a bare 400.
 */
function filterSpecs(target: Target, criteria?: FilterCriterion[], sortBy?: SortKey[]) {
  return {
    ...(criteria && { filterSpecs: buildFilterSpecs(criteria, target.columns, target.label) }),
    ...(sortBy && { sortSpecs: buildSortSpecs(sortBy, target.columns, target.label) }),
  };
}

interface RawView extends FilterViewResource {
  filterSpecs?: Array<{ columnIndex: number }>;
  sortSpecs?: Array<{ dimensionIndex: number }>;
}

interface RawSheet extends RawTabSheet {
  basicFilter?: BasicFilterResource;
  filterViews?: RawView[];
  tables?: Array<Pick<TableResource, 'tableId' | 'range'>>;
}

interface RawSpreadsheet {
  sheets?: RawSheet[];
  namedRanges?: Array<{ namedRangeId: string; range: GridRange }>;
}

interface ExistingView {
  tab: GridTab;
  /** What it covers now; absent when Google did not return the named range or table it follows. */
  scope?: GridRange;
  title: string;
  /** The named range or table the view follows instead of a range of its own, if any. */
  backing?: 'namedRangeId' | 'tableId';
  /** Columns its criteria and sort keys name now, 0-based. */
  criteriaColumns: number[];
  sortColumns: number[];
}

async function findFilterView(spreadsheetId: string, filterViewId: number, accessToken: string): Promise<ExistingView> {
  const { sheets = [], namedRanges = [] } = await readTabs<RawSpreadsheet>(spreadsheetId, {
    sheets: 'filterViews(filterViewId,title,range,namedRangeId,tableId,filterSpecs(columnIndex),sortSpecs(dimensionIndex)),tables(tableId,range)',
    top: 'namedRanges(namedRangeId,range)',
  }, accessToken);
  const tabs = sheets.map((s) => toTab(s.properties));
  for (const { properties, filterViews = [], tables = [] } of sheets) {
    const view = filterViews.find((v) => v.filterViewId === filterViewId);
    if (!view) continue;
    // a filter view only lives on a tab with cells
    const tab = findGridTab(tabs, properties.title);
    // a view backed by a named range or table is bounded by it, and follows it as it moves
    const backing = filterBacking(view);
    const scope = backing.kind === 'namedRangeId' ? namedRanges.find((n) => n.namedRangeId === backing.id)?.range
      : backing.kind === 'tableId' ? tables.find((t) => t.tableId === backing.id)?.range
        : backing.range ?? { sheetId: tab.sheetId };
    return {
      tab,
      ...(scope && { scope }),
      title: view.title,
      ...(backing.kind !== 'range' && { backing: backing.kind }),
      criteriaColumns: (view.filterSpecs ?? []).map((s) => s.columnIndex),
      sortColumns: (view.sortSpecs ?? []).map((s) => s.dimensionIndex),
    };
  }
  throw new Error(`Filter view ${filterViewId} not found`);
}

function expectedValue(type: string): string {
  if (type.startsWith('NUMBER_')) return 'a number';
  if (type.startsWith('DATE_')) return 'a date in the spreadsheet\'s locale, e.g. 2024-03-15';
  if (type === 'CUSTOM_FORMULA') return 'a formula that parses';
  return 'a value';
}

/**
 * Google alone judges a condition value (it reads numbers and dates in the
 * spreadsheet's locale, and parses formulas) and whether a view title is taken
 * on the tab, ignoring case. It answers both with a bare 400 naming the request
 * index, so those two answers are restated in the tool's terms.
 */
async function applyFilterRequest<R>(
  spreadsheetId: string,
  request: object,
  accessToken: string,
  context: { sheetName: string; title?: string },
): Promise<R | undefined> {
  try {
    const [reply] = await applyBatchUpdate<R>(spreadsheetId, [request], accessToken);
    return reply;
  } catch (err) {
    if (!(err instanceof ApiError) || err.status !== 400) throw err;
    const restate = (message: string) => new ApiError(message, err.status, err.api, undefined, err.reason);
    const value = /Invalid ConditionValue\.userEnteredValue: (.*) for ConditionType: (\w+)/.exec(err.message);
    if (value) throw restate(`Google could not read "${value[1]}" as ${expectedValue(value[2])} for ${value[2]}`);
    if (err.message.includes('This view name already exists')) {
      throw restate(`"${context.sheetName}" already has a filter view titled "${context.title}" (titles are compared ignoring case)`);
    }
    throw err;
  }
}

/**
 * Moving a view keeps the criteria and sort keys it is not given, and Google
 * accepts them even when the new range no longer holds their columns.
 */
function assertKeptColumnsFit(view: ExistingView, target: Target, replacing: { criteria: boolean; sort: boolean }): void {
  const outside = (columns: number[]) => columns
    .filter((c) => c < target.columns.startColumnIndex || c >= target.columns.endColumnIndex)
    .map(columnIndexToLetter);
  const stale = [
    ...(replacing.criteria ? [] : outside(view.criteriaColumns).map((c) => `filters on column ${c}`)),
    ...(replacing.sort ? [] : outside(view.sortColumns).map((c) => `sorts on column ${c}`)),
  ];
  if (stale.length > 0) {
    throw new Error(
      `Filter view "${view.title}" ${stale.join(' and ')}, outside ${target.label}; pass criteria and sort_by for the new range, or [] to drop them`,
    );
  }
}

export const filterTools = {
      set_basic_filter: editTool({
        description: 'Turn on the tab\'s filter (Data > Create a filter), with rows hidden by value or condition. A tab has one basic filter; setting it again replaces the previous one, which is how to change it. Pass `range` with the header row included, or omit it to filter the whole tab. `criteria` names columns by letter: hidden_values hides rows showing those values, condition keeps only rows passing a test (e.g. {"type":"NUMBER_GREATER","values":["10"]}). Hidden rows are still returned by get_sheet_data. To sort within a filter, use add_filter_view, whose sort applies only inside the view. Use clear_basic_filter to turn the filter off.',
        outputSchema: idAndMessage,
        schema: filterInputs,
        handler: async (args, accessToken) => {
          const target = tabOrRangeTarget(await listTabs(args.spreadsheet_id, accessToken), args.sheet_name, args.range);
          await applyFilterRequest(args.spreadsheet_id, { setBasicFilter: { filter: { range: target.grid, ...filterSpecs(target, args.criteria) } } }, accessToken, { sheetName: target.tab.title });
          return toolResponse({
            id: args.spreadsheet_id,
            message: `Basic filter set on ${target.label}`,
          });
        },
      }),

      clear_basic_filter: editTool({
        description: 'Turn off the tab\'s basic filter, showing every row again. Saved filter views are untouched.',
        outputSchema: idAndMessage,
        schema: {
          spreadsheet_id: spreadsheetIdSchema,
          sheet_name: sheetNameSchema,
        },
        handler: async ({ spreadsheet_id, sheet_name }, accessToken) => {
          // a table's filter carries a tableId and no range, so both are asked for
          const { sheets = [] } = await readTabs<RawSpreadsheet>(spreadsheet_id, { sheets: 'basicFilter(range,tableId)' }, accessToken);
          const { sheetId } = findGridTab(sheets.map((s) => toTab(s.properties)), sheet_name);
          if (!sheets.find((s) => s.properties.sheetId === sheetId)?.basicFilter) {
            return toolResponse({ id: spreadsheet_id, message: `"${sheet_name}" has no basic filter; nothing to clear` });
          }
          await applyBatchUpdate(spreadsheet_id, [{ clearBasicFilter: { sheetId } }], accessToken);
          return toolResponse({
            id: spreadsheet_id,
            message: `Basic filter cleared from "${sheet_name}"`,
          });
        },
      }),

      add_filter_view: editTool({
        description: 'Save a named filter view (Data > Filter views) that users can switch to without changing what others see. Takes the same range and criteria as set_basic_filter, plus sort_by, which orders rows only inside the view. get_metadata lists a tab\'s filter views with their ids.',
        outputSchema: {
          id: z.string(),
          filterViewId: z.number().describe('Google\'s id for the view, needed to update or delete it'),
          title: z.string(),
          message: z.string(),
        },
        schema: addFilterViewInputs,
        handler: async (args, accessToken) => {
          const target = tabOrRangeTarget(await listTabs(args.spreadsheet_id, accessToken), args.sheet_name, args.range);
          const reply = await applyFilterRequest<{ addFilterView?: { filter?: { filterViewId?: number } } }>(
            args.spreadsheet_id,
            { addFilterView: { filter: { title: args.title, range: target.grid, ...filterSpecs(target, args.criteria, args.sort_by) } } },
            accessToken,
            { sheetName: target.tab.title, title: args.title },
          );
          const filterViewId = reply?.addFilterView?.filter?.filterViewId;
          if (filterViewId === undefined) throw new Error('Google created the filter view but returned no id for it');
          return toolResponse({
            id: args.spreadsheet_id,
            filterViewId,
            title: args.title,
            message: `Filter view "${args.title}" added on ${target.label}`,
          });
        },
      }),

      update_filter_view: editTool({
        description: 'Change a saved filter view in place, keeping its id. Pass only what should change: title renames it, range moves it within its tab, and criteria or sort_by replace the view\'s whole set of criteria or sort keys (they are not merged with the old ones); pass [] to remove them all.',
        outputSchema: {
          id: z.string(),
          filterViewId: z.number(),
          title: z.string().describe('The view\'s title after the update'),
          message: z.string(),
        },
        schema: updateFilterViewInputs,
        handler: async ({ spreadsheet_id, filter_view_id, title, range, criteria, sort_by }, accessToken) => {
          const passed = Object.entries({ title, range, criteria, sort_by }).filter(([, v]) => v !== undefined).map(([k]) => k);
          if (passed.length === 0) throw new Error('Pass at least one of title, range, criteria or sort_by');
          const view = await findFilterView(spreadsheet_id, filter_view_id, accessToken);
          // the view stays on its tab, so no sheet argument is offered
          const moved = range === undefined ? undefined : rangeTarget(assertBareA1Range(range, 'range', null), view.tab);
          if (moved) assertKeptColumnsFit(view, moved, { criteria: criteria !== undefined, sort: sort_by !== undefined });
          if (!moved && !view.scope && (criteria?.length || sort_by?.length)) {
            throw new Error(`Filter view "${view.title}" follows a named range or table that could not be found; pass range along with criteria or sort_by`);
          }
          // with no scope only [] is left to write, which names no columns to check
          const target = moved ?? gridTarget(view.tab, view.scope ?? { sheetId: view.tab.sheetId });
          const patch = {
            ...(title !== undefined && { title }),
            ...(moved && { range: moved.grid }),
            ...filterSpecs(target, criteria, sort_by),
          };
          const changed = Object.keys(patch);
          // a view holds one of a range, a named range or a table, so moving
          // one onto a plain range has to clear its backing in the same write
          const fields = moved && view.backing ? [...changed, view.backing] : changed;

          await applyFilterRequest(spreadsheet_id, {
            updateFilterView: { filter: { filterViewId: filter_view_id, ...patch }, fields: fields.join(',') },
          }, accessToken, { sheetName: view.tab.title, title });
          const newTitle = title ?? view.title;
          return toolResponse({
            id: spreadsheet_id,
            filterViewId: filter_view_id,
            title: newTitle,
            message: `Filter view "${newTitle}" on "${view.tab.title}" updated (${passed.join(', ')})`,
          });
        },
      }),

      delete_filter_view: editTool({
        description: 'Delete a saved filter view by id (from add_filter_view or get_metadata).',
        destructiveHint: true,
        outputSchema: idAndMessage,
        schema: {
          spreadsheet_id: spreadsheetIdSchema,
          filter_view_id: filterViewIdSchema,
        },
        handler: async ({ spreadsheet_id, filter_view_id }, accessToken) => {
          const view = await findFilterView(spreadsheet_id, filter_view_id, accessToken);
          await applyBatchUpdate(spreadsheet_id, [{ deleteFilterView: { filterId: filter_view_id } }], accessToken);
          return toolResponse({
            id: spreadsheet_id,
            message: `Filter view "${view.title}" deleted from "${view.tab.title}"`,
          });
        },
      }),
};
