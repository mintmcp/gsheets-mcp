/**
 * Sheets filters, both ways: the pieces of a request (the BooleanCondition a
 * column is tested with, and the sort and filter specs the basic filter and
 * filter views share, so every filter tool accepts exactly the same shape),
 * and the filter resources spreadsheets.get reports back.
 */

import { z } from 'zod';
import { columnIndexToLetter, columnLetterToIndex, type ColumnBounds } from './a1.js';
import type { GridRange } from './tabs.js';

/**
 * The ConditionTypes Google accepts in a filter; data validation has its own
 * list and each feature rejects the other's types with a 400. TEXT_NOT_EQ,
 * DATE_NOT_EQ and FILTER_EXPRESSION only work on data source objects.
 */
export const FILTER_CONDITION_TYPES = [
  'NUMBER_GREATER', 'NUMBER_GREATER_THAN_EQ', 'NUMBER_LESS', 'NUMBER_LESS_THAN_EQ',
  'NUMBER_EQ', 'NUMBER_NOT_EQ', 'NUMBER_BETWEEN', 'NUMBER_NOT_BETWEEN',
  'TEXT_CONTAINS', 'TEXT_NOT_CONTAINS', 'TEXT_EQ', 'TEXT_STARTS_WITH', 'TEXT_ENDS_WITH',
  'DATE_EQ', 'DATE_BEFORE', 'DATE_AFTER', 'BLANK', 'NOT_BLANK', 'CUSTOM_FORMULA',
] as const;

const NO_VALUE_TYPES: ReadonlySet<string> = new Set(['BLANK', 'NOT_BLANK']);
const TWO_VALUE_TYPES: ReadonlySet<string> = new Set(['NUMBER_BETWEEN', 'NUMBER_NOT_BETWEEN']);

/** Google answers a wrong value count with a bare 400, so it is caught at the schema. */
function expectedValueCount(type: string): number {
  if (NO_VALUE_TYPES.has(type)) return 0;
  return TWO_VALUE_TYPES.has(type) ? 2 : 1;
}

export const filterConditionSchema = z.object({
  type: z.enum(FILTER_CONDITION_TYPES).describe('Google ConditionType, e.g. NUMBER_GREATER, TEXT_CONTAINS, TEXT_STARTS_WITH, DATE_AFTER, NOT_BLANK, CUSTOM_FORMULA'),
  values: z.array(z.string().min(1)).optional().describe('The values the type compares against, in order: one bound for NUMBER_GREATER, two for NUMBER_BETWEEN, the text for TEXT_CONTAINS, a formula for CUSTOM_FORMULA, none for BLANK / NOT_BLANK'),
}).superRefine(({ type, values = [] }, ctx) => {
  const expected = expectedValueCount(type);
  if (values.length !== expected) {
    ctx.addIssue({ code: 'custom', path: ['values'], message: `${type} takes ${expected} value(s), got ${values.length}` });
  } else if (type === 'CUSTOM_FORMULA' && !values[0].startsWith('=')) {
    ctx.addIssue({ code: 'custom', path: ['values'], message: 'CUSTOM_FORMULA takes a formula starting with "=", e.g. "=C2>10"' });
  }
}).describe('A test rows must pass to stay visible');

type FilterCondition = z.infer<typeof filterConditionSchema>;

export interface BooleanCondition {
  type: FilterCondition['type'];
  values?: Array<{ userEnteredValue: string }>;
}

export function buildCondition({ type, values = [] }: FilterCondition): BooleanCondition {
  return values.length > 0
    ? { type, values: values.map((value) => ({ userEnteredValue: value })) }
    : { type };
}

const columnLetterSchema = z.string().regex(/^[A-Za-z]+$/, 'must be a column letter like "B"');

/** One entry per column: Google rejects a column named twice with a bare 400. */
function uniqueColumns<T extends { column: string }>(entries: T[], ctx: z.RefinementCtx) {
  const seen = new Set<string>();
  for (const { column } of entries) {
    const key = column.toUpperCase();
    if (seen.has(key)) ctx.addIssue({ code: 'custom', message: `column ${key} is listed more than once` });
    seen.add(key);
  }
}

const sortKeysSchema = z.array(z.object({
  column: columnLetterSchema.describe('Column letter, e.g. "B"'),
  descending: z.boolean().optional().describe('Sort this key descending (default ascending)'),
})).superRefine(uniqueColumns);

export const sortBySchema = sortKeysSchema.min(1).describe('Sort keys, primary first');
export const sortByUpdateSchema = sortKeysSchema.describe('Sort keys, primary first; [] removes all sorting');

export type SortKey = z.infer<typeof sortKeysSchema>[number];

/** Google answers a column outside the range with a bare 400, so it is caught here. */
function columnIndexWithin(column: string, bounds: ColumnBounds, paramName: string, describe: string): number {
  const index = columnLetterToIndex(column);
  if (index < bounds.startColumnIndex || index >= bounds.endColumnIndex) {
    const span = `columns ${columnIndexToLetter(bounds.startColumnIndex)} to ${columnIndexToLetter(bounds.endColumnIndex - 1)}`;
    throw new Error(`${paramName} column ${column.toUpperCase()} is outside ${describe} (${span})`);
  }
  return index;
}

export function buildSortSpecs(
  keys: SortKey[],
  bounds: ColumnBounds,
  describe: string,
): Array<{ dimensionIndex: number; sortOrder: 'ASCENDING' | 'DESCENDING' }> {
  return keys.map(({ column, descending }) => ({
    dimensionIndex: columnIndexWithin(column, bounds, 'sort_by', describe),
    sortOrder: descending ? 'DESCENDING' : 'ASCENDING',
  }));
}

const criteriaSchema = z.array(z.object({
  column: columnLetterSchema.describe('Column letter the criterion applies to, e.g. "C"'),
  hidden_values: z.array(z.string()).min(1).optional().describe('Cell values to hide, as displayed'),
  condition: filterConditionSchema.optional().describe('Show only rows whose cell passes this test'),
}).refine((c) => c.hidden_values !== undefined || c.condition !== undefined, {
  message: 'each criterion needs hidden_values and/or a condition',
})).superRefine(uniqueColumns);

export const filterCriteriaSchema = criteriaSchema.min(1).describe('One entry per filtered column');
export const filterCriteriaUpdateSchema = criteriaSchema.describe('One entry per filtered column; [] removes all criteria');

export type FilterCriterion = z.infer<typeof criteriaSchema>[number];

export function buildFilterSpecs(
  criteria: FilterCriterion[],
  bounds: ColumnBounds,
  describe: string,
): Array<{ columnIndex: number; filterCriteria: { hiddenValues?: string[]; condition?: BooleanCondition } }> {
  return criteria.map(({ column, hidden_values, condition }) => ({
    columnIndex: columnIndexWithin(column, bounds, 'criteria', describe),
    filterCriteria: {
      ...(hidden_values !== undefined && { hiddenValues: hidden_values }),
      ...(condition !== undefined && { condition: buildCondition(condition) }),
    },
  }));
}

/** A tab's basic filter as spreadsheets.get reports it. */
export interface BasicFilterResource {
  range?: GridRange;
  tableId?: string;
}

/** A filter view as spreadsheets.get reports it. */
export interface FilterViewResource {
  filterViewId: number;
  title: string;
  range?: GridRange;
  namedRangeId?: string;
  tableId?: string;
}

/** What a filter covers: exactly one of a named range, a table, or a range of its own. */
export type FilterBacking<R> =
  | { kind: 'namedRangeId'; id: string }
  | { kind: 'tableId'; id: string }
  | { kind: 'range'; range?: R };

/** A filter backed by a named range or table follows it, whatever range Google echoes alongside. */
export function filterBacking<R>(f: { range?: R; namedRangeId?: string; tableId?: string }): FilterBacking<R> {
  if (f.namedRangeId !== undefined) return { kind: 'namedRangeId', id: f.namedRangeId };
  if (f.tableId !== undefined) return { kind: 'tableId', id: f.tableId };
  return { kind: 'range', ...(f.range !== undefined && { range: f.range }) };
}

/** A table on a tab (Insert > Table); its basic filter and views can be backed by it. */
export interface TableResource {
  tableId: string;
  name: string;
  range?: GridRange;
}
