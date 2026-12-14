/**
 * Tools that change cell appearance rather than content. Formatting is a
 * Sheets-API operation, so every tool here is native-only.
 */

import { z } from 'zod';
import { toolResponse } from '../lib/errors.js';
import { parseColor } from '../lib/color.js';
import { assertWithinGrid, findGridTab, rangeTarget, readTabs, resolveGridRange, toTab, type GridRange, type RangeTarget, type RawSheet } from '../lib/tabs.js';
import { assertBareA1Range, describeGridRange, gridRangeToA1 } from '../lib/a1.js';
import { applyBatchUpdate } from '../lib/batch.js';
import { editTool, spreadsheetIdSchema, sheetNameSchema, boundedRangeSchema, idAndMessage } from './common.js';

/**
 * A target smaller than the source still receives the whole source block, and
 * Google silently grows the tab when that block runs past its edge.
 */
function assertPasteFits(source: RangeTarget, target: RangeTarget): void {
  const { grid: t } = target;
  const { grid: src } = source;
  const pasted = {
    startRowIndex: t.startRowIndex,
    endRowIndex: t.startRowIndex + Math.max(t.endRowIndex - t.startRowIndex, src.endRowIndex - src.startRowIndex),
    startColumnIndex: t.startColumnIndex,
    endColumnIndex: t.startColumnIndex + Math.max(t.endColumnIndex - t.startColumnIndex, src.endColumnIndex - src.startColumnIndex),
  };
  assertWithinGrid(pasted, target.tab, `Pasting ${source.a1} at ${target.a1} would cover ${gridRangeToA1(pasted)},`);
}

/**
 * Google counts merges as formatting: pasting one merges the target cells too
 * and erases every value there but the top-left one.
 */
function assertNoMerges(source: RangeTarget, merges: GridRange[]): void {
  const { grid } = source;
  const merged = merges.find((m) => (m.startRowIndex ?? 0) < grid.endRowIndex && (m.endRowIndex ?? Infinity) > grid.startRowIndex
    && (m.startColumnIndex ?? 0) < grid.endColumnIndex && (m.endColumnIndex ?? Infinity) > grid.startColumnIndex);
  if (merged) {
    throw new Error(
      `source_range ${source.label} includes merged cells (${describeGridRange(merged)}); copying them would merge the target and could erase values there, so pass a source without merged cells`,
    );
  }
}

const copyFormattingInputs = {
  spreadsheet_id: spreadsheetIdSchema,
  source_sheet_name: z.string().describe('Tab the formatting is copied from'),
  source_range: z.string().describe('Bounded A1 range to copy formatting from, e.g. "A1:D1"'),
  target_sheet_name: z.string().optional().describe('Tab to paste onto. Defaults to source_sheet_name.'),
  target_range: z.string().describe('Bounded A1 range to paste formatting onto, e.g. "A2:D100", or its top-left cell'),
};

export const formatTools = {
      format_cells: editTool({
        description: 'Apply formatting uniformly to every cell in a range (the same `format` object is applied to all cells — there is no per-cell variation in a single call; call this tool multiple times with different ranges to vary formatting). Pass `range` as a bounded bare A1 range — either "A1" or "A1:C3". Whole-column ("A:C") and whole-row ("1:3") forms are not supported. Do NOT include a sheet prefix; use the `sheet_name` argument for that. Supports background color, text formatting (bold, italic, font size, font family, foreground color), horizontal/vertical alignment, wrap strategy, and number format. Colors accept either hex strings (e.g. "#FF0000", "#F00") or {red,green,blue} float objects (0..1). Use clear_formatting to reset styling.',
        outputSchema: idAndMessage,
        schema: {
          spreadsheet_id: spreadsheetIdSchema,
          sheet_name: sheetNameSchema,
          range: boundedRangeSchema,
          format: z.object({
            backgroundColor: z.union([
              z.string(),
              z.object({
                red: z.coerce.number().min(0).max(1).optional(),
                green: z.coerce.number().min(0).max(1).optional(),
                blue: z.coerce.number().min(0).max(1).optional(),
              }),
            ]).optional().describe('Background color. Accepts a hex string (e.g. "#FF0000", "#F00") or an {red,green,blue} object with floats 0..1.'),
            textFormat: z.object({
              bold: z.boolean().optional(),
              italic: z.boolean().optional(),
              fontSize: z.coerce.number().int().optional(),
              fontFamily: z.string().optional(),
              foregroundColor: z.union([
                z.string(),
                z.object({
                  red: z.coerce.number().min(0).max(1).optional(),
                  green: z.coerce.number().min(0).max(1).optional(),
                  blue: z.coerce.number().min(0).max(1).optional(),
                }),
              ]).optional().describe('Foreground color. Accepts a hex string (e.g. "#000000") or an {red,green,blue} object with floats 0..1.'),
            }).optional().describe('Text format options'),
            horizontalAlignment: z.enum(['LEFT', 'CENTER', 'RIGHT']).optional().describe('Horizontal alignment'),
            verticalAlignment: z.enum(['TOP', 'MIDDLE', 'BOTTOM']).optional().describe('Vertical alignment'),
            wrapStrategy: z.enum(['OVERFLOW_CELL', 'CLIP', 'WRAP']).optional().describe('Text wrap strategy'),
            numberFormat: z.object({
              type: z.enum(['TEXT', 'NUMBER', 'PERCENT', 'CURRENCY', 'DATE', 'TIME', 'DATE_TIME', 'SCIENTIFIC']),
              pattern: z.string().optional().describe('Format pattern (e.g. "#,##0.00", "yyyy-mm-dd")'),
            }).optional().describe('Number format'),
          }).describe('Formatting options to apply'),
        },
        handler: async ({ spreadsheet_id, sheet_name, range, format }, accessToken) => {
          const { label, grid } = await resolveGridRange(spreadsheet_id, sheet_name, range, accessToken);

          const cellFormat: any = {};
          const fields: string[] = [];

          if (format.backgroundColor !== undefined) {
            const parsed = parseColor(format.backgroundColor);
            if (parsed) {
              cellFormat.backgroundColor = parsed;
              fields.push('userEnteredFormat.backgroundColor');
            }
          }
          if (format.textFormat) {
            const tf = { ...format.textFormat };
            if (tf.foregroundColor !== undefined) {
              const parsed = parseColor(tf.foregroundColor);
              if (parsed) tf.foregroundColor = parsed;
              else delete tf.foregroundColor;
            }
            cellFormat.textFormat = tf;
            fields.push('userEnteredFormat.textFormat');
          }
          if (format.horizontalAlignment) {
            cellFormat.horizontalAlignment = format.horizontalAlignment;
            fields.push('userEnteredFormat.horizontalAlignment');
          }
          if (format.verticalAlignment) {
            cellFormat.verticalAlignment = format.verticalAlignment;
            fields.push('userEnteredFormat.verticalAlignment');
          }
          if (format.wrapStrategy) {
            cellFormat.wrapStrategy = format.wrapStrategy;
            fields.push('userEnteredFormat.wrapStrategy');
          }
          if (format.numberFormat) {
            cellFormat.numberFormat = format.numberFormat;
            fields.push('userEnteredFormat.numberFormat');
          }

          if (fields.length === 0) {
            throw new Error('format must include at least one of: backgroundColor, textFormat, horizontalAlignment, verticalAlignment, wrapStrategy, numberFormat');
          }

          await applyBatchUpdate(spreadsheet_id, [{
            repeatCell: { range: grid, cell: { userEnteredFormat: cellFormat }, fields: fields.join(',') },
          }], accessToken);

          return toolResponse({
            id: spreadsheet_id,
            message: `Formatting applied to ${label}`,
          });
        },
      }),

      copy_formatting: editTool({
        description: 'Copy the formatting of one range onto another, like Paste special > Format only: colors, fonts, borders, alignment and number formats are copied; the target keeps its values, formulas and data validation, and conditional formatting rules are not included. A source containing merged cells is refused, because Google would merge the target too, which can erase values there; a merged target is unmerged. Both ranges are bounded bare A1 ranges in the same spreadsheet, on the same tab or different ones. A target larger than the source repeats the source pattern when its height and width are multiples of the source\'s (e.g. one formatted row onto a hundred rows). A target smaller than the source, such as a single cell, still receives the whole source block, anchored at its top-left cell; a paste that would run past the edge of the target tab is refused.',
        outputSchema: idAndMessage,
        schema: copyFormattingInputs,
        handler: async ({ spreadsheet_id, source_sheet_name, source_range, target_sheet_name, target_range }, accessToken) => {
          const { sheets = [] } = await readTabs<{ sheets?: Array<RawSheet & { merges?: GridRange[] }> }>(spreadsheet_id, { sheets: 'merges' }, accessToken);
          const tabs = sheets.map((s) => toTab(s.properties));
          const source = rangeTarget(assertBareA1Range(source_range, 'source_range', 'source_sheet_name'), findGridTab(tabs, source_sheet_name), 'source_range');
          const target = rangeTarget(assertBareA1Range(target_range, 'target_range', 'target_sheet_name'), findGridTab(tabs, target_sheet_name ?? source_sheet_name), 'target_range');
          assertPasteFits(source, target);
          assertNoMerges(source, sheets.find((s) => s.properties.sheetId === source.tab.sheetId)?.merges ?? []);
          await applyBatchUpdate(spreadsheet_id, [{
            copyPaste: {
              source: source.grid,
              destination: target.grid,
              pasteType: 'PASTE_FORMAT',
              pasteOrientation: 'NORMAL',
            },
          }], accessToken);
          return toolResponse({
            id: spreadsheet_id,
            message: `Formatting copied from ${source.label} to ${target.label}`,
          });
        },
      }),

      clear_formatting: editTool({
        description: 'Clear all formatting from a range, resetting cells to default appearance. Pass `range` as a bounded bare A1 range — either "A1" or "A1:C3". Whole-column ("A:C") and whole-row ("1:3") forms are not supported. Do NOT include a sheet prefix; use the `sheet_name` argument for that. Cell values are preserved. Use clear_values to clear cell contents instead.',
        destructiveHint: true,
        outputSchema: idAndMessage,
        schema: {
          spreadsheet_id: spreadsheetIdSchema,
          sheet_name: sheetNameSchema,
          range: boundedRangeSchema,
        },
        handler: async ({ spreadsheet_id, sheet_name, range }, accessToken) => {
          const { label, grid } = await resolveGridRange(spreadsheet_id, sheet_name, range, accessToken);

          await applyBatchUpdate(spreadsheet_id, [{
            repeatCell: { range: grid, cell: { userEnteredFormat: {} }, fields: 'userEnteredFormat' },
          }], accessToken);

          return toolResponse({
            id: spreadsheet_id,
            message: `Formatting cleared from ${label}`,
          });
        },
      }),
};
