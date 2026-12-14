/**
 * Tools that change a spreadsheet's tabs rather than their cells. Each is a
 * single `batchUpdate` request, so all are native-only.
 */

import { z } from 'zod';
import { toolResponse } from '../lib/errors.js';
import { findTab, listTabs, type Tab } from '../lib/tabs.js';
import { applyBatchUpdate } from '../lib/batch.js';
import { editTool, hasVisibleCharacter, spreadsheetIdSchema, idAndMessage } from './common.js';

const positionSchema = z.coerce.number().int().min(1);

const tabNameSchema = z.string().min(1).max(100).refine(hasVisibleCharacter, 'must contain a visible character');

function assertPosition(position: number, last: number): void {
  if (position > last) throw new Error(`position ${position} is past the end; the highest is ${last}`);
}

/** Google folds dotted İ and dotless ı with I and i when comparing tab names, but keeps ß apart from ss. */
const foldName = (name: string) => name.replace(/[İı]/g, 'i').toLowerCase();

/**
 * Tab names are unique ignoring case, and Google's answer to a taken one is a
 * bare 400. `self` is the tab being renamed, which may change only its case.
 */
function assertNameFree(tabs: Tab[], name: string, self?: Tab): void {
  const folded = foldName(name);
  const taken = tabs.find((t) => t !== self && foldName(t.title) === folded);
  if (taken) throw new Error(`A tab named "${taken.title}" already exists`);
}

const duplicateSheetInputs = {
  spreadsheet_id: spreadsheetIdSchema,
  sheet_name: z.string().describe('Name of the tab to copy'),
  new_name: tabNameSchema.optional().describe('Name for the copy (defaults to "Copy of <original>")'),
  position: positionSchema.optional().describe('1-based position for the copy; defaults to right after the original'),
};

const updateSheetInputs = {
  spreadsheet_id: spreadsheetIdSchema,
  sheet_name: z.string().describe('Current name of the tab'),
  new_name: tabNameSchema.optional().describe('New name for the tab'),
  position: positionSchema.optional().describe('1-based position the tab should end up at'),
};

export const structureTools = {
      duplicate_sheet: editTool({
        description: 'Copy a sheet tab within the same spreadsheet, including its values, formulas, formatting, charts, basic filter and filter views (with new ids). The copy goes right after the original unless `position` (1-based) says otherwise. Use copy_spreadsheet to copy a whole file instead.',
        outputSchema: {
          id: z.string(),
          sheetTitle: z.string().describe('Name of the new tab, as assigned by Google when new_name is omitted'),
          message: z.string(),
        },
        schema: duplicateSheetInputs,
        handler: async ({ spreadsheet_id, sheet_name, new_name, position }, accessToken) => {
          const tabs = await listTabs(spreadsheet_id, accessToken);
          const source = findTab(tabs, sheet_name);
          if (position !== undefined) assertPosition(position, tabs.length + 1);
          if (new_name !== undefined) assertNameFree(tabs, new_name);
          const insertSheetIndex = position !== undefined ? position - 1 : source.index + 1;
          const [reply] = await applyBatchUpdate<{ duplicateSheet?: { properties?: { title?: string } } }>(
            spreadsheet_id,
            [{
              duplicateSheet: {
                sourceSheetId: source.sheetId,
                insertSheetIndex,
                ...(new_name && { newSheetName: new_name }),
              },
            }],
            accessToken,
          );
          const sheetTitle = reply?.duplicateSheet?.properties?.title;
          if (!sheetTitle) throw new Error('Google duplicated the tab but returned no title for it');
          return toolResponse({
            id: spreadsheet_id,
            sheetTitle,
            message: `Sheet tab "${sheet_name}" duplicated as "${sheetTitle}" at position ${insertSheetIndex + 1} of ${tabs.length + 1}`,
          });
        },
      }),

      update_sheet: editTool({
        description: 'Rename a sheet tab and/or move it in the tab bar. `position` is 1-based: 1 makes it the first tab, and the number of tabs makes it the last; the other tabs shift to make room. Contents are unaffected, and formulas that reference the tab follow a rename. get_metadata lists the tabs in their current order.',
        outputSchema: idAndMessage,
        schema: updateSheetInputs,
        handler: async ({ spreadsheet_id, sheet_name, new_name, position }, accessToken) => {
          if (new_name === undefined && position === undefined) {
            throw new Error('Pass new_name, position, or both');
          }
          const tabs = await listTabs(spreadsheet_id, accessToken);
          const tab = findTab(tabs, sheet_name);
          if (position !== undefined) assertPosition(position, tabs.length);
          if (new_name !== undefined) assertNameFree(tabs, new_name, tab);
          const target = position === undefined ? tab.index : position - 1;
          const patch = {
            ...(new_name !== undefined && new_name !== tab.title && { title: new_name }),
            // Google reads the index against the order before the move, so a
            // tab moving right must name the slot after the one it lands in
            ...(target !== tab.index && { index: target > tab.index ? target + 1 : target }),
          };
          const changed = Object.keys(patch);
          const where = `position ${target + 1} of ${tabs.length}`;
          if (changed.length === 0) {
            return toolResponse({ id: spreadsheet_id, message: `Nothing to change: "${sheet_name}" is already at ${where}` });
          }
          await applyBatchUpdate(spreadsheet_id, [{
            updateSheetProperties: { properties: { sheetId: tab.sheetId, ...patch }, fields: changed.join(',') },
          }], accessToken);
          return toolResponse({
            id: spreadsheet_id,
            message: 'title' in patch
              ? `Sheet tab "${sheet_name}" renamed to "${new_name}", at ${where}`
              : `Sheet tab "${sheet_name}" moved to ${where}`,
          });
        },
      }),
};
