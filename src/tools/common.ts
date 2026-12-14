/**
 * Pieces every tool that edits a native spreadsheet shares: the input
 * fragments it is addressed by and the wrapper that gives it a token.
 */

import { z } from 'zod';
import { withGoogleAuth } from '../auth.js';
import { wrapHandler } from '../lib/errors.js';
import { nativeOnly } from '../lib/office.js';

export const SPREADSHEETS_SCOPE = 'https://www.googleapis.com/auth/spreadsheets';

export const spreadsheetIdSchema = z.string().min(1).describe('Google Sheets spreadsheet ID');
export const sheetNameSchema = z.string().describe('Name of the sheet tab');
export const boundedRangeSchema = z.string()
  .describe('Bounded A1 range: "A1" or "A1:C3". Whole-column/whole-row forms are not supported.');

/** Google accepts a name of only spaces or zero-width characters, which then cannot be seen. */
export const hasVisibleCharacter = (name: string) => /[^\s\u200B-\u200D\u2060\uFEFF]/.test(name);

export const idAndMessage = { id: z.string(), message: z.string() };

/**
 * A handler that writes through the Sheets API: it needs the spreadsheets
 * scope, reports failures as tool errors, and refuses an uploaded .xlsx with
 * a pointer to convert_to_google_sheet.
 */
function nativeEdit(handler: (args: any, accessToken: string) => Promise<unknown>) {
  return withGoogleAuth(SPREADSHEETS_SCOPE, wrapHandler(nativeOnly(
    (args: any, context: { accessToken: string }) => handler(args, context.accessToken),
  )));
}

/**
 * A native-edit tool whose handler args are inferred from its own input
 * schema, so the two cannot drift apart.
 */
export function editTool<S extends z.ZodRawShape, O extends z.ZodRawShape>(tool: {
  description: string;
  destructiveHint?: boolean;
  outputSchema: O;
  schema: S;
  handler: (args: z.infer<z.ZodObject<S>>, accessToken: string) => Promise<unknown>;
}) {
  return { ...tool, handler: nativeEdit(tool.handler) };
}
