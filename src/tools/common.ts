/**
 * Pieces every tool that edits a native spreadsheet shares: the input
 * fragments it is addressed by and the wrapper that gives it a token.
 */

import { z } from 'zod';
import { withGoogleAuth } from '../auth.js';
import { wrapHandler } from '../lib/errors.js';
import { nativeOnly } from '../lib/office.js';

export const SPREADSHEETS_SCOPE = 'https://www.googleapis.com/auth/spreadsheets';

export const spreadsheetIdSchema = z.string().describe('Google Sheets spreadsheet ID');
export const sheetNameSchema = z.string().describe('Name of the sheet tab');
export const boundedRangeSchema = z.string()
  .describe('Bounded A1 range: "A1" or "A1:C3". Whole-column/whole-row forms are not supported.');

export const idAndMessage = { id: z.string(), message: z.string() };

/**
 * A handler that writes through the Sheets API: it needs the spreadsheets
 * scope, reports failures as tool errors, and refuses an uploaded .xlsx with
 * a pointer to convert_to_google_sheet.
 */
export function nativeEdit(handler: (args: any, accessToken: string) => Promise<unknown>) {
  return withGoogleAuth(SPREADSHEETS_SCOPE, wrapHandler(nativeOnly(
    (args: any, context: { accessToken: string }) => handler(args, context.accessToken),
  )));
}
