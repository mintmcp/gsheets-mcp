/**
 * A1-notation parsing and validation helpers.
 */

export function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

/**
 * Convert a column letter (e.g. "A", "B", "AA", "AZ") to a 0-based index.
 */
export function columnLetterToIndex(letter: string): number {
  let index = 0;
  const upper = letter.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64);
  }
  return index - 1;
}

/**
 * Convert a 0-based column index to A1 letters ("A", "Z", "AA").
 */
export function columnIndexToLetter(index: number): string {
  if (!Number.isInteger(index) || index < 0) {
    throw new Error(`column index must be a non-negative integer, got ${index}`);
  }
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const remainder = (n - 1) % 26;
    out = String.fromCharCode(65 + remainder) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * Every range this server emits goes through here, so the off-by-one lives in
 * one place.
 */
export function a1Range(
  startColumn: number,
  startRow: number,
  endColumn: number,
  endRow: number,
): string {
  return `${columnIndexToLetter(startColumn)}${startRow}`
    + `:${columnIndexToLetter(endColumn)}${endRow}`;
}

export interface GridRangeBounds {
  startRowIndex: number;
  endRowIndex: number;
  startColumnIndex: number;
  endColumnIndex: number;
}

/**
 * Render a GridRange back to bare A1. The inverse of `parseA1Range`, used to
 * report chart source ranges in the notation callers pass them in.
 *
 * GridRange end indices are exclusive, so an unbounded side (Google omits the
 * key for "to the end of the sheet") has no A1 spelling and is rejected rather
 * than guessed at.
 */
export function gridRangeToA1(range: Partial<GridRangeBounds>): string {
  const { startRowIndex, endRowIndex, startColumnIndex, endColumnIndex } = range;
  if (
    startRowIndex === undefined || endRowIndex === undefined
    || startColumnIndex === undefined || endColumnIndex === undefined
  ) {
    throw new Error('gridRangeToA1 requires a fully bounded range');
  }
  return a1Range(startColumnIndex, startRowIndex + 1, endColumnIndex - 1, endRowIndex);
}

/** Columns a range spans: 0-based, end exclusive. */
export type ColumnBounds = Pick<GridRangeBounds, 'startColumnIndex' | 'endColumnIndex'>;

export interface GridSize {
  rowCount?: number;
  columnCount?: number;
}

/**
 * A range open on both far sides has no A1 form unless it starts at A1 (the
 * whole tab), so one that starts mid-sheet is closed at the tab's edge.
 */
export function closeAtGridEdge<R extends Partial<GridRangeBounds>>(range: R, size: GridSize | undefined): R {
  const openBothWays = range.endRowIndex === undefined && range.endColumnIndex === undefined;
  const midSheet = (range.startRowIndex ?? 0) > 0 || (range.startColumnIndex ?? 0) > 0;
  return openBothWays && midSheet && size
    ? { ...range, endRowIndex: size.rowCount, endColumnIndex: size.columnCount }
    : range;
}

/**
 * How a filter's range reads in A1, or undefined when it covers the whole tab.
 * Google reports a whole-tab filter bounded by the tab's size at read time.
 */
export function describeFilterRange(range: Partial<GridRangeBounds>, size: GridSize | undefined): string | undefined {
  const wholeGrid = size !== undefined
    && (range.startRowIndex ?? 0) === 0 && (range.startColumnIndex ?? 0) === 0
    && range.endRowIndex === size.rowCount && range.endColumnIndex === size.columnCount;
  return wholeGrid ? undefined : describeGridRange(closeAtGridEdge(range, size));
}

/**
 * Render a GridRange that may be open on its far side, as Google reports
 * filters and named ranges. Whole rows and whole columns take their A1 forms
 * ("1:3", "A:C"); a range that starts mid-sheet and runs to the edge keeps its
 * start cell ("B2:D", "B2:3"). A missing start index means 0, and a range open
 * on both far sides renders as undefined.
 */
export function describeGridRange(range: Partial<GridRangeBounds>): string | undefined {
  const { startRowIndex = 0, endRowIndex, startColumnIndex = 0, endColumnIndex } = range;
  const startColumn = columnIndexToLetter(startColumnIndex);
  if (endRowIndex !== undefined && endColumnIndex !== undefined) {
    return a1Range(startColumnIndex, startRowIndex + 1, endColumnIndex - 1, endRowIndex);
  }
  if (endColumnIndex !== undefined) {
    const endColumn = columnIndexToLetter(endColumnIndex - 1);
    return startRowIndex === 0 ? `${startColumn}:${endColumn}` : `${startColumn}${startRowIndex + 1}:${endColumn}`;
  }
  if (endRowIndex !== undefined) {
    return startColumnIndex === 0 ? `${startRowIndex + 1}:${endRowIndex}` : `${startColumn}${startRowIndex + 1}:${endRowIndex}`;
  }
  return undefined;
}

/**
 * Validate that a user-supplied range string is a bounded bare A1 range
 * (no sheet prefix), with both endpoints fully specified (column letters
 * AND row digits) and not reversed. Returns the trimmed value.
 *
 * Accepts: "A1" or "A1:C3". Rejects sheet-qualified strings, open-ended
 * whole-column / whole-row ranges, row 0, and reversed endpoints.
 */
export function assertBareA1Range(range: unknown, paramName = 'range', sheetParam: string | null = 'sheet_name'): string {
  if (typeof range !== 'string') {
    throw new Error(`${paramName} must be a string in A1 notation (e.g. "A1:C3")`);
  }
  const trimmed = range.trim();
  if (trimmed.length === 0) {
    throw new Error(`${paramName} must be a non-empty A1 string (e.g. "A1:C3")`);
  }
  if (trimmed.includes('!')) {
    throw new Error(
      `${paramName} must be a bare A1 range like "A1:C3" — do not include a sheet prefix.${sheetParam ? ` Pass the sheet name via the ${sheetParam} argument instead.` : ''}`,
    );
  }
  const match = trimmed.match(/^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/);
  if (!match) {
    throw new Error(
      `${paramName} "${range}" is not a bounded A1 range. Use "A1" for a single cell or "A1:C3" for a range; whole-column ("A:C") and whole-row ("1:3") forms are not supported.`,
    );
  }
  const startRow = parseInt(match[2], 10);
  if (startRow < 1) {
    throw new Error(`${paramName} "${range}" has invalid row 0; A1 rows are 1-indexed.`);
  }
  if (match[3] && match[4]) {
    const endRow = parseInt(match[4], 10);
    if (endRow < 1) {
      throw new Error(`${paramName} "${range}" has invalid row 0; A1 rows are 1-indexed.`);
    }
    const startCol = columnLetterToIndex(match[1]);
    const endCol = columnLetterToIndex(match[3]);
    if (endRow < startRow || endCol < startCol) {
      throw new Error(
        `${paramName} "${range}" has reversed endpoints; the second cell must be at or after the first (e.g. "A1:C3", not "C3:A1").`,
      );
    }
  }
  return trimmed;
}

/**
 * Validate that the input is a single A1 cell (no range, no sheet prefix).
 */
export function assertSingleCell(cell: unknown, paramName = 'cell'): string {
  if (typeof cell !== 'string') {
    throw new Error(`${paramName} must be a single cell in A1 notation (e.g. "B3")`);
  }
  if (cell.includes(':')) {
    throw new Error(`${paramName} must be a single cell in A1 notation (e.g. "B3"), not a range. Use update_range for ranges.`);
  }
  if (!/^[A-Za-z]+\d+$/.test(cell)) {
    throw new Error(`Invalid A1 cell: ${cell}`);
  }
  return cell;
}

/**
 * Parse an A1-style range (e.g. "A1:C3", "B2", "A1") into grid indices.
 * Returns 0-based indices suitable for GridRange.
 */
export function parseA1Range(range: string): {
  startRowIndex: number;
  endRowIndex: number;
  startColumnIndex: number;
  endColumnIndex: number;
} {
  const match = range.match(/^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/);
  if (!match) {
    throw new Error(`Invalid A1 range: ${range}`);
  }

  const startCol = columnLetterToIndex(match[1]);
  const startRow = parseInt(match[2], 10) - 1;
  const endCol = match[3] ? columnLetterToIndex(match[3]) : startCol;
  const endRow = match[4] ? parseInt(match[4], 10) - 1 : startRow;

  return {
    startRowIndex: startRow,
    endRowIndex: endRow + 1,
    startColumnIndex: startCol,
    endColumnIndex: endCol + 1,
  };
}
