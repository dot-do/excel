/**
 * Cell ID Utility
 *
 * Provides utility functions for generating cell identifiers.
 */

/**
 * Generate a cell ID from sheet, column, and row
 *
 * Creates a unique identifier for a cell in the format:
 * - `SheetName!A1` for simple sheet names
 * - `'Sheet Name'!A1` for sheet names with spaces or special characters
 *
 * Sheet names containing spaces or single quotes are automatically quoted,
 * with single quotes escaped by doubling them (Excel standard).
 *
 * @param sheet - The sheet name
 * @param col - The column letter(s) (e.g., 'A', 'Z', 'AA')
 * @param row - The row number (1-based)
 * @returns A formatted cell ID string
 *
 * @example
 * ```ts
 * getCellId('Sheet1', 'A', 1) // => 'Sheet1!A1'
 * getCellId('My Sheet', 'B', 2) // => "'My Sheet'!B2"
 * getCellId("John's Sheet", 'C', 3) // => "'John''s Sheet'!C3"
 * ```
 */
export function getCellId(sheet: string, col: string, row: number): string {
  // Check if sheet name needs quoting
  const needsQuotes = /[\s']/.test(sheet)

  if (needsQuotes) {
    // Escape single quotes by doubling them
    const escapedSheet = sheet.replace(/'/g, "''")
    return `'${escapedSheet}'!${col}${row}`
  }

  return `${sheet}!${col}${row}`
}
