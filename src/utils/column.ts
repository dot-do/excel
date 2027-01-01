/**
 * Column Utilities
 *
 * Utilities for converting between column letters and indices.
 */

/**
 * Convert column letter(s) to 0-based index
 * A=0, B=1, ..., Z=25, AA=26, AB=27, ...
 */
export function colToIndex(col: string): number {
  if (!col || col.length === 0) {
    throw new Error('Column name cannot be empty')
  }

  const upper = col.toUpperCase()

  // Validate: must be only letters
  if (!/^[A-Z]+$/.test(upper)) {
    throw new Error(`Invalid column name: ${col}`)
  }

  let index = 0
  for (let i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64)
  }

  return index - 1 // Convert to 0-based
}

/**
 * Convert 0-based index to column letter(s)
 */
export function indexToCol(index: number): string {
  if (index < 0) {
    throw new Error('Column index cannot be negative')
  }

  let col = ''
  let n = index + 1 // Convert to 1-based for calculation

  while (n > 0) {
    const remainder = (n - 1) % 26
    col = String.fromCharCode(65 + remainder) + col
    n = Math.floor((n - 1) / 26)
  }

  return col
}
