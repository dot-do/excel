/**
 * Excel Constants
 *
 * Centralized definitions for Excel-related constants used throughout the library.
 */

import type { CellErrorValue } from '../types'

/**
 * Maximum row number in Excel
 *
 * Excel supports rows 1 through 1,048,576 (2^20 rows).
 * This is the upper limit for row numbers in modern Excel versions.
 */
export const MAX_ROW = 1048576

/**
 * Maximum column index in Excel
 *
 * Excel supports columns A through XFD, where XFD is column index 16383 (0-based).
 * This represents 16,384 total columns (2^14 columns).
 */
export const MAX_COL = 16383

/**
 * Maximum column index (alias for backwards compatibility)
 *
 * @deprecated Use MAX_COL instead
 */
export const MAX_COL_INDEX = 16383

/**
 * All valid Excel error values
 *
 * These are the standard error values that can appear in Excel cells:
 * - #NULL! - Intersection of two ranges that don't intersect
 * - #DIV/0! - Division by zero
 * - #VALUE! - Wrong type of argument in a function
 * - #REF! - Invalid cell reference
 * - #NAME? - Unrecognized formula name
 * - #NUM! - Invalid numeric value
 * - #N/A - Value not available
 * - #GETTING_DATA - Data is being retrieved (modern Excel)
 * - #SPILL! - Spill range isn't blank (dynamic arrays)
 * - #CALC! - Calculation error (modern Excel)
 */
export const ERROR_VALUES: CellErrorValue[] = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
]
