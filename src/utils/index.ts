/**
 * Utils Module
 *
 * Centralized utilities, constants, and error classes for excel.do
 */

// Column conversion utilities
export { colToIndex, indexToCol } from './column'

// Cell ID generation
export { getCellId } from './cell-id'

// Error classes
export {
  NotImplementedError,
  NotFoundError,
  TransactionError,
  ConflictError,
  PathNotFoundError,
  InvalidPathError,
} from './errors'

// Constants
export { MAX_ROW, MAX_COL, MAX_COL_INDEX, ERROR_VALUES } from './constants'
