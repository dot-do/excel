/**
 * Centralized Error Classes for excel.do
 *
 * This file consolidates all custom error classes used across the project.
 * Each error class extends Error and sets this.name properly for better
 * error identification and debugging.
 */

// ============================================================================
// Formula Parser Errors
// ============================================================================

/**
 * Error thrown when a function is not yet implemented
 */
export class NotImplementedError extends Error {
  constructor(functionName: string) {
    super(`${functionName} is not yet implemented`)
    this.name = 'NotImplementedError'
  }
}

// ============================================================================
// Storage Layer Errors
// ============================================================================

/**
 * Error thrown when a resource is not found
 */
export class NotFoundError extends Error {
  constructor(resource: string, id: string) {
    super(`${resource} not found: ${id}`)
    this.name = 'NotFoundError'
  }
}

/**
 * Error thrown during transaction failures
 */
export class TransactionError extends Error {
  constructor(message: string, public readonly cause?: Error) {
    super(message)
    this.name = 'TransactionError'
  }
}

/**
 * Conflict error thrown when optimistic lock fails
 */
export class ConflictError extends Error {
  constructor(
    message: string,
    public readonly collection: string,
    public readonly id: string,
    public readonly expectedVersion: number,
    public readonly actualVersion: number,
    public readonly operation?: 'write' | 'delete'
  ) {
    super(message)
    this.name = 'ConflictError'
  }
}

// ============================================================================
// Database Path Storage Errors
// ============================================================================

/**
 * Error thrown when a path is not found
 */
export class PathNotFoundError extends Error {
  constructor(public readonly path: string) {
    super(`Path not found: ${path}`)
    this.name = 'PathNotFoundError'
  }
}

/**
 * Error thrown when a path is invalid
 */
export class InvalidPathError extends Error {
  constructor(public readonly path: string, reason?: string) {
    super(`Invalid path: ${path}${reason ? ` - ${reason}` : ''}`)
    this.name = 'InvalidPathError'
  }
}
