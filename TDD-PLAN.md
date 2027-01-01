# excel.do TDD Implementation Plan

## Overview

This document outlines the complete TDD (Test-Driven Development) plan for excel.do, organized by RED, GREEN, and REFACTOR phases. Based on a comprehensive analysis of the codebase, 968 tests are currently passing, but several key features remain as stubs.

**Current State:**
- 968 tests passing (100% pass rate)
- ~21,500 lines of code
- Formula tokenization/parsing: COMPLETE
- Formula evaluation: NOT IMPLEMENTED (critical gap)
- Storage backends: PARTIALLY IMPLEMENTED
- Code duplication: EXISTS (needs refactoring)

---

## Phase 1: REFACTOR - Code Quality & Deduplication

**Priority: HIGH** - These refactors eliminate technical debt and simplify future development.

### 1.1 Create Shared Utilities Module

**Files to create:**
- `src/utils/column.ts` - Column conversion utilities
- `src/utils/cell-id.ts` - Cell ID generation
- `src/utils/errors.ts` - Centralized error classes
- `src/utils/constants.ts` - Shared constants
- `src/utils/index.ts` - Barrel exports

**Duplicates to eliminate:**

| Function | Current Locations | Keep In |
|----------|-------------------|---------|
| `colToIndex()` | `cell/address.ts:25`, `export/xlsx.ts:101`, `storage/mongo.ts:139` | `utils/column.ts` |
| `indexToCol()` | `cell/address.ts:48`, `export/xlsx.ts:113` | `utils/column.ts` |
| `getCellId()` | `cell/cell.ts:90`, `import/xlsx.ts:145` | `utils/cell-id.ts` |
| `NotImplementedError` | `formula/parser.ts:28`, `storage/mongo.ts:36` | `utils/errors.ts` |
| `MAX_ROW` | `cell/cell.ts:34`, `cell/address.ts` | `utils/constants.ts` |
| `MAX_COL` | `cell/cell.ts:37`, `cell/address.ts` | `utils/constants.ts` |

**Tasks:**
```
[ ] Create src/utils/column.ts with colToIndex, indexToCol
[ ] Create src/utils/cell-id.ts with getCellId
[ ] Create src/utils/errors.ts with all error classes
[ ] Create src/utils/constants.ts with MAX_ROW, MAX_COL, ERROR_VALUES
[ ] Create src/utils/index.ts barrel export
[ ] Update cell/address.ts to re-export from utils
[ ] Update cell/cell.ts to import from utils
[ ] Update export/xlsx.ts to import from utils (remove local functions)
[ ] Update import/xlsx.ts to import from utils (remove local getCellId)
[ ] Update storage/mongo.ts to import from utils (remove local colToIndex)
[ ] Update formula/parser.ts to import NotImplementedError from utils
[ ] Run all tests to verify no regressions
```

### 1.2 Fix Type Safety Issues

**Files with `any` types to fix:**

| File | Line | Current | Fix |
|------|------|---------|-----|
| `export/xlsx.ts` | 218 | `function convertFormat(format: CellFormat): any` | Return `SheetJSStyle \| undefined` |
| `export/xlsx.ts` | 219 | `const style: any = {}` | Type as `SheetJSStyle` |

**Tasks:**
```
[ ] Create interface SheetJSStyle in export/xlsx.ts or types
[ ] Update convertFormat return type
[ ] Update style variable type
[ ] Run typecheck to verify
```

### 1.3 Add Range Expansion Safeguards

**File:** `src/cell/address.ts`

**Issue:** `expandRange('A1:XFD1048576')` could create 16M+ strings causing memory exhaustion.

**Tasks:**
```
[ ] Add maxCells parameter to expandRange() with default 100,000
[ ] Throw error if range exceeds maxCells
[ ] Add tests for the safeguard
```

---

## Phase 2: RED - Missing Core Features

These are features where tests need to be written (or already exist as stubs) that will initially FAIL.

### 2.1 Formula Evaluation Engine (CRITICAL)

**Status:** Tokenization and AST parsing complete. Evaluation NOT IMPLEMENTED.

**Current State:**
- `tokenize()` - WORKING (176 tests)
- `parse()` - WORKING (produces AST)
- `evaluate()` - DOES NOT EXIST
- Formula functions (SUM, IF, VLOOKUP, etc.) - DO NOT EXIST

**RED Phase Tests to Write:**

```typescript
// src/formula/evaluator.test.ts

describe('Formula Evaluator', () => {
  describe('evaluate()', () => {
    // Basic arithmetic
    it('should evaluate numeric literal', () => {
      expect(evaluate('=42')).toBe(42)
    })

    it('should evaluate addition', () => {
      expect(evaluate('=1+2')).toBe(3)
    })

    it('should evaluate subtraction', () => {
      expect(evaluate('=5-3')).toBe(2)
    })

    it('should evaluate multiplication', () => {
      expect(evaluate('=3*4')).toBe(12)
    })

    it('should evaluate division', () => {
      expect(evaluate('=10/2')).toBe(5)
    })

    it('should evaluate power', () => {
      expect(evaluate('=2^3')).toBe(8)
    })

    it('should respect operator precedence', () => {
      expect(evaluate('=2+3*4')).toBe(14)
    })

    it('should handle parentheses', () => {
      expect(evaluate('=(2+3)*4')).toBe(20)
    })

    // String operations
    it('should evaluate string concatenation', () => {
      expect(evaluate('="Hello"&" "&"World"')).toBe('Hello World')
    })

    // Comparisons
    it('should evaluate equality', () => {
      expect(evaluate('=1=1')).toBe(true)
      expect(evaluate('=1=2')).toBe(false)
    })

    it('should evaluate inequality', () => {
      expect(evaluate('=1<>2')).toBe(true)
    })

    // Cell references (with context)
    it('should resolve cell reference', () => {
      const context = { A1: 42 }
      expect(evaluate('=A1', context)).toBe(42)
    })

    it('should resolve range and sum', () => {
      const context = { A1: 1, A2: 2, A3: 3 }
      expect(evaluate('=SUM(A1:A3)', context)).toBe(6)
    })

    // Error handling
    it('should return #DIV/0! for division by zero', () => {
      expect(evaluate('=1/0')).toBe('#DIV/0!')
    })

    it('should return #VALUE! for type mismatch', () => {
      expect(evaluate('="hello"+1')).toBe('#VALUE!')
    })

    it('should return #REF! for invalid reference', () => {
      expect(evaluate('=A1', {})).toBe('#REF!')
    })
  })
})

describe('Excel Functions', () => {
  // Math functions
  describe('SUM', () => {
    it('should sum numbers', () => {
      expect(evaluateFunction('SUM', [1, 2, 3])).toBe(6)
    })

    it('should sum range', () => {
      const ctx = { A1: 1, A2: 2, A3: 3 }
      expect(evaluate('=SUM(A1:A3)', ctx)).toBe(6)
    })

    it('should ignore non-numeric values', () => {
      expect(evaluateFunction('SUM', [1, 'hello', 2])).toBe(3)
    })
  })

  describe('AVERAGE', () => {
    it('should calculate average', () => {
      expect(evaluateFunction('AVERAGE', [1, 2, 3, 4, 5])).toBe(3)
    })
  })

  describe('COUNT', () => {
    it('should count numbers', () => {
      expect(evaluateFunction('COUNT', [1, 'a', 2, null, 3])).toBe(3)
    })
  })

  describe('COUNTA', () => {
    it('should count non-empty values', () => {
      expect(evaluateFunction('COUNTA', [1, 'a', null, 3])).toBe(3)
    })
  })

  describe('MAX', () => {
    it('should return maximum', () => {
      expect(evaluateFunction('MAX', [1, 5, 3])).toBe(5)
    })
  })

  describe('MIN', () => {
    it('should return minimum', () => {
      expect(evaluateFunction('MIN', [1, 5, 3])).toBe(1)
    })
  })

  // Logical functions
  describe('IF', () => {
    it('should return true_value when condition is true', () => {
      expect(evaluateFunction('IF', [true, 'yes', 'no'])).toBe('yes')
    })

    it('should return false_value when condition is false', () => {
      expect(evaluateFunction('IF', [false, 'yes', 'no'])).toBe('no')
    })
  })

  describe('AND', () => {
    it('should return true when all arguments are true', () => {
      expect(evaluateFunction('AND', [true, true, true])).toBe(true)
    })

    it('should return false when any argument is false', () => {
      expect(evaluateFunction('AND', [true, false, true])).toBe(false)
    })
  })

  describe('OR', () => {
    it('should return true when any argument is true', () => {
      expect(evaluateFunction('OR', [false, true, false])).toBe(true)
    })

    it('should return false when all arguments are false', () => {
      expect(evaluateFunction('OR', [false, false])).toBe(false)
    })
  })

  describe('NOT', () => {
    it('should negate boolean', () => {
      expect(evaluateFunction('NOT', [true])).toBe(false)
      expect(evaluateFunction('NOT', [false])).toBe(true)
    })
  })

  // Text functions
  describe('CONCATENATE', () => {
    it('should join strings', () => {
      expect(evaluateFunction('CONCATENATE', ['A', 'B', 'C'])).toBe('ABC')
    })
  })

  describe('LEN', () => {
    it('should return string length', () => {
      expect(evaluateFunction('LEN', ['hello'])).toBe(5)
    })
  })

  describe('LEFT', () => {
    it('should return leftmost characters', () => {
      expect(evaluateFunction('LEFT', ['hello', 2])).toBe('he')
    })
  })

  describe('RIGHT', () => {
    it('should return rightmost characters', () => {
      expect(evaluateFunction('RIGHT', ['hello', 2])).toBe('lo')
    })
  })

  describe('MID', () => {
    it('should return substring', () => {
      expect(evaluateFunction('MID', ['hello', 2, 3])).toBe('ell')
    })
  })

  describe('UPPER', () => {
    it('should uppercase string', () => {
      expect(evaluateFunction('UPPER', ['hello'])).toBe('HELLO')
    })
  })

  describe('LOWER', () => {
    it('should lowercase string', () => {
      expect(evaluateFunction('LOWER', ['HELLO'])).toBe('hello')
    })
  })

  describe('TRIM', () => {
    it('should trim whitespace', () => {
      expect(evaluateFunction('TRIM', ['  hello  '])).toBe('hello')
    })
  })

  // Lookup functions
  describe('VLOOKUP', () => {
    it('should find value in first column and return from specified column', () => {
      const table = [
        ['A', 1, 'x'],
        ['B', 2, 'y'],
        ['C', 3, 'z'],
      ]
      expect(evaluateFunction('VLOOKUP', ['B', table, 3, false])).toBe('y')
    })

    it('should return #N/A when not found', () => {
      const table = [['A', 1]]
      expect(evaluateFunction('VLOOKUP', ['Z', table, 2, false])).toBe('#N/A')
    })
  })

  describe('HLOOKUP', () => {
    it('should find value in first row and return from specified row', () => {
      const table = [
        ['A', 'B', 'C'],
        [1, 2, 3],
        ['x', 'y', 'z'],
      ]
      expect(evaluateFunction('HLOOKUP', ['B', table, 3, false])).toBe('y')
    })
  })

  describe('INDEX', () => {
    it('should return value at row and column', () => {
      const array = [
        [1, 2, 3],
        [4, 5, 6],
      ]
      expect(evaluateFunction('INDEX', [array, 2, 3])).toBe(6)
    })
  })

  describe('MATCH', () => {
    it('should return position of value', () => {
      expect(evaluateFunction('MATCH', ['B', ['A', 'B', 'C'], 0])).toBe(2)
    })
  })

  // Date functions
  describe('TODAY', () => {
    it('should return current date', () => {
      const result = evaluateFunction('TODAY', [])
      expect(result).toBeInstanceOf(Date)
    })
  })

  describe('NOW', () => {
    it('should return current date and time', () => {
      const result = evaluateFunction('NOW', [])
      expect(result).toBeInstanceOf(Date)
    })
  })

  describe('YEAR', () => {
    it('should extract year from date', () => {
      expect(evaluateFunction('YEAR', [new Date('2024-06-15')])).toBe(2024)
    })
  })

  describe('MONTH', () => {
    it('should extract month from date', () => {
      expect(evaluateFunction('MONTH', [new Date('2024-06-15')])).toBe(6)
    })
  })

  describe('DAY', () => {
    it('should extract day from date', () => {
      expect(evaluateFunction('DAY', [new Date('2024-06-15')])).toBe(15)
    })
  })

  // Math functions
  describe('ABS', () => {
    it('should return absolute value', () => {
      expect(evaluateFunction('ABS', [-5])).toBe(5)
    })
  })

  describe('ROUND', () => {
    it('should round to specified decimals', () => {
      expect(evaluateFunction('ROUND', [3.14159, 2])).toBe(3.14)
    })
  })

  describe('FLOOR', () => {
    it('should round down', () => {
      expect(evaluateFunction('FLOOR', [3.7, 1])).toBe(3)
    })
  })

  describe('CEILING', () => {
    it('should round up', () => {
      expect(evaluateFunction('CEILING', [3.2, 1])).toBe(4)
    })
  })

  describe('SQRT', () => {
    it('should return square root', () => {
      expect(evaluateFunction('SQRT', [16])).toBe(4)
    })
  })

  describe('POWER', () => {
    it('should raise to power', () => {
      expect(evaluateFunction('POWER', [2, 3])).toBe(8)
    })
  })
})
```

**Files to create:**
```
[ ] src/formula/evaluator.ts - Main evaluation engine
[ ] src/formula/evaluator.test.ts - Tests for evaluator
[ ] src/formula/functions/index.ts - Function registry
[ ] src/formula/functions/math.ts - SUM, AVERAGE, COUNT, MAX, MIN, etc.
[ ] src/formula/functions/logical.ts - IF, AND, OR, NOT
[ ] src/formula/functions/text.ts - CONCATENATE, LEN, LEFT, RIGHT, etc.
[ ] src/formula/functions/lookup.ts - VLOOKUP, HLOOKUP, INDEX, MATCH
[ ] src/formula/functions/date.ts - TODAY, NOW, YEAR, MONTH, DAY
[ ] src/formula/functions/math-advanced.ts - ABS, ROUND, FLOOR, CEILING, SQRT
```

### 2.2 RTDBWebSocket Client Implementation

**Status:** Server is implemented. Client is stubbed.

**File:** `src/storage/websocket.ts:661-674`

**Current stubs:**
```typescript
export class RTDBWebSocket {
  async connect(): Promise<void> {
    throw new Error('Not implemented')
  }

  async close(): Promise<void> {
    throw new Error('Not implemented')
  }
}
```

**RED Phase Tests:**
```typescript
describe('RTDBWebSocket Client', () => {
  it('should connect to server', async () => {
    const client = new RTDBWebSocket('ws://localhost:8080')
    await expect(client.connect()).resolves.not.toThrow()
  })

  it('should send hello message on connect', async () => {
    // Test that hello handshake is performed
  })

  it('should receive data updates', async () => {
    // Test subscription to path updates
  })

  it('should send mutations', async () => {
    // Test put/merge/delete operations
  })

  it('should handle reconnection', async () => {
    // Test automatic reconnect on disconnect
  })

  it('should close cleanly', async () => {
    const client = new RTDBWebSocket('ws://localhost:8080')
    await client.connect()
    await expect(client.close()).resolves.not.toThrow()
  })
})
```

### 2.3 RTDB Transaction Protocol

**Status:** Types defined in `rtdb-transaction.test.ts`. Implementation needed.

**File:** `src/storage/rtdb-transaction.test.ts`

**Tests already written (RED):**
- Optimistic locking with version fields
- Atomic read-modify-write operations
- Conflict detection and automatic retry
- Snapshot isolation for consistent reads

**Tasks:**
```
[ ] Review existing tests in rtdb-transaction.test.ts
[ ] Implement IRTDBStorageManager interface
[ ] Add version tracking to documents
[ ] Implement conflict detection
[ ] Implement retry logic
```

### 2.4 Database.do Remote Client

**Status:** PathStore works with InMemoryDatabaseClient. Remote client needed.

**File:** `src/storage/database.ts`

**Tests to write:**
```typescript
describe('RemoteDatabaseClient', () => {
  it('should connect to remote database.do service', async () => {
    const client = createDatabaseClient({
      url: 'https://db.database.do/mydb',
      token: 'api-token',
    })
    await expect(client.get('/test')).resolves.not.toThrow()
  })

  it('should handle authentication', async () => {
    // Test token-based auth
  })

  it('should handle network errors gracefully', async () => {
    // Test retry and error handling
  })
})
```

---

## Phase 3: GREEN - Implementation

### 3.1 Formula Evaluation Engine Implementation

**Order of implementation:**

1. **Basic evaluator structure** (Week 1)
```typescript
// src/formula/evaluator.ts
export interface EvaluationContext {
  cells: Record<string, CellPrimitive>
  sheets?: Record<string, Record<string, CellPrimitive>>
}

export function evaluate(formula: string, context?: EvaluationContext): CellPrimitive | CellErrorValue {
  const result = parse(formula)
  if (result.errors.length > 0) {
    return '#VALUE!'
  }
  return evaluateNode(result.ast.body, context || {})
}

function evaluateNode(node: ASTNode, context: EvaluationContext): CellPrimitive | CellErrorValue {
  switch (node.type) {
    case 'Literal':
      return node.value
    case 'BinaryExpression':
      return evaluateBinary(node, context)
    case 'UnaryExpression':
      return evaluateUnary(node, context)
    case 'FunctionCall':
      return evaluateFunction(node, context)
    case 'CellReference':
      return evaluateCellRef(node, context)
    case 'RangeReference':
      return evaluateRange(node, context)
    case 'ErrorValue':
      return node.error as CellErrorValue
    default:
      return '#VALUE!'
  }
}
```

2. **Binary operators** (Week 1)
```typescript
function evaluateBinary(node: BinaryExpressionNode, ctx: EvaluationContext): CellPrimitive | CellErrorValue {
  const left = evaluateNode(node.left, ctx)
  const right = evaluateNode(node.right, ctx)

  // Check for error propagation
  if (isError(left)) return left
  if (isError(right)) return right

  switch (node.operator) {
    case '+': return add(left, right)
    case '-': return subtract(left, right)
    case '*': return multiply(left, right)
    case '/': return divide(left, right)
    case '^': return power(left, right)
    case '&': return concat(left, right)
    case '=': return equal(left, right)
    case '<>': return notEqual(left, right)
    case '<': return lessThan(left, right)
    case '>': return greaterThan(left, right)
    case '<=': return lessThanOrEqual(left, right)
    case '>=': return greaterThanOrEqual(left, right)
    default: return '#VALUE!'
  }
}
```

3. **Cell references** (Week 1)
```typescript
function evaluateCellRef(node: CellReferenceNode, ctx: EvaluationContext): CellPrimitive | CellErrorValue {
  const key = node.sheet
    ? `${node.sheet}!${node.column}${node.row}`
    : `${node.column}${node.row}`

  if (key in ctx.cells) {
    return ctx.cells[key]
  }

  return '#REF!'
}
```

4. **Range expansion** (Week 2)
```typescript
function evaluateRange(node: RangeReferenceNode, ctx: EvaluationContext): CellPrimitive[] {
  const cells: CellPrimitive[] = []
  // Expand range and collect values
  // Handle column ranges (A:C) and row ranges (1:10)
  return cells
}
```

5. **Function registry** (Week 2)
```typescript
// src/formula/functions/index.ts
type ExcelFunction = (...args: CellPrimitive[]) => CellPrimitive | CellErrorValue

const functions: Record<string, ExcelFunction> = {}

export function registerFunction(name: string, fn: ExcelFunction) {
  functions[name.toUpperCase()] = fn
}

export function getFunction(name: string): ExcelFunction | undefined {
  return functions[name.toUpperCase()]
}
```

6. **Math functions** (Week 2)
```typescript
// src/formula/functions/math.ts
import { registerFunction } from './index'

registerFunction('SUM', (...args) => {
  let sum = 0
  for (const arg of args.flat(Infinity)) {
    if (typeof arg === 'number') sum += arg
  }
  return sum
})

registerFunction('AVERAGE', (...args) => {
  const nums = args.flat(Infinity).filter(x => typeof x === 'number') as number[]
  if (nums.length === 0) return '#DIV/0!'
  return nums.reduce((a, b) => a + b, 0) / nums.length
})

// ... COUNT, COUNTA, MAX, MIN, etc.
```

7. **Logical functions** (Week 3)
8. **Text functions** (Week 3)
9. **Lookup functions** (Week 4)
10. **Date functions** (Week 4)

### 3.2 RTDBWebSocket Client Implementation

```typescript
export class RTDBWebSocket {
  private ws: WebSocket | null = null
  private url: string
  private options: RTDBServerOptions
  private messageId = 0
  private pendingRequests = new Map<number, { resolve: Function, reject: Function }>()

  constructor(url: string, options?: RTDBServerOptions) {
    this.url = url
    this.options = options || {}
  }

  async connect(): Promise<void> {
    return new Promise((resolve, reject) => {
      this.ws = new WebSocket(this.url)

      this.ws.onopen = () => {
        this.sendHello()
        resolve()
      }

      this.ws.onerror = (err) => reject(err)
      this.ws.onmessage = (event) => this.handleMessage(event)
    })
  }

  private sendHello() {
    this.ws?.send(JSON.stringify({
      type: 'hello',
      version: 1,
      auth: this.options.authenticate ? { token: 'xxx' } : undefined
    }))
  }

  // ... rest of implementation
}
```

---

## Phase 4: Additional GREEN Implementations

### 4.1 Named Ranges Support

**Status:** Parser recognizes NAMED_RANGE tokens. Resolution not implemented.

```typescript
// Add to EvaluationContext
interface EvaluationContext {
  cells: Record<string, CellPrimitive>
  namedRanges?: Record<string, string> // e.g., { "MyRange": "A1:B10" }
}

// Resolve named range in evaluator
function resolveNamedRange(name: string, ctx: EvaluationContext): string | null {
  return ctx.namedRanges?.[name] || null
}
```

### 4.2 Cell Validation Rules

**Status:** Types defined in CellMetadata. Not implemented.

```typescript
// src/cell/validation.ts
interface ValidationRule {
  type: 'list' | 'number' | 'date' | 'text' | 'custom'
  criteria?: unknown
  formula?: string
  errorMessage?: string
}

function validateCell(cell: Cell, rules: ValidationRule[]): ValidationResult {
  // Implement validation logic
}
```

### 4.3 Circular Reference Detection

```typescript
// src/formula/dependencies.ts
function detectCircularReferences(
  cellId: string,
  dependencies: Record<string, string[]>
): string[] | null {
  // Return circular path if detected, null otherwise
  const visited = new Set<string>()
  const path: string[] = []

  function dfs(id: string): boolean {
    if (path.includes(id)) {
      return true // Circular!
    }
    if (visited.has(id)) return false

    visited.add(id)
    path.push(id)

    for (const dep of dependencies[id] || []) {
      if (dfs(dep)) return true
    }

    path.pop()
    return false
  }

  return dfs(cellId) ? path : null
}
```

---

## Implementation Roadmap

### Sprint 1 (Week 1-2): Refactor & Foundation
- [ ] Complete all REFACTOR tasks (Section 1)
- [ ] Set up formula evaluator structure
- [ ] Implement basic arithmetic operators
- [ ] Implement cell reference resolution

### Sprint 2 (Week 3-4): Core Formula Functions
- [ ] Implement SUM, AVERAGE, COUNT, MAX, MIN
- [ ] Implement IF, AND, OR, NOT
- [ ] Implement basic text functions
- [ ] Add circular reference detection

### Sprint 3 (Week 5-6): Advanced Functions
- [ ] Implement VLOOKUP, HLOOKUP, INDEX, MATCH
- [ ] Implement date functions
- [ ] Implement math functions (ROUND, ABS, etc.)
- [ ] Add named range support

### Sprint 4 (Week 7-8): Storage & Real-time
- [ ] Implement RTDBWebSocket client
- [ ] Implement RTDB transaction protocol
- [ ] Add remote database.do client
- [ ] Integration tests

### Sprint 5 (Week 9-10): Polish & Performance
- [ ] Performance optimization
- [ ] Error handling improvements
- [ ] Documentation updates
- [ ] Final test coverage review

---

## Test Coverage Goals

| Module | Current | Target |
|--------|---------|--------|
| formula/parser | 176 | 176 |
| formula/evaluator | 0 | 200+ |
| formula/functions | 0 | 150+ |
| cell | 109 | 120 |
| storage | 490 | 550 |
| import/export | 147 | 160 |
| **Total** | **968** | **1400+** |

---

## Success Criteria

1. **Formula Evaluation Works**: `evaluate('=SUM(A1:A10)')` returns correct result
2. **50+ Excel Functions**: Most common functions implemented
3. **Zero Code Duplication**: All utilities centralized
4. **Type Safety**: No `any` types in production code
5. **All Tests Pass**: 1400+ tests with 100% pass rate
6. **Documentation Updated**: README reflects new capabilities
