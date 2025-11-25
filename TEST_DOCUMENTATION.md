# Test Documentation

## Overview

This document describes the comprehensive test suite for the n8n Excel node, specifically covering the new column and row manipulation operations added in version 0.3.0.

## Test Framework

- **Framework**: Jest 30.2.0
- **TypeScript Support**: ts-jest 29.4.5
- **Test Location**: `nodes/Excel/__tests__/Excel.node.test.ts`
- **Total Tests**: 21 tests across 3 test suites

## Running Tests

```bash
# Run all tests
pnpm test

# Run tests in watch mode
pnpm test:watch

# Run tests with coverage report
pnpm test:coverage
```

## Test Coverage

### Column Operations (8 tests)

#### Add Column Tests
1. **Add column to end of sheet** - Verifies that a new column can be added at the end with proper values
2. **Add column at specific position** - Tests column insertion at a specific index (0-based)
3. **Handle empty column values** - Ensures empty arrays result in empty cells
4. **Error handling for non-existent sheet** - Validates proper error thrown when sheet doesn't exist

#### Delete Column Tests
5. **Delete existing column** - Confirms column removal works correctly
6. **Handle non-existent column gracefully** - Ensures no error when deleting non-existent column

#### Update Column Tests
7. **Update all values in column** - Tests updating all cells in a column
8. **Partial update with shorter array** - Verifies that only specified rows are updated when values array is shorter

### Row Operations (10 tests)

#### Add Row Tests
9. **Add row at end** - Verifies row appending functionality
10. **Insert row at specific position** - Tests row insertion at a specific index
11. **Add row with partial data** - Ensures rows can be added with incomplete field sets

#### Delete Row Tests
12. **Delete row at specified index** - Confirms row deletion works correctly
13. **Delete first row** - Tests edge case of deleting index 0
14. **Error for out of bounds index** - Validates error handling for invalid positive index
15. **Error for negative index** - Validates error handling for negative indices

#### Update Row Tests
16. **Update row at specified index** - Tests updating specific fields in a row
17. **Update multiple fields** - Verifies multiple field updates in single operation
18. **Error for out of bounds index** - Validates error handling for invalid row index

### Edge Cases (3 tests)

19. **Handle empty sheet** - Tests operations on sheets with no data
20. **Special characters in column names** - Verifies support for column names with special characters
21. **Numeric column names** - Tests support for numeric column names

## Test Structure

### Mock Helpers

```typescript
createMockWorkbook(sheetName: string, data: any[]): string
```
Creates a mock Excel workbook with test data and returns it as base64 string.

```typescript
createMockExecuteFunctions(operation: string, parameters: Record<string, any>, binaryData: string): IExecuteFunctions
```
Creates a mock n8n execution context for testing node operations.

### Test Organization

Tests are organized into three main describe blocks:
- **Excel Node - Column Operations**: Tests for add, delete, and update column operations
- **Excel Node - Row Operations**: Tests for add, delete, and update row operations
- **Excel Node - Edge Cases**: Tests for special scenarios and edge cases

## Test Results

```
Test Suites: 1 passed, 1 total
Tests:       21 passed, 21 total
Snapshots:   0 total
Time:        ~7.5s
```

## Key Test Scenarios

### Column Position Testing
- Position -1: Append to end
- Position 0: Insert as first column
- Position N: Insert at specific index

### Row Index Testing
- Index 0: First data row (excluding header)
- Index N: Specific row
- Index -1: Append to end (for add operations)
- Out of bounds: Error handling

### Data Integrity Testing
- Partial updates (fewer values than rows)
- Empty data sets
- Special characters in field names
- Numeric field names
- Missing fields in row data

### Error Handling Testing
- Non-existent sheet names
- Out of bounds row indices
- Negative indices
- Invalid operations

## Mock Data Examples

### Simple Data
```typescript
[
  { name: 'John', age: 30 },
  { name: 'Jane', age: 25 }
]
```

### Complex Data
```typescript
[
  { name: 'John', age: 30, status: 'Active' },
  { name: 'Jane', age: 25, status: 'Pending' }
]
```

## Assertions

Tests verify:
1. **Binary output exists** - All operations return binary data
2. **Data structure integrity** - Excel structure is maintained
3. **Correct values** - Data matches expected results
4. **Row/column counts** - Proper number of rows/columns after operations
5. **Error messages** - Appropriate error messages for failures

## Future Test Enhancements

Potential areas for additional test coverage:
- Large dataset performance testing
- Multiple simultaneous operations
- Unicode and international character support
- Formula preservation testing
- Cell formatting preservation
- Multiple sheet operations in sequence
- Concurrent operation testing

## Continuous Integration

Tests are designed to run in CI/CD pipelines:
- Fast execution (~7.5s for full suite)
- No external dependencies
- Deterministic results
- Clear error messages

## Debugging Tests

To debug a specific test:

```bash
# Run specific test file
pnpm test Excel.node.test.ts

# Run tests matching pattern
pnpm test --testNamePattern="Add Column"

# Run with verbose output
pnpm test --verbose
```

## Contributing Tests

When adding new features:
1. Add tests for happy path scenarios
2. Add tests for error conditions
3. Add tests for edge cases
4. Ensure all tests pass before committing
5. Maintain test coverage above 80%

## Test Maintenance

- Review tests when updating xlsx library
- Update mocks when n8n-workflow interface changes
- Add regression tests for bug fixes
- Keep test data realistic and representative
