# Changelog

All notable changes to the @bitovi/n8n-nodes-excel package will be documented in this file.

## [0.3.0] - 2024-01-20

### Added
- **Column Operations**
  - `Add Column`: Add new columns to existing sheets with optional positioning
  - `Delete Column`: Remove columns from sheets
  - `Update Column`: Update all values in a specific column

- **Row Operations**
  - `Add Row`: Add new rows to sheets with optional positioning
  - `Delete Row`: Remove specific rows by index
  - `Update Row`: Update values in specific rows

### Features
- Column positioning support (insert at specific index or append to end)
- Row positioning support (insert at specific index or append to end)
- Granular control over Excel data manipulation
- Full support for JSON-based data input
- Comprehensive error handling for invalid operations

### Technical
- Added @types/node dependency for TypeScript support
- Enhanced TypeScript type safety
- Improved error messages for out-of-bounds operations
- All operations maintain Excel file formatting

### Documentation
- Updated README.md with detailed operation descriptions
- Added USAGE_EXAMPLES.md with practical examples
- Added comprehensive parameter documentation
- Included troubleshooting guide

## [0.2.3] - Previous Release

### Features
- Add Sheet operation
- Delete Sheet operation
- List Sheets operation
- Basic Excel file manipulation
- Support for xlsx library v0.18.5
