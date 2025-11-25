# Excel Node Usage Examples

This document provides practical examples for using the Excel node's column and row operations.

## Column Operations

### Example 1: Add a New Column

Add a "Status" column to track item status:

```json
{
  "operation": "addColumn",
  "binaryPropertyName": "data",
  "targetSheetName": "Sheet1",
  "columnName": "Status",
  "columnValues": ["Active", "Pending", "Completed", "Active"],
  "columnPosition": -1
}
```

### Example 2: Add Column at Specific Position

Insert a "Priority" column as the second column (index 1):

```json
{
  "operation": "addColumn",
  "binaryPropertyName": "data",
  "targetSheetName": "Sheet1",
  "columnName": "Priority",
  "columnValues": ["High", "Medium", "Low", "High"],
  "columnPosition": 1
}
```

### Example 3: Update Column Values

Update all values in the "Price" column:

```json
{
  "operation": "updateColumn",
  "binaryPropertyName": "data",
  "targetSheetName": "Products",
  "columnName": "Price",
  "columnValues": [29.99, 49.99, 19.99, 39.99]
}
```

### Example 4: Delete a Column

Remove the "TempData" column:

```json
{
  "operation": "deleteColumn",
  "binaryPropertyName": "data",
  "targetSheetName": "Sheet1",
  "columnName": "TempData"
}
```

## Row Operations

### Example 5: Add a New Row at the End

Add a new customer record:

```json
{
  "operation": "addRow",
  "binaryPropertyName": "data",
  "targetSheetName": "Customers",
  "rowData": {
    "name": "Alice Johnson",
    "email": "alice@example.com",
    "phone": "555-0123",
    "status": "Active"
  },
  "rowPosition": -1
}
```

### Example 6: Insert Row at Specific Position

Insert a row at index 2 (third row, after header):

```json
{
  "operation": "addRow",
  "binaryPropertyName": "data",
  "targetSheetName": "Orders",
  "rowData": {
    "orderId": "ORD-1003",
    "customer": "Bob Smith",
    "amount": 150.00,
    "date": "2024-01-15"
  },
  "rowPosition": 2
}
```

### Example 7: Update an Existing Row

Update the row at index 0 (first data row):

```json
{
  "operation": "updateRow",
  "binaryPropertyName": "data",
  "targetSheetName": "Inventory",
  "rowIndex": 0,
  "rowData": {
    "quantity": 50,
    "lastUpdated": "2024-01-20",
    "status": "In Stock"
  }
}
```

### Example 8: Delete a Row

Remove the row at index 3:

```json
{
  "operation": "deleteRow",
  "binaryPropertyName": "data",
  "targetSheetName": "Sheet1",
  "rowIndex": 3
}
```

## Workflow Examples

### Complete Workflow: Data Processing Pipeline

1. **Read Excel File** (HTTP Request or Read Binary File)
2. **Add Status Column** (Excel Node - Add Column)
3. **Update Specific Rows** (Excel Node - Update Row)
4. **Add Summary Row** (Excel Node - Add Row)
5. **Save File** (Write Binary File)

### Example: Batch Update with Multiple Operations

```javascript
// In an n8n Code node, you can chain operations:
const operations = [
  {
    operation: 'addColumn',
    targetSheetName: 'Sales',
    columnName: 'Commission',
    columnValues: items.map(item => item.json.amount * 0.1)
  },
  {
    operation: 'addRow',
    targetSheetName: 'Sales',
    rowData: {
      salesperson: 'Total',
      amount: totalAmount,
      commission: totalCommission
    },
    rowPosition: -1
  }
];
```

## Tips and Best Practices

### Column Operations
- **Column Position**: Use `-1` to add columns at the end, or specify `0`, `1`, `2`, etc. for specific positions
- **Column Values**: Ensure the array length matches the number of rows in your sheet
- **Empty Values**: If you provide fewer values than rows, remaining cells will be empty

### Row Operations
- **Row Index**: Remember that row index is 0-based and excludes the header row
  - Index 0 = First data row (second row in Excel)
  - Index 1 = Second data row (third row in Excel)
- **Row Position**: Use `-1` to append rows at the end
- **Partial Updates**: When updating rows, you only need to provide the columns you want to change

### Error Handling
- Always verify the sheet name exists before performing operations
- Check row indices are within bounds (0 to number of rows - 1)
- Ensure column names match exactly (case-sensitive)

### Performance
- For large files, consider batching operations
- Use update operations instead of delete + add when possible
- Column operations are generally faster than multiple row operations

## Common Use Cases

### 1. Adding Calculated Fields
Add a column with calculated values based on existing data:
```json
{
  "operation": "addColumn",
  "columnName": "Total",
  "columnValues": ["=B2*C2", "=B3*C3", "=B4*C4"]
}
```

### 2. Data Cleanup
Remove unnecessary columns:
```json
{
  "operation": "deleteColumn",
  "columnName": "InternalNotes"
}
```

### 3. Appending New Records
Add new data rows from an API response:
```json
{
  "operation": "addRow",
  "rowData": {
    "timestamp": "{{ $now }}",
    "value": "{{ $json.apiResponse }}"
  }
}
```

### 4. Updating Status Fields
Update specific rows based on conditions:
```json
{
  "operation": "updateRow",
  "rowIndex": 5,
  "rowData": {
    "status": "Processed",
    "processedDate": "2024-01-20"
  }
}
```

## Troubleshooting

### Issue: "Sheet not found"
- Verify the exact sheet name (case-sensitive)
- Use "List Sheets" operation to see available sheets

### Issue: "Row index out of bounds"
- Check the number of rows in your sheet
- Remember: index 0 = first data row (excluding header)

### Issue: Column not appearing in correct position
- Verify columnPosition parameter
- Remember: 0 = first column, -1 = last column

### Issue: Empty cells after adding column
- Ensure columnValues array has enough elements
- Provide empty strings for intentionally blank cells
