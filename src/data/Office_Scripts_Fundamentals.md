# Office Scripts Fundamentals and Best Practices

## Overview
Office Scripts are TypeScript-based automation tools for Excel that enable powerful data manipulation and analysis. They run in Excel for the web and can be integrated with Power Automate for enterprise automation workflows.

## Core Concepts

### Main Function
Every Office Script must have a `main` function that accepts an `ExcelScript.Workbook` parameter:

```typescript
function main(workbook: ExcelScript.Workbook) {
    // Your automation code here
}
```

### Object Model Hierarchy
1. **Workbook** - Contains one or more worksheets
2. **Worksheet** - Provides access to cells through Range objects
3. **Range** - Represents contiguous cells
4. **Tables, Charts, Shapes** - Created and manipulated through ranges

## Essential APIs

### Workbook Operations
- `workbook.getActiveWorksheet()` - Get currently active worksheet
- `workbook.getWorksheet(name)` - Get specific worksheet by name
- `workbook.addWorksheet(name)` - Create new worksheet
- `workbook.getTables()` - Get all tables in workbook

### Worksheet Operations
- `worksheet.getRange(address)` - Get specific range (e.g., "A1:C10")
- `worksheet.getUsedRange()` - Get range containing all data
- `worksheet.activate()` - Make worksheet active

### Range Operations
- `range.getValue()` / `range.setValue(value)` - Single cell operations
- `range.getValues()` / `range.setValues(values)` - Multi-cell operations
- `range.getFormat()` - Access formatting options
- `range.clear()` - Clear range contents

### Table Operations
- `workbook.addTable(range, hasHeaders)` - Create new table
- `table.addRow(index, values)` - Add row to table
- `table.getColumnByName(name)` - Get specific column
- `table.getRangeBetweenHeaderAndTotal()` - Get data range

## Performance Best Practices

1. **Minimize Read/Write Operations**
   - Cache data locally when possible
   - Use batch operations instead of loops

2. **Efficient Data Access**
   - Read data outside loops
   - Use `getValues()` for multiple cells instead of multiple `getValue()` calls

3. **Optimal Range Usage**
   - Use specific ranges instead of entire columns/rows
   - Leverage `getUsedRange()` for dynamic data

## Power Automate Integration

### Parameters and Returns
```typescript
function main(workbook: ExcelScript.Workbook, inputData: string): string {
    // Process input from Power Automate
    // Return data to Power Automate flow
    return processedResult;
}
```

### Data Types
- Use proper TypeScript types for parameters
- Return simple types (string, number, boolean) or JSON-serializable objects
- Handle date conversions between Excel and JavaScript formats

## Common Patterns

### Working with Dates
```typescript
// Excel date to JavaScript Date
let excelDate = 44562; // Excel serial date
let jsDate = new Date((excelDate - 25569) * 86400 * 1000);

// Current date to Excel
let currentDate = new Date();
range.setValue(currentDate.toLocaleDateString());
```

### Table Data Processing
```typescript
function processTableData(workbook: ExcelScript.Workbook) {
    let table = workbook.getTable("DataTable");
    let dataRange = table.getRangeBetweenHeaderAndTotal();
    let values = dataRange.getValues();
    
    // Process each row
    values.forEach((row, index) => {
        // Process row data
    });
}
```

### Error Handling
```typescript
function main(workbook: ExcelScript.Workbook) {
    try {
        let worksheet = workbook.getWorksheet("Data");
        if (!worksheet) {
            console.log("Worksheet 'Data' not found");
            return;
        }
        // Continue processing
    } catch (error) {
        console.error("Script error:", error);
    }
}
```

## Debugging and Logging
- Use `console.log()` for debugging information
- Check script execution logs in Excel
- Test scripts incrementally during development
- Use TypeScript typing for better error detection