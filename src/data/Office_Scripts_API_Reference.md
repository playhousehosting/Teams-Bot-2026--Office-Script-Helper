# Office Scripts API Reference Quick Guide

## Core ExcelScript Namespace Objects

### ExcelScript.Workbook
Primary container for all Excel objects and operations.

**Key Methods:**
- `getActiveWorksheet(): Worksheet` - Get currently active worksheet
- `getWorksheet(name: string): Worksheet` - Get worksheet by name
- `addWorksheet(name?: string): Worksheet` - Create new worksheet
- `getTables(): Table[]` - Get all tables in workbook
- `getTable(name: string): Table` - Get table by name
- `addTable(range: Range, hasHeaders: boolean): Table` - Create new table
- `getActiveCell(): Range` - Get currently selected cell
- `getApplication(): Application` - Get Excel application object
- `addComment(range: Range, content: CommentRichContent, contentType?: ContentType): Comment` - Add comment

### ExcelScript.Worksheet
Represents a single worksheet within a workbook.

**Key Methods:**
- `getName(): string` - Get worksheet name
- `setName(name: string): void` - Set worksheet name
- `getRange(address: string): Range` - Get range by address (e.g., "A1:C10")
- `getUsedRange(): Range` - Get range containing all data
- `getCell(row: number, column: number): Range` - Get specific cell
- `getTables(): Table[]` - Get all tables in worksheet
- `addTable(range: Range, hasHeaders: boolean): Table` - Create table
- `addChart(chartType: ChartType, sourceData: Range): Chart` - Add chart
- `activate(): void` - Make worksheet active
- `delete(): void` - Delete worksheet

### ExcelScript.Range
Represents a single cell or group of contiguous cells.

**Key Methods:**
- `getValue(): any` - Get value of single cell
- `setValue(value: any): void` - Set value of single cell
- `getValues(): any[][]` - Get values of range as 2D array
- `setValues(values: any[][]): void` - Set values from 2D array
- `getAddress(): string` - Get range address
- `getRowCount(): number` - Get number of rows
- `getColumnCount(): number` - Get number of columns
- `getFormat(): RangeFormat` - Get formatting object
- `clear(applyTo?: ClearApplyTo): void` - Clear range contents/formatting
- `getOffsetRange(rowOffset: number, columnOffset: number): Range` - Get offset range
- `getResizedRange(deltaRows: number, deltaColumns: number): Range` - Resize range

### ExcelScript.Table
Represents an Excel table with structured data.

**Key Methods:**
- `getName(): string` - Get table name
- `setName(name: string): void` - Set table name
- `getRange(): Range` - Get entire table range
- `getHeaderRowRange(): Range` - Get header row range
- `getRangeBetweenHeaderAndTotal(): Range` - Get data range
- `addRow(index?: number, values?: any[][]): void` - Add new row
- `deleteRowsAt(index: number, count?: number): void` - Delete rows
- `getColumnByName(name: string): TableColumn` - Get column by name
- `addColumn(index?: number, values?: any[][], name?: string): TableColumn` - Add column
- `getColumns(): TableColumn[]` - Get all columns

### ExcelScript.Chart
Represents a chart object in Excel.

**Key Methods:**
- `setTitle(title: string): void` - Set chart title
- `getTitle(): ChartTitle` - Get chart title object
- `setPosition(startCell: string): void` - Position chart at cell
- `getLegend(): ChartLegend` - Get legend object
- `getAxes(): ChartAxes` - Get axes object
- `getImage(): string` - Get chart as base64 image
- `delete(): void` - Delete chart

## Common Enumerations

### ExcelScript.ChartType
- `columnClustered` - Clustered column chart
- `line` - Line chart
- `pie` - Pie chart
- `bar` - Bar chart
- `area` - Area chart
- `scatter` - Scatter plot

### ExcelScript.CalculationType
- `full` - Full recalculation
- `fullRebuild` - Full rebuild and recalculation
- `recalculate` - Recalculate changed cells

### ExcelScript.ClearApplyTo
- `all` - Clear contents and formatting
- `contents` - Clear only contents
- `formats` - Clear only formatting

## Formatting Objects

### ExcelScript.RangeFormat
Access to cell formatting options.

**Key Properties:**
- `getFont(): RangeFont` - Font formatting
- `getFill(): RangeFill` - Fill/background color
- `getBorders(): RangeBorder` - Border formatting

### ExcelScript.RangeFont
Font formatting properties.

**Key Methods:**
- `setColor(color: string): void` - Set font color
- `setSize(size: number): void` - Set font size
- `setBold(bold: boolean): void` - Set bold formatting
- `setItalic(italic: boolean): void` - Set italic formatting

### ExcelScript.RangeFill
Background fill properties.

**Key Methods:**
- `setColor(color: string): void` - Set background color
- `clear(): void` - Clear background color

## Data Types and Interfaces

### Common Value Types
- `string` - Text values
- `number` - Numeric values
- `boolean` - True/false values
- `Date` - Date objects (convert to/from Excel serial numbers)

### Parameter Passing (Power Automate)
```typescript
// Simple parameters
function main(workbook: ExcelScript.Workbook, inputText: string, inputNumber: number): string

// Complex object parameters
interface InputData {
    name: string;
    age: number;
    active: boolean;
}

function main(workbook: ExcelScript.Workbook, data: InputData): string
```

### Return Values
```typescript
// Simple returns
return "Success message";
return 42;
return true;

// Object returns (must be JSON-serializable)
return {
    status: "complete",
    recordsProcessed: 100,
    errors: []
};
```

## Best Practice Patterns

### Error Handling
```typescript
function main(workbook: ExcelScript.Workbook) {
    try {
        let worksheet = workbook.getWorksheet("Data");
        if (!worksheet) {
            console.log("Required worksheet not found");
            return;
        }
        // Process data
    } catch (error) {
        console.error("Error:", error);
    }
}
```

### Null Checking
```typescript
let usedRange = worksheet.getUsedRange();
if (!usedRange) {
    console.log("No data in worksheet");
    return;
}
```

### Type Assertions
```typescript
// When you know the expected type
let values = range.getValues() as number[][];
let text = cell.getValue() as string;
```

### Date Conversion
```typescript
// Excel serial date to JavaScript Date
function excelDateToJSDate(excelDate: number): Date {
    return new Date((excelDate - 25569) * 86400 * 1000);
}

// JavaScript Date to Excel format
function jsDateToExcelDate(date: Date): number {
    return (date.getTime() / 86400000) + 25569;
}
```

## Performance Optimization

### Batch Operations
```typescript
// Good: Single operation for multiple cells
range.setValues(dataArray);

// Avoid: Multiple operations for individual cells
for (let i = 0; i < data.length; i++) {
    range.getCell(i, 0).setValue(data[i]);
}
```

### Minimize Workbook Interaction
```typescript
// Cache data locally
let tableData = table.getRangeBetweenHeaderAndTotal().getValues();

// Process locally
let processedData = tableData.map(row => {
    // Transform row data
    return processedRow;
});

// Write back in batch
table.getRangeBetweenHeaderAndTotal().setValues(processedData);
```