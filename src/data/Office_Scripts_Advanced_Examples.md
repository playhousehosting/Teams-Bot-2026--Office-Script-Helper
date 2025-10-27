# Office Scripts Advanced Examples and Use Cases

## Data Analysis and Reporting

### Sales Data Processing
```typescript
function main(workbook: ExcelScript.Workbook): string {
    // Get sales data table
    let salesTable = workbook.getTable("SalesData");
    let dataRange = salesTable.getRangeBetweenHeaderAndTotal();
    let salesData = dataRange.getValues();
    
    // Calculate totals by region
    let regionTotals: { [region: string]: number } = {};
    
    salesData.forEach(row => {
        let region = row[1] as string; // Region column
        let amount = row[3] as number; // Sales amount column
        
        if (!regionTotals[region]) {
            regionTotals[region] = 0;
        }
        regionTotals[region] += amount;
    });
    
    // Create summary table
    let summarySheet = workbook.getWorksheet("Summary") || workbook.addWorksheet("Summary");
    let summaryData = Object.entries(regionTotals).map(([region, total]) => [region, total]);
    
    // Add headers
    summaryData.unshift(["Region", "Total Sales"]);
    
    let summaryRange = summarySheet.getRange("A1").getResizedRange(summaryData.length - 1, 1);
    summaryRange.setValues(summaryData);
    
    // Format as table
    let summaryTable = summarySheet.addTable(summaryRange, true);
    summaryTable.setName("RegionSummary");
    
    return `Processed ${salesData.length} records, ${Object.keys(regionTotals).length} regions`;
}
```

### Automated Report Generation
```typescript
function main(workbook: ExcelScript.Workbook): ReportData {
    // Force recalculation
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
    
    // Get data from multiple sources
    let expenseTable = workbook.getTable("Expenses");
    let revenueTable = workbook.getTable("Revenue");
    
    // Calculate key metrics
    let totalExpenses = calculateTableSum(expenseTable, "Amount");
    let totalRevenue = calculateTableSum(revenueTable, "Amount");
    let profit = totalRevenue - totalExpenses;
    
    // Create chart
    let chartSheet = workbook.getWorksheet("Charts") || workbook.addWorksheet("Charts");
    let chartData = [
        ["Category", "Amount"],
        ["Revenue", totalRevenue],
        ["Expenses", totalExpenses],
        ["Profit", profit]
    ];
    
    let chartRange = chartSheet.getRange("A1:B4");
    chartRange.setValues(chartData);
    
    let chart = chartSheet.addChart(ExcelScript.ChartType.columnClustered, chartRange);
    chart.setTitle("Financial Summary");
    
    return {
        totalRevenue: totalRevenue,
        totalExpenses: totalExpenses,
        profit: profit,
        profitMargin: (profit / totalRevenue) * 100
    };
}

function calculateTableSum(table: ExcelScript.Table, columnName: string): number {
    let column = table.getColumnByName(columnName);
    let values = column.getRangeBetweenHeaderAndTotal().getValues();
    return values.reduce((sum, row) => sum + (row[0] as number), 0);
}

interface ReportData {
    totalRevenue: number;
    totalExpenses: number;
    profit: number;
    profitMargin: number;
}
```

## Data Transformation and Cleaning

### Data Normalization
```typescript
function main(workbook: ExcelScript.Workbook) {
    let worksheet = workbook.getActiveWorksheet();
    let dataRange = worksheet.getUsedRange();
    let values = dataRange.getValues();
    
    // Clean and normalize data
    let cleanedData = values.map(row => {
        return row.map(cell => {
            if (typeof cell === 'string') {
                // Trim whitespace and standardize case
                return cell.trim().toLowerCase();
            }
            return cell;
        });
    });
    
    // Apply cleaned data back
    dataRange.setValues(cleanedData);
    
    // Add data validation
    let emailColumn = worksheet.getRange("C:C"); // Assuming email column
    let emailValidation = emailColumn.getDataValidation();
    emailValidation.setRule({
        type: ExcelScript.DataValidationType.custom,
        formula1: '=AND(ISERROR(FIND(" ",C1))=TRUE,LEN(C1)-LEN(SUBSTITUTE(C1,"@",""))=1)'
    });
}
```

### Duplicate Detection and Removal
```typescript
function main(workbook: ExcelScript.Workbook): string {
    let table = workbook.getTable("ContactList");
    let dataRange = table.getRangeBetweenHeaderAndTotal();
    let data = dataRange.getValues();
    
    // Find duplicates based on email column (index 2)
    let seen = new Set<string>();
    let duplicates: number[] = [];
    
    data.forEach((row, index) => {
        let email = row[2] as string;
        if (seen.has(email)) {
            duplicates.push(index);
        } else {
            seen.add(email);
        }
    });
    
    // Remove duplicates (in reverse order to maintain indices)
    duplicates.reverse().forEach(index => {
        table.deleteRowsAt(index);
    });
    
    return `Removed ${duplicates.length} duplicate records`;
}
```

## Advanced Formatting and Styling

### Conditional Formatting
```typescript
function main(workbook: ExcelScript.Workbook) {
    let worksheet = workbook.getActiveWorksheet();
    let dataRange = worksheet.getRange("A1:E100");
    
    // Add conditional formatting for values > 1000
    let conditionalFormat = dataRange.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue);
    conditionalFormat.getCellValue().getFormat().getFill().setColor("lightgreen");
    conditionalFormat.getCellValue().setRule({
        formula1: "1000",
        operator: ExcelScript.ConditionalCellValueOperator.greaterThan
    });
    
    // Add data bars for visual representation
    let dataBarFormat = dataRange.addConditionalFormat(ExcelScript.ConditionalFormatType.dataBar);
    dataBarFormat.getDataBar().setPositiveFormat({
        fillColor: "blue",
        borderColor: "darkblue"
    });
}
```

### Dynamic Chart Creation
```typescript
function main(workbook: ExcelScript.Workbook) {
    let dataSheet = workbook.getWorksheet("RawData");
    let chartSheet = workbook.getWorksheet("Charts") || workbook.addWorksheet("Charts");
    
    // Get dynamic data range
    let dataTable = dataSheet.getTables()[0];
    let chartData = dataTable.getRange();
    
    // Create multiple chart types
    let columnChart = chartSheet.addChart(ExcelScript.ChartType.columnClustered, chartData);
    columnChart.setPosition("A1");
    columnChart.setTitle("Monthly Sales - Column Chart");
    
    let lineChart = chartSheet.addChart(ExcelScript.ChartType.line, chartData);
    lineChart.setPosition("H1");
    lineChart.setTitle("Monthly Sales - Trend");
    
    let pieChart = chartSheet.addChart(ExcelScript.ChartType.pie, chartData);
    pieChart.setPosition("A15");
    pieChart.setTitle("Sales Distribution");
    
    // Customize chart appearance
    columnChart.getLegend().setVisible(true);
    columnChart.getLegend().setPosition(ExcelScript.ChartLegendPosition.bottom);
}
```

## Integration Patterns

### Email Integration via Power Automate
```typescript
function main(workbook: ExcelScript.Workbook, emailData: EmailData): string {
    // Parse email data and log to tracking table
    let emailTable = workbook.getTable("EmailLog");
    
    let newRow = [
        new Date().toISOString(),
        emailData.from,
        emailData.subject,
        emailData.body.length,
        emailData.hasAttachments ? "Yes" : "No"
    ];
    
    emailTable.addRow(-1, newRow);
    
    // Update summary statistics
    let summarySheet = workbook.getWorksheet("Summary");
    let totalEmailsCell = summarySheet.getRange("B2");
    let currentCount = totalEmailsCell.getValue() as number || 0;
    totalEmailsCell.setValue(currentCount + 1);
    
    return `Email logged: ${emailData.subject}`;
}

interface EmailData {
    from: string;
    subject: string;
    body: string;
    hasAttachments: boolean;
    receivedDate: string;
}
```

### Database-Style Operations
```typescript
function main(workbook: ExcelScript.Workbook, query: QueryRequest): QueryResult[] {
    let table = workbook.getTable(query.tableName);
    let headers = table.getHeaderRowRange().getValues()[0] as string[];
    let data = table.getRangeBetweenHeaderAndTotal().getValues();
    
    // Filter data based on criteria
    let filteredData = data.filter(row => {
        return query.filters.every(filter => {
            let columnIndex = headers.indexOf(filter.column);
            let cellValue = row[columnIndex];
            
            switch (filter.operator) {
                case "equals":
                    return cellValue === filter.value;
                case "contains":
                    return String(cellValue).includes(filter.value);
                case "greaterThan":
                    return Number(cellValue) > Number(filter.value);
                default:
                    return true;
            }
        });
    });
    
    // Convert to result format
    return filteredData.map(row => {
        let result: QueryResult = {};
        headers.forEach((header, index) => {
            result[header] = row[index];
        });
        return result;
    });
}

interface QueryRequest {
    tableName: string;
    filters: {
        column: string;
        operator: "equals" | "contains" | "greaterThan" | "lessThan";
        value: any;
    }[];
}

interface QueryResult {
    [key: string]: any;
}