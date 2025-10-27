# Office Scripts Agent with Microsoft Documentation Integration

## Overview
This agent specializes in Office Scripts for Excel automation and integrates with Microsoft Learn documentation to provide up-to-date knowledge and code examples.

## Features
- **Expert Office Scripts Knowledge**: Comprehensive understanding of TypeScript-based Excel automation
- **Live Documentation Integration**: Access to latest Microsoft Learn documentation via MCP server
- **Code Generation**: Generates complete, runnable Office Scripts with best practices
- **Power Automate Integration**: Guidance on integrating scripts with Power Automate flows
- **Performance Optimization**: Best practices for efficient script execution

## Agent Capabilities

### 1. Office Scripts Development
- Complete script structure with proper main function
- ExcelScript API usage and best practices
- TypeScript coding patterns for Excel automation
- Error handling and debugging techniques

### 2. Data Processing
- Table operations (create, modify, analyze)
- Range manipulation and cell operations
- Data validation and cleaning
- Chart and visualization creation

### 3. Advanced Automation
- Power Automate integration patterns
- Parameter passing and return values
- Batch processing for performance
- Complex data transformations

### 4. Microsoft Documentation Integration
The agent enhances responses by:
- Searching Microsoft Learn documentation for latest information
- Retrieving relevant code samples and examples
- Providing official API references
- Including links to authoritative sources

## Example Interactions

### Basic Office Script Request
**User**: "Create an Office Script to calculate the sum of values in column B"

**Agent Response** (JSON format):
```json
{
  "results": [
    {
      "answer": "Here's an Office Script to calculate the sum of values in column B:\n\n```typescript\nfunction main(workbook: ExcelScript.Workbook) {\n  // Get the active worksheet\n  let worksheet = workbook.getActiveWorksheet();\n  \n  // Get column B range with data\n  let columnB = worksheet.getRange(\"B:B\");\n  let usedRange = worksheet.getUsedRange();\n  \n  if (!usedRange) {\n    console.log(\"No data found in worksheet\");\n    return;\n  }\n  \n  // Calculate the used range in column B\n  let columnBData = worksheet.getRange(`B1:B${usedRange.getRowCount()}`);\n  let values = columnBData.getValues() as number[][];\n  \n  // Calculate sum, filtering out non-numeric values\n  let sum = 0;\n  values.forEach(row => {\n    if (typeof row[0] === 'number') {\n      sum += row[0];\n    }\n  });\n  \n  // Display result in a cell (e.g., D1)\n  let resultCell = worksheet.getRange(\"D1\");\n  resultCell.setValue(sum);\n  \n  // Add a label\n  let labelCell = worksheet.getRange(\"C1\");\n  labelCell.setValue(\"Sum of Column B:\");\n  \n  console.log(`Sum calculated: ${sum}`);\n}\n```\n\nThis script:\n1. Gets the active worksheet\n2. Finds the used range to avoid processing empty cells\n3. Extracts values from column B\n4. Calculates the sum of numeric values\n5. Places the result in cell D1 with a label\n\nFor better performance with large datasets, consider using `getUsedRange()` to limit the processing area.",
      "citationTitle": "Microsoft Learn - Office Scripts Fundamentals",
      "citationContent": "Office Scripts use the ExcelScript namespace to interact with Excel objects. The main function must accept an ExcelScript.Workbook parameter as its first argument."
    }
  ]
}
```

### Advanced Automation Request
**User**: "How do I create an Office Script that processes sales data and creates a summary report for Power Automate?"

**Agent Response** would include:
- Complete script with Power Automate integration
- Parameter handling and return value structure
- Data processing and analysis code
- Chart creation for visual reports
- Best practices for enterprise automation
- Links to Microsoft documentation on Power Automate integration

## Integration with Microsoft Docs MCP

The agent is designed to work with the Microsoft Documentation MCP server to:

1. **Search Current Documentation**
   ```typescript
   // Simulates: mcp_microsoft-doc_microsoft_docs_search
   const searchResults = await officeScriptsService.searchOfficeScriptsContent(query);
   ```

2. **Retrieve Code Examples**
   ```typescript
   // Simulates: mcp_microsoft-doc_microsoft_code_sample_search
   const codeExamples = await officeScriptsService.getOfficeScriptsCodeSamples(query);
   ```

3. **Fetch Detailed Documentation**
   ```typescript
   // Simulates: mcp_microsoft-doc_microsoft_docs_fetch
   const detailedDocs = await officeScriptsService.getApiReference(apiName);
   ```

## Data Sources
The agent combines multiple knowledge sources:
- **Built-in Knowledge Base**: Curated Office Scripts examples and patterns
- **Microsoft Documentation**: Live access to official documentation
- **Best Practices Library**: Performance optimization and coding standards
- **API Reference**: Complete ExcelScript namespace documentation

## Usage Instructions

1. **Start the Agent**: Run the task "Start Agent in Microsoft 365 Agents Playground"
2. **Ask Questions**: Use natural language to describe your Office Scripts needs
3. **Get Complete Solutions**: Receive runnable code with explanations and citations
4. **Test and Iterate**: Use the provided code examples and modify as needed

## Example Use Cases
- Automating financial reports and calculations
- Data cleaning and normalization scripts
- Chart and dashboard creation
- Power Automate workflow integration
- Bulk data processing and analysis
- Custom Excel functions and utilities

This agent provides enterprise-grade Office Scripts development assistance with always up-to-date knowledge from Microsoft's official documentation.