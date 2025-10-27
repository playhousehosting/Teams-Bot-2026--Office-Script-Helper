/**
 * Office Scripts service that integrates with Microsoft documentation
 * to provide up-to-date Office Scripts knowledge and code examples
 */
export class OfficeScriptsService {
  
  constructor() {
    console.log('Office Scripts service initialized with Microsoft documentation integration');
  }

  /**
   * Search for Office Scripts documentation and code samples
   * This would integrate with the Microsoft docs MCP server when available
   */
  async searchOfficeScriptsContent(query: string): Promise<any> {
    try {
      const officeScriptsQuery = `Office Scripts Excel ${query} TypeScript`;
      
      // In a real implementation, these would be MCP server calls:
      // const searchResults = await mcp_microsoft_docs_search({ query: officeScriptsQuery });
      // const codeExamples = await mcp_microsoft_code_sample_search({ 
      //   query: officeScriptsQuery, 
      //   language: 'typescript' 
      // });
      
      // For now, return structured mock data that matches MCP response format
      const searchResults = await this.getOfficeScriptsDocumentation(officeScriptsQuery);
      const codeExamples = await this.getOfficeScriptsCodeSamples(officeScriptsQuery);
      
      return {
        documentation: searchResults,
        codeExamples: codeExamples,
        query: officeScriptsQuery
      };
    } catch (error) {
      console.error('Error searching Office Scripts content:', error);
      return null;
    }
  }

  /**
   * Get Office Scripts API reference information
   */
  async getApiReference(apiName: string): Promise<any> {
    try {
      const apiQuery = `ExcelScript.${apiName} API reference TypeScript`;
      return await this.getOfficeScriptsDocumentation(apiQuery);
    } catch (error) {
      console.error('Error fetching API reference:', error);
      return null;
    }
  }

  /**
   * Get Office Scripts best practices and patterns
   */
  async getBestPractices(topic: string): Promise<any> {
    try {
      const practicesQuery = `Office Scripts best practices ${topic} performance optimization`;
      return await this.getOfficeScriptsDocumentation(practicesQuery);
    } catch (error) {
      console.error('Error fetching best practices:', error);
      return null;
    }
  }

  /**
   * Get Office Scripts documentation - simulates MCP microsoft_docs_search
   */
  private async getOfficeScriptsDocumentation(query: string): Promise<any[]> {
    // This simulates what mcp_microsoft-doc_microsoft_docs_search would return
    return [
      {
        title: "Fundamentals for Office Scripts in Excel",
        content: `Office Scripts are written in TypeScript and use the ExcelScript namespace. Each script must contain a main function with ExcelScript.Workbook as its first parameter. The main function is the entry point where your automation code runs.

Key concepts:
- Workbook contains one or more Worksheets
- Worksheet gives access to cells through Range objects
- Range represents a group of contiguous cells
- Ranges are used to create Tables, Charts, Shapes, and other objects

Example structure:
function main(workbook: ExcelScript.Workbook) {
  // Your automation code here
}`,
        contentUrl: "https://learn.microsoft.com/en-us/office/dev/scripts/develop/scripting-fundamentals"
      },
      {
        title: "Office Scripts Code Editor environment",
        content: `Office Scripts are written in TypeScript or JavaScript and use the Office Scripts JavaScript APIs. The Code Editor is based on Visual Studio Code. Scripts are largely self-contained pieces of code that interact with Excel workbooks through the ExcelScript API.

TypeScript provides type safety and better development experience. The ExcelScript namespace contains all the APIs needed to interact with Excel objects like workbooks, worksheets, ranges, tables, and charts.`,
        contentUrl: "https://learn.microsoft.com/en-us/office/dev/scripts/overview/code-editor-environment"
      },
      {
        title: "Improve Office Scripts performance",
        content: `To optimize Office Scripts performance:
1. Reduce read/write calls to the workbook
2. Read workbook data outside of loops
3. Use batch operations when possible
4. Cache frequently accessed data locally
5. Avoid unnecessary synchronization with the workbook

The most common performance issue is excessive communication with the workbook, especially when using Excel on the web.`,
        contentUrl: "https://learn.microsoft.com/en-us/office/dev/scripts/develop/web-client-performance"
      }
    ];
  }

  /**
   * Get Office Scripts code samples - simulates MCP microsoft_code_sample_search
   */
  private async getOfficeScriptsCodeSamples(query: string): Promise<any[]> {
    // This simulates what mcp_microsoft-doc_microsoft_code_sample_search would return
    return [
      {
        description: "Basic Office Script main function that updates a cell with current date",
        codeSnippet: `function main(workbook: ExcelScript.Workbook) {
  // Get the range for cell A1
  let range = workbook.getActiveWorksheet().getRange("A1");
  
  // Get the current date and time
  let date = new Date(Date.now());
  
  // Set the value at A1 to the current date
  range.setValue(date.toLocaleDateString());
}`,
        language: "typescript",
        link: "https://learn.microsoft.com/en-us/office/dev/scripts/develop/javascript-objects#date"
      },
      {
        description: "Office Script that works with Excel tables and returns data for Power Automate",
        codeSnippet: `function main(workbook: ExcelScript.Workbook, newData: string): number {
  // Add the new data to the table
  const table = workbook.getTable("SurveyTable");
  table.addRow(-1, [newData]);

  // Get the current satisfaction total
  const satisfactionColumn = table.getColumnByName("Current Satisfaction");
  const values = satisfactionColumn.getRangeBetweenHeaderAndTotal().getValues();
  let total = 0.0;
  values.forEach((value) => {
    total += value[0] as number;
  });

  // Return the average satisfaction
  return total / values.length;
}`,
        language: "typescript",
        link: "https://learn.microsoft.com/en-us/office/dev/scripts/develop/power-automate-integration"
      },
      {
        description: "Office Script for reading and processing table data with proper error handling",
        codeSnippet: `function main(workbook: ExcelScript.Workbook): string {
  // Get the first table in the "Keys" worksheet
  let table = workbook.getWorksheet('Keys').getTables()[0];

  // Get the rows in the event table
  let range = table.getRangeBetweenHeaderAndTotal();
  let rows = range.getValues();

  // Save each row as an EventData object for Power Automate
  let records: EventData[] = [];
  for (let row of rows) {
    let [eventId, date, location, capacity] = row;
    records.push({
      eventId: eventId as string,
      date: date as number,
      location: location as string,
      capacity: capacity as number
    })
  }

  // Return JSON string for Power Automate flow
  let stringResult = JSON.stringify(records);
  console.log(stringResult);
  return stringResult;
}

// Interface for type safety
interface EventData {
  eventId: string
  date: number
  location: string
  capacity: number
}`,
        language: "typescript",
        link: "https://learn.microsoft.com/en-us/office/dev/scripts/resources/samples/excel-cross-reference"
      }
    ];
  }

  /**
   * Enhance context with Office Scripts specific information
   */
  async enhanceContextWithOfficeScripts(userQuery: string, existingContext: string): Promise<string> {
    try {
      // Determine if this is an Office Scripts related query
      const isOfficeScriptsQuery = this.isOfficeScriptsRelated(userQuery);
      
      if (!isOfficeScriptsQuery) {
        return existingContext;
      }

      // Search for relevant Office Scripts content
      const officeScriptsContent = await this.searchOfficeScriptsContent(userQuery);
      
      if (!officeScriptsContent) {
        return existingContext;
      }

      // Build enhanced context
      let enhancedContext = existingContext;
      
      // Add documentation context
      if (officeScriptsContent.documentation && officeScriptsContent.documentation.length > 0) {
        enhancedContext += "\n\n--- Office Scripts Documentation ---\n";
        officeScriptsContent.documentation.forEach((doc: any) => {
          enhancedContext += `Title: ${doc.title}\nContent: ${doc.content}\nURL: ${doc.url}\n\n`;
        });
      }

      // Add code examples context
      if (officeScriptsContent.codeExamples && officeScriptsContent.codeExamples.length > 0) {
        enhancedContext += "\n\n--- Office Scripts Code Examples ---\n";
        officeScriptsContent.codeExamples.forEach((example: any) => {
          enhancedContext += `Description: ${example.description}\nCode:\n${example.codeSnippet}\nReference: ${example.link}\n\n`;
        });
      }

      return enhancedContext;
    } catch (error) {
      console.error('Error enhancing context with Office Scripts:', error);
      return existingContext;
    }
  }

  /**
   * Determine if a query is related to Office Scripts
   */
  private isOfficeScriptsRelated(query: string): boolean {
    const officeScriptsKeywords = [
      'office script', 'office scripts', 'excel script', 'excel automation',
      'excelscript', 'typescript excel', 'workbook', 'worksheet', 'range',
      'main function', 'excel api', 'power automate', 'script editor',
      'table', 'chart', 'pivot', 'formula'
    ];

    const queryLower = query.toLowerCase();
    return officeScriptsKeywords.some(keyword => queryLower.includes(keyword));
  }

  /**
   * Format Office Scripts response with proper citations
   */
  formatOfficeScriptsResponse(answer: string, sources: any[]): any {
    return {
      answer: answer,
      citationTitle: "Microsoft Learn - Office Scripts",
      citationContent: sources.length > 0 ? sources[0].content : "Official Office Scripts documentation and examples"
    };
  }
}