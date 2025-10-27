/**
 * Enhanced Chain of Thought Office Scripts Service
 * Provides structured reasoning for Office Scripts development and troubleshooting
 */

interface ChainOfThoughtResponse {
  analysis: string;
  planning: string;
  reasoning: string;
  validation: string;
  synthesis: string;
}

export class ChainOfThoughtOfficeScriptsService {
  
  constructor() {
    console.log('Chain of Thought Office Scripts Service initialized');
  }

  /**
   * Generate chain of thought reasoning for Office Scripts queries
   */
  generateChainOfThought(userQuery: string, context?: string): ChainOfThoughtResponse {
    const query = userQuery.toLowerCase();
    
    // Analyze the type of Office Scripts query
    const queryType = this.analyzeQueryType(query);
    
    return {
      analysis: this.generateAnalysis(userQuery, queryType),
      planning: this.generatePlanning(userQuery, queryType),
      reasoning: this.generateReasoning(userQuery, queryType, context),
      validation: this.generateValidation(userQuery, queryType),
      synthesis: this.generateSynthesis(userQuery, queryType)
    };
  }

  private analyzeQueryType(query: string): string {
    if (query.includes('create') || query.includes('write') || query.includes('make')) {
      return 'creation';
    } else if (query.includes('debug') || query.includes('error') || query.includes('fix')) {
      return 'debugging';
    } else if (query.includes('optimize') || query.includes('performance') || query.includes('improve')) {
      return 'optimization';
    } else if (query.includes('table') || query.includes('range') || query.includes('cell')) {
      return 'data-manipulation';
    } else if (query.includes('chart') || query.includes('graph')) {
      return 'visualization';
    } else if (query.includes('power automate') || query.includes('flow')) {
      return 'integration';
    } else if (query.includes('how') || query.includes('what') || query.includes('explain')) {
      return 'explanation';
    } else {
      return 'general';
    }
  }

  private generateAnalysis(query: string, queryType: string): string {
    const analyses = {
      creation: `The user wants to create a new Office Script. Key requirements to identify:<br/>
        • What Excel operation they want to automate<br/>
        • What data they're working with<br/>
        • What the desired outcome should be<br/>
        • Any specific requirements or constraints`,
      debugging: `The user has an Office Script that isn't working correctly. Analysis needed:<br/>
        • Identify the specific error or unexpected behavior<br/>
        • Examine the code for common issues<br/>
        • Check for API usage problems<br/>
        • Consider Excel context and data structure issues`,
      optimization: `The user wants to improve their Office Script's performance. Areas to analyze:<br/>
        • Current implementation approach<br/>
        • Potential bottlenecks in Excel operations<br/>
        • API efficiency opportunities<br/>
        • Best practices for large datasets`,
      'data-manipulation': `The user needs to work with Excel data structures. Key considerations:<br/>
        • What type of data operation is needed<br/>
        • The structure and size of their data<br/>
        • Required transformations or calculations<br/>
        • Output format requirements`,
      visualization: `The user wants to create or modify charts/visualizations. Understanding needed:<br/>
        • Data source and structure<br/>
        • Chart type and requirements<br/>
        • Formatting and styling needs<br/>
        • Any dynamic or interactive features`,
      integration: `The user wants to integrate with Power Automate or other systems. Considerations:<br/>
        • Data flow requirements<br/>
        • Triggering mechanisms<br/>
        • Input/output parameters<br/>
        • Error handling and reliability`,
      explanation: `The user seeks understanding of Office Scripts concepts. Approach:<br/>
        • Identify their current knowledge level<br/>
        • Break down complex concepts<br/>
        • Provide practical examples<br/>
        • Connect to broader automation patterns`,
      general: `The user has a general Office Scripts query. Analysis needed:<br/>
        • Understand the specific context and requirements<br/>
        • Identify the most relevant Office Scripts capabilities<br/>
        • Consider best practices and common patterns`
    };

    return analyses[queryType as keyof typeof analyses] || analyses.general;
  }

  private generatePlanning(query: string, queryType: string): string {
    const plans = {
      creation: `My structured approach:<br/>
        1. Define the main function structure<br/>
        2. Identify required ExcelScript objects (Workbook, Worksheet, Range, Table)<br/>
        3. Plan the step-by-step operations<br/>
        4. Include error handling and validation<br/>
        5. Add performance optimizations where appropriate`,
      debugging: `My debugging strategy:<br/>
        1. Review the code structure and syntax<br/>
        2. Check for common Office Scripts pitfalls<br/>
        3. Validate API usage against current documentation<br/>
        4. Suggest testing approaches<br/>
        5. Provide corrected code with explanations`,
      optimization: `Optimization approach:<br/>
        1. Identify performance bottlenecks in current code<br/>
        2. Recommend batch operations over individual calls<br/>
        3. Suggest efficient data access patterns<br/>
        4. Minimize workbook operations<br/>
        5. Implement proper error handling`,
      'data-manipulation': `Data handling strategy:<br/>
        1. Choose appropriate Excel objects (Range vs Table)<br/>
        2. Plan efficient data reading/writing operations<br/>
        3. Consider data validation and type checking<br/>
        4. Structure operations for scalability<br/>
        5. Handle edge cases appropriately`,
      visualization: `Chart creation plan:<br/>
        1. Prepare data source and structure<br/>
        2. Select appropriate chart type<br/>
        3. Configure chart properties and formatting<br/>
        4. Position and size the chart<br/>
        5. Add any dynamic features or interactivity`,
      integration: `Integration strategy:<br/>
        1. Design the Office Script interface (parameters and return values)<br/>
        2. Structure data for external consumption<br/>
        3. Implement robust error handling<br/>
        4. Consider security and permissions<br/>
        5. Plan testing and validation`,
      explanation: `Teaching approach:<br/>
        1. Start with fundamental concepts<br/>
        2. Provide clear, practical examples<br/>
        3. Show progressive complexity<br/>
        4. Include common pitfalls and best practices<br/>
        5. Connect to real-world scenarios`,
      general: `General approach:<br/>
        1. Clarify specific requirements and context<br/>
        2. Identify relevant Office Scripts capabilities<br/>
        3. Provide comprehensive solution with alternatives<br/>
        4. Include best practices and optimization tips`
    };

    return plans[queryType as keyof typeof plans] || plans.general;
  }

  private generateReasoning(query: string, queryType: string, context?: string): string {
    const baseReasoning = `Using Office Scripts TypeScript API: The ExcelScript namespace provides objects for Workbook, Worksheet, Range, Table, and Chart operations. Each script must have a main function that accepts ExcelScript.Workbook as parameter. `;
    
    const specificReasoning = {
      creation: `For script creation: (1) Start with proper function signature, (2) Get necessary Excel objects using workbook methods, (3) Validate object existence before operations, (4) Use appropriate methods for data manipulation, (5) Structure operations efficiently to minimize Excel interactions.`,
      debugging: `For debugging: (1) Check function signature matches main(workbook: ExcelScript.Workbook), (2) Verify object references aren't null, (3) Ensure method names and parameters match current API, (4) Validate data types and ranges, (5) Add console logging for troubleshooting.`,
      optimization: `For performance: (1) Batch operations when possible (e.g., getValues() vs getValue()), (2) Minimize workbook.save() calls, (3) Cache object references rather than repeated lookups, (4) Use appropriate data structures (arrays vs individual cells), (5) Consider memory usage with large datasets.`,
      'data-manipulation': `For data operations: (1) Choose between Range and Table objects based on data structure, (2) Use getValues()/setValues() for bulk operations, (3) Implement proper data validation, (4) Handle different data types appropriately, (5) Consider formatting and number precision.`,
      visualization: `For charts: (1) Prepare source data in proper range format, (2) Use workbook.addChart() with appropriate ChartType, (3) Configure data series and axes, (4) Apply formatting through chart.getFormat(), (5) Position using setPosition() method.`,
      integration: `For Power Automate integration: (1) Design clear input parameters, (2) Structure return data for flow consumption, (3) Handle errors gracefully with try-catch, (4) Use console.log for debugging in flow runs, (5) Validate all inputs before processing.`,
      explanation: `For concept explanation: (1) Reference official ExcelScript API documentation, (2) Provide working code examples, (3) Explain each step's purpose and Excel interaction, (4) Show common patterns and variations, (5) Include troubleshooting tips.`,
      general: `For general queries: (1) Apply Office Scripts best practices, (2) Use current API methods and patterns, (3) Include comprehensive error handling, (4) Provide extensible and maintainable solutions, (5) Reference official Microsoft documentation.`
    };

    let reasoning = baseReasoning + specificReasoning[queryType as keyof typeof specificReasoning];
    
    if (context) {
      reasoning += ` Additional context: ${context.substring(0, 200)}...`;
    }
    
    return reasoning;
  }

  private generateValidation(query: string, queryType: string): string {
    const validations = {
      creation: `Validation considerations: (1) Check for null references before calling methods, (2) Verify worksheet and range existence, (3) Handle empty data scenarios, (4) Test with different Excel configurations, (5) Validate data types and formats match expectations.`,
      debugging: `Debugging validation: (1) Test the corrected code in isolation, (2) Verify API method compatibility with current Office Scripts version, (3) Check error messages for specific clues, (4) Validate data assumptions and edge cases, (5) Ensure proper TypeScript typing.`,
      optimization: `Performance validation: (1) Measure execution time with realistic data sizes, (2) Test memory usage with large datasets, (3) Verify operations don't cause Excel freezing, (4) Check for unnecessary API calls, (5) Validate that optimizations don't break functionality.`,
      'data-manipulation': `Data validation: (1) Test with various data types and sizes, (2) Handle empty cells and null values, (3) Verify calculations and transformations are correct, (4) Check boundary conditions and edge cases, (5) Ensure data integrity throughout operations.`,
      visualization: `Chart validation: (1) Verify data source is properly formatted, (2) Test chart rendering with different data sizes, (3) Check chart positioning and sizing, (4) Validate formatting and styling apply correctly, (5) Ensure chart updates when data changes.`,
      integration: `Integration validation: (1) Test parameter passing from Power Automate, (2) Verify return data structure matches flow expectations, (3) Handle authentication and permissions properly, (4) Test error scenarios and recovery, (5) Validate security and data protection.`,
      explanation: `Explanation validation: (1) Ensure examples are complete and runnable, (2) Verify concepts are explained clearly and accurately, (3) Check that code matches current API documentation, (4) Test examples in actual Excel environment, (5) Validate learning progression is logical.`,
      general: `General validation: (1) Test solution meets stated requirements, (2) Verify code follows Office Scripts best practices, (3) Check for potential security or performance issues, (4) Ensure solution is maintainable and extensible, (5) Validate against current API documentation.`
    };

    return validations[queryType as keyof typeof validations] || validations.general;
  }

  private generateSynthesis(query: string, queryType: string): string {
    const syntheses = {
      creation: `Solution synthesis: I'll provide a complete, working Office Script that addresses the specific requirements, includes proper error handling, follows best practices, and is optimized for performance. The script will be well-commented and include usage instructions.`,
      debugging: `Debugging synthesis: I'll deliver the corrected code with clear explanations of what was wrong, why it failed, and how the fix addresses the issue. I'll also provide prevention tips and testing strategies to avoid similar issues.`,
      optimization: `Optimization synthesis: I'll present the improved code highlighting specific performance enhancements, explain the reasoning behind each optimization, quantify expected improvements, and provide guidelines for scaling to larger datasets.`,
      'data-manipulation': `Data solution synthesis: I'll create a robust data manipulation solution that handles various input scenarios, includes proper validation, uses efficient Office Scripts patterns, and provides clear data transformation logic.`,
      visualization: `Visualization synthesis: I'll deliver a complete charting solution that creates the desired visualization, handles data properly, applies appropriate formatting, and includes customization options for different scenarios.`,
      integration: `Integration synthesis: I'll provide a Power Automate-ready Office Script with proper parameter handling, structured return data, comprehensive error handling, and clear documentation for flow configuration.`,
      explanation: `Educational synthesis: I'll present a comprehensive explanation with working examples, clear concept breakdowns, progressive complexity, practical applications, and references to official documentation for further learning.`,
      general: `Comprehensive synthesis: I'll deliver a complete solution that addresses the query thoroughly, includes relevant code examples, follows current best practices, provides clear explanations, and offers practical guidance for implementation and extension.`
    };

    return syntheses[queryType as keyof typeof syntheses] || syntheses.general;
  }

  /**
   * Enhanced context building with chain of thought
   */
  async buildEnhancedContext(userQuery: string, existingContext: string): Promise<string> {
    const chainOfThought = this.generateChainOfThought(userQuery, existingContext);
    
    return `
Chain of Thought Analysis:
Analysis: ${chainOfThought.analysis}
Planning: ${chainOfThought.planning}
Reasoning: ${chainOfThought.reasoning}
Validation: ${chainOfThought.validation}
Synthesis: ${chainOfThought.synthesis}

Context: ${existingContext}
`;
  }
}

export default ChainOfThoughtOfficeScriptsService;