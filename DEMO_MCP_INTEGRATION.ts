// DEMO: Office Scripts Agent with Live Microsoft Learn MCP Integration
// This file demonstrates the complete integration and capabilities

import { MicrosoftLearnMCPService } from './src/app/microsoftLearnMCPService';
import { OfficeScriptsService } from './src/app/officeScriptsService';

/**
 * DEMONSTRATION: How your Office Scripts Agent works with MCP Integration
 * 
 * When users ask Office Scripts questions, here's what happens behind the scenes:
 */

async function demoOfficeScriptsAgentWithMCP() {
    console.log('🚀 Office Scripts Agent with Live Microsoft Learn Integration\n');
    
    // Initialize services
    const mcpService = new MicrosoftLearnMCPService();
    const officeScriptsService = new OfficeScriptsService();
    
    // Example user query
    const userQuery = "How do I create an Office Script to format Excel tables?";
    console.log(`👤 User Query: "${userQuery}"\n`);
    
    // 1. Agent detects this is Office Scripts related
    const isOfficeScriptsQuery = mcpService.isOfficeScriptsRelated(userQuery);
    console.log(`🔍 Office Scripts Query Detected: ${isOfficeScriptsQuery}\n`);
    
    if (isOfficeScriptsQuery) {
        console.log('📡 Enhancing response with live Microsoft Learn content...\n');
        
        // 2. Search live Microsoft Learn documentation
        console.log('🔎 Searching Microsoft Learn documentation:');
        const docResults = await mcpService.searchOfficeScriptsDocumentation(
            'Excel table formatting Office Scripts TypeScript'
        );
        
        docResults.forEach((result, index) => {
            console.log(`   📄 Result ${index + 1}: ${result.title}`);
            console.log(`      🔗 URL: ${result.contentUrl}`);
            console.log(`      📝 Excerpt: ${result.content.substring(0, 100)}...\n`);
        });
        
        // 3. Get live TypeScript code examples
        console.log('💻 Retrieving TypeScript code examples:');
        const codeExamples = await mcpService.getOfficeScriptsCodeSamples(
            'Excel table formatting Office Scripts'
        );
        
        codeExamples.forEach((example, index) => {
            console.log(`   🔧 Example ${index + 1}: ${example.description}`);
            console.log(`      📋 Code snippet: ${example.codeSnippet.substring(0, 80)}...`);
            console.log(`      🌐 Link: ${example.link}\n`);
        });
        
        // 4. Combine with curated knowledge
        console.log('📚 Accessing curated Office Scripts knowledge base...');
        const localExpertise = await officeScriptsService.searchOfficeScriptsContent('table formatting');
        console.log(`   ✅ Local expertise retrieved: Office Scripts fundamentals and best practices\n`);
        
        // 5. Build comprehensive context
        const comprehensiveContext = await mcpService.getComprehensiveContext(userQuery);
        console.log('🎯 Building enhanced response context:');
        console.log(`   📊 Live documentation results: ${comprehensiveContext.documentation?.length || 0}`);
        console.log(`   💾 Code examples: ${comprehensiveContext.codeExamples?.length || 0}`);
        console.log(`   🏷️  Keywords detected: ${comprehensiveContext.detectedKeywords?.join(', ')}\n`);
        
        // 6. Generate final enhanced response
        console.log('✨ Final Enhanced Response Generated:');
        console.log('   🔄 Combines live Microsoft Learn content');
        console.log('   📝 Includes current TypeScript examples');
        console.log('   🎯 Cites official Microsoft documentation');
        console.log('   💡 Provides curated best practices');
        console.log('   🔗 Links to live Microsoft Learn pages\n');
        
        console.log('🎉 Result: User gets comprehensive, up-to-date Office Scripts assistance!');
    }
}

/**
 * EXAMPLE: What the enhanced response looks like
 */
function showExampleEnhancedResponse() {
    console.log('\n📋 EXAMPLE ENHANCED RESPONSE:\n');
    
    const exampleResponse = {
        answer: `Here's how to create an Office Script for Excel table formatting using the latest Microsoft Learn guidance:

\`\`\`typescript
function main(workbook: ExcelScript.Workbook) {
  // Get the table - current API from Microsoft Learn
  const table = workbook.getTable('Table1');
  
  if (!table) {
    console.log('Table not found');
    return;
  }
  
  // Format the header row
  const headerRange = table.getHeaderRowRange();
  headerRange.getFormat().getFill().setColor('#0078D4');
  headerRange.getFormat().getFont().setColor('white');
  headerRange.getFormat().getFont().setBold(true);
  
  // Format data rows with alternating colors
  const dataRange = table.getRangeBetweenHeaderAndTotal();
  const rowCount = dataRange.getRowCount();
  
  for (let i = 0; i < rowCount; i++) {
    const row = dataRange.getRow(i);
    const fillColor = i % 2 === 0 ? '#F3F2F1' : '#FFFFFF';
    row.getFormat().getFill().setColor(fillColor);
  }
  
  // Auto-resize columns
  table.getRange().getFormat().autofitColumns();
}
\`\`\`

**Key Points from Microsoft Learn:**
- Always check if table exists before formatting
- Use getRangeBetweenHeaderAndTotal() for data without headers  
- Apply formatting in batches for better performance
- Auto-resize columns for optimal display

**Live Documentation Sources:**
- [Office Scripts Fundamentals](https://learn.microsoft.com/en-us/office/dev/scripts/develop/scripting-fundamentals)
- [Working with Tables](https://learn.microsoft.com/en-us/office/dev/scripts/develop/javascript-objects#tables)
- [Range Formatting](https://learn.microsoft.com/en-us/office/dev/scripts/develop/javascript-objects#ranges)

This follows current Office Scripts best practices and uses the latest ExcelScript API methods.`,

        citationTitle: "Microsoft Learn - Office Scripts (Live MCP Integration)",
        citationContent: "Enhanced with real-time Microsoft Learn documentation and TypeScript examples"
    };
    
    console.log(JSON.stringify(exampleResponse, null, 2));
}

/**
 * MCP INTEGRATION BENEFITS SUMMARY
 */
function showMCPBenefits() {
    console.log('\n🌟 MCP INTEGRATION BENEFITS:\n');
    
    const benefits = [
        '🔄 Always Current: Content updates automatically from Microsoft Learn',
        '📚 Comprehensive: Combines official docs with practical examples',
        '🎯 Accurate: No outdated APIs or deprecated methods',
        '🔗 Authoritative: Direct citations to official Microsoft sources',
        '⚡ Real-time: Includes latest features and updates',
        '💼 Enterprise Ready: Built for production Office Scripts development',
        '🤖 Smart Enhancement: Automatically detects Office Scripts queries',
        '📖 Dual Knowledge: Curated expertise + live documentation',
        '💻 Code Examples: Working TypeScript samples from Microsoft',
        '🎓 Learning Focused: Links to official learning resources'
    ];
    
    benefits.forEach(benefit => console.log(`   ${benefit}`));
    
    console.log('\n🚀 Your Office Scripts agent now provides the most current and comprehensive Excel automation assistance available!');
}

// Run the demonstration
async function runDemo() {
    await demoOfficeScriptsAgentWithMCP();
    showExampleEnhancedResponse();
    showMCPBenefits();
}

// Export for potential use
export { demoOfficeScriptsAgentWithMCP, showExampleEnhancedResponse, showMCPBenefits };

// Uncomment to run the demo:
// runDemo();