import { App } from "@microsoft/teams.apps";
import { ChatPrompt } from "@microsoft/teams.ai";
import { LocalStorage } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import { MessageActivity, TokenCredentials } from '@microsoft/teams.api';
import { ManagedIdentityCredential } from '@azure/identity';
import * as fs from 'fs';
import * as path from 'path';
import config from "../config";
import { MyDataSource } from "./myDataSource";
import { OfficeScriptsService } from "./officeScriptsService";
import { MicrosoftLearnMCPService } from "./microsoftLearnMCPService";
import { ChainOfThoughtOfficeScriptsService } from "./chainOfThoughtService";

// Create storage for conversation history
const storage = new LocalStorage();

// Initialize the standalone data source
const dataSource = new MyDataSource("company-knowledge");
dataSource.init();

// Initialize Office Scripts service with Microsoft Learn MCP integration and Chain of Thought reasoning
const officeScriptsService = new OfficeScriptsService();
const mcpService = new MicrosoftLearnMCPService();
const chainOfThoughtService = new ChainOfThoughtOfficeScriptsService();

// Load instructions from file on initialization
function loadInstructions(): string {
  const instructionPath = path.join(__dirname, 'instructions.txt');
  return fs.readFileSync(instructionPath, 'utf-8').trim();
}

// Load instructions once at startup
const instructions = loadInstructions();


const createTokenFactory = () => {
  return async (scope: string | string[], tenantId?: string): Promise<string> => {
    const managedIdentityCredential = new ManagedIdentityCredential({
        clientId: process.env.CLIENT_ID
      });
    const scopes = Array.isArray(scope) ? scope : [scope];
    const tokenResponse = await managedIdentityCredential.getToken(scopes, {
      tenantId: tenantId
    });
   
    return tokenResponse.token;
  };
};

// Configure authentication using TokenCredentials
const tokenCredentials: TokenCredentials = {
  clientId: process.env.CLIENT_ID || '',
  token: createTokenFactory()
};

const credentialOptions = config.MicrosoftAppType === "UserAssignedMsi" ? { ...tokenCredentials } : undefined;

const app = new App({
  ...credentialOptions,
  storage
});


// Handle incoming messages
app.on('message', async ({ send, activity }) => {
  //Get conversation history
  const conversationKey = `${activity.conversation.id}/${activity.from.id}`;
  const messages = storage.get(conversationKey) || [];

  try {
    // Get relevant context from the data source
    const contextData = dataSource.renderContext(activity.text);
    
    // Enhance context with Office Scripts and Microsoft Learn MCP documentation
    let enhancedContextWithOfficeScripts = contextData.content || '';
    
    // Check if this is an Office Scripts related query and get live Microsoft Learn content
    if (mcpService.isOfficeScriptsRelated(activity.text)) {
      const mcpContent = await mcpService.getComprehensiveContext(activity.text);
      if (mcpContent) {
        enhancedContextWithOfficeScripts += '\n\n--- Microsoft Learn Documentation (Live) ---\n';
        
        // Add documentation content
        if (mcpContent.documentation && mcpContent.documentation.length > 0) {
          mcpContent.documentation.forEach((doc: any) => {
            enhancedContextWithOfficeScripts += `\nTitle: ${doc.title}\nContent: ${doc.content}\nReference: ${doc.contentUrl}\n\n`;
          });
        }
        
        // Add code examples
        if (mcpContent.codeExamples && mcpContent.codeExamples.length > 0) {
          enhancedContextWithOfficeScripts += '\n--- Live Code Examples ---\n';
          mcpContent.codeExamples.slice(0, 2).forEach((example: any) => {
            enhancedContextWithOfficeScripts += `\nExample: ${example.description}\nCode:\n\`\`\`typescript\n${example.codeSnippet}\n\`\`\`\nReference: ${example.link}\n\n`;
          });
        }
      }
    } else {
      // Fall back to local Office Scripts service for enhancement
      enhancedContextWithOfficeScripts = await officeScriptsService.enhanceContextWithOfficeScripts(
        activity.text, 
        enhancedContextWithOfficeScripts
      );
    }
    
    // Build enhanced instructions with chain of thought reasoning
    let enhancedInstructions = instructions;
    
    // Add chain of thought context for Office Scripts queries
    if (mcpService.isOfficeScriptsRelated(activity.text)) {
      const chainOfThoughtContext = await chainOfThoughtService.buildEnhancedContext(
        activity.text, 
        enhancedContextWithOfficeScripts
      );
      enhancedInstructions += `\n\nChain of Thought Context:\n${chainOfThoughtContext}`;
    } else if (enhancedContextWithOfficeScripts) {
      const sources = contextData.sources || [];
      enhancedInstructions += `\n\nContext Information (Sources: ${sources.join(', ')}):\n${enhancedContextWithOfficeScripts}`;
    }

    const prompt = new ChatPrompt({
      messages,
      instructions: enhancedInstructions,
      model: new OpenAIChatModel({
        model: config.openAIModelName,
        apiKey: config.openAIKey
      })
    });

    const response = await prompt.send(activity.text);
    
    // Create response with AI generated indicator and add citations if we used context
    let result = null;
    
    try {
      // Clean the response content to handle potential formatting issues
      let cleanedContent = response.content.trim();
      
      // Handle cases where the AI might wrap JSON in markdown code blocks
      if (cleanedContent.startsWith('```json')) {
        cleanedContent = cleanedContent.replace(/```json\s*/g, '').replace(/```\s*$/g, '');
      } else if (cleanedContent.startsWith('```')) {
        cleanedContent = cleanedContent.replace(/```\s*/g, '').replace(/```\s*$/g, '');
      }
      
      result = JSON.parse(cleanedContent);
    } catch (error) {
      console.error(`Response is not valid json, using raw text. error: ${error}`);
      console.error(`Raw response content: ${response.content.substring(0, 200)}...`);
      await send(response.content);
      return;
    }

    // Process chain of thought and results
    const citations: any[] = [];
    let position = 1;
    let content = "";

    // Add chain of thought reasoning if present with improved formatting
    if (result && result.chainOfThought) {
      content += `<details><summary><strong>🧠 Chain of Thought Reasoning</strong> <em>(Click to expand)</em></summary>`;
      content += `<div style="background-color: #f8f9fa; border-left: 4px solid #0078d4; padding: 16px; margin: 12px 0; border-radius: 4px;">`;
      
      if (result.chainOfThought.analysis) {
        content += `<div style="margin-bottom: 16px;">`;
        content += `<h4 style="margin: 0 0 8px 0; color: #323130;">🔍 Analysis</h4>`;
        content += `<p style="margin: 0; line-height: 1.5; color: #605e5c;">${result.chainOfThought.analysis}</p>`;
        content += `</div>`;
      }
      
      if (result.chainOfThought.planning) {
        content += `<div style="margin-bottom: 16px;">`;
        content += `<h4 style="margin: 0 0 8px 0; color: #323130;">📋 Planning</h4>`;
        content += `<p style="margin: 0; line-height: 1.5; color: #605e5c;">${result.chainOfThought.planning}</p>`;
        content += `</div>`;
      }
      
      if (result.chainOfThought.reasoning) {
        content += `<div style="margin-bottom: 16px;">`;
        content += `<h4 style="margin: 0 0 8px 0; color: #323130;">🤔 Reasoning</h4>`;
        content += `<p style="margin: 0; line-height: 1.5; color: #605e5c;">${result.chainOfThought.reasoning}</p>`;
        content += `</div>`;
      }
      
      if (result.chainOfThought.validation) {
        content += `<div style="margin-bottom: 16px;">`;
        content += `<h4 style="margin: 0 0 8px 0; color: #323130;">✅ Validation</h4>`;
        content += `<p style="margin: 0; line-height: 1.5; color: #605e5c;">${result.chainOfThought.validation}</p>`;
        content += `</div>`;
      }
      
      if (result.chainOfThought.synthesis) {
        content += `<div style="margin-bottom: 0;">`;
        content += `<h4 style="margin: 0 0 8px 0; color: #323130;">🎯 Synthesis</h4>`;
        content += `<p style="margin: 0; line-height: 1.5; color: #605e5c;">${result.chainOfThought.synthesis}</p>`;
        content += `</div>`;
      }
      
      content += `</div></details><br><br>`;
    }

    // Process results with citations
    if (result && result.results && result.results.length > 0) {
      result.results.forEach((contentItem: any) => {
        if (contentItem.citationTitle ) {
          const citation = {
            name: contentItem.citationTitle || `Document #${position}`,
            abstract: contentItem.citationContent ?? `Information from ${contentItem.citationTitle}`,
          };
          
         content += `${contentItem.answer}[${position}]<br>`;
          
          position++;
          citations.push(citation);
        } else {
          // Add content without citation
          content += `${contentItem.answer}<br>`;
        }
      });
    }
    
    const responseActivity = new MessageActivity(content).addAiGenerated();
    
    // Add citations from parsed response or fallback to context sources
    if (citations.length > 0) {
      citations.forEach((citation, index) => {
        responseActivity.addCitation(index + 1, {
          name: citation.name,
          abstract: `${citation.abstract}`
        });
      });
    } 
    
    await send(responseActivity);
    storage.set(conversationKey, messages);

  } catch (error) {
    console.error('Error processing message:', error);
    await send('Sorry, I encountered an error while processing your message.');
  }
});

export default app;