# Office Scripts Agent with Chain of Thought Reasoning & Live Microsoft Learn Integration 🧠🚀

This Microsoft 365 agent specializes in helping you create, debug, and optimize Office Scripts for Excel automation. **Enhanced with sophisticated chain of thought reasoning and live Microsoft Learn MCP server integration** for transparent, step-by-step problem solving with always up-to-date documentation and code examples.

## 🌟 Key Features

### **🧠 Chain of Thought Reasoning**
- ✅ **Transparent problem-solving process** with step-by-step thinking
- ✅ **Structured analysis** of requirements and constraints  
- ✅ **Strategic planning** for implementation approaches
- ✅ **Technical reasoning** through Office Scripts APIs and patterns
- ✅ **Validation consideration** of edge cases and best practices
- ✅ **Solution synthesis** bringing all elements together

### **📚 Live Documentation Access**
- ✅ **Real-time Microsoft Learn integration** via MCP server
- ✅ **Current Office Scripts documentation** and API references
- ✅ **Latest TypeScript code examples** from Microsoft
- ✅ **Up-to-date best practices** and patterns
- ✅ **Official Microsoft citations** for all responses

### **⚙️ Office Scripts Expertise**  
- 📝 Office Scripts creation and debugging
- ⚙️ Excel automation guidance with current APIs
- 🔧 TypeScript support for Office Scripts
- 🎯 Performance optimization tips
- 🔗 Integration with Power Automate
- 🐛 Error troubleshooting with latest solutions

## Get started with the template

> **Prerequisites**
>
> To run the template in your local dev machine, you will need:
>
> - [Node.js](https://nodejs.org/), supported versions: 20, 22
> - [Microsoft 365 Agents Toolkit Visual Studio Code Extension](https://aka.ms/teams-toolkit) version 5.0.0 and higher or [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
> - An account with [OpenAI](https://platform.openai.com/).

> For local debugging using Microsoft 365 Agents Toolkit CLI, you need to do some extra steps described in [Set up your Microsoft 365 Agents Toolkit CLI for local debugging](https://aka.ms/teamsfx-cli-debugging).

1. First, select the Microsoft 365 Agents Toolkit icon on the left in the VS Code toolbar.
1. In file *env/.env.playground.user*, fill in your OpenAI key `SECRET_OPENAI_API_KEY=<your-key>`.
1. Press F5 to start debugging which launches your app in Microsoft 365 Agents Playground using a web browser. Select `Debug in Microsoft 365 Agents Playground`.
1. **Ask Office Scripts questions** - responses automatically enhanced with live Microsoft Learn content!

**Congratulations**! You are running an Office Scripts agent with live Microsoft Learn integration:

## 💡 Example Interactions with Chain of Thought

### **Create Scripts** 
- *"Create an Office Script to format a table"*
  - 🧠 **Shows reasoning**: Analysis → Planning → Implementation → Validation → Solution
- *"Generate a script to process Excel data with error handling"*
  - 🧠 **Reveals thinking**: Requirements analysis → Error scenarios → Best practices → Complete solution

### **Debug & Optimize**  
- *"Debug this Office Script error: [paste code]"*
  - 🧠 **Transparent debugging**: Code analysis → Problem identification → Solution reasoning → Prevention tips
- *"Optimize my Office Script for better performance"*
  - 🧠 **Performance analysis**: Bottleneck identification → Optimization strategies → Implementation → Validation
- *"How do I handle large datasets in Office Scripts?"*
  - 🧠 **Systematic approach**: Scalability challenges → Architecture decisions → Best practices → Testing strategies

### **Integration Questions**
- *"Connect Office Script to Power Automate"*
  - 🧠 **Integration reasoning**: Requirements → Design decisions → Implementation → Error handling
- *"Best practices for Office Scripts in enterprise environments"*
  - 🧠 **Strategic thinking**: Enterprise needs → Security considerations → Maintainability → Deployment strategies

## 🔧 Technical Architecture

### **MCP Integration**
```typescript
// Live Microsoft Learn access through MCP server
- microsoft_docs_search: Real-time documentation search
- microsoft_code_sample_search: Current TypeScript examples  
- microsoft_docs_fetch: Complete documentation pages
```

### **Agent Components**
```
src/app/
├── app.ts                     # Main agent with MCP integration
├── microsoftLearnMCPService.ts # Live Microsoft Learn access
├── officeScriptsService.ts    # Office Scripts expertise
├── instructions.txt           # Specialized Office Scripts prompts
└── data/                      # Curated knowledge base
    ├── Office_Scripts_Fundamentals.md
    ├── Office_Scripts_Advanced_Examples.md  
    └── Office_Scripts_API_Reference.md
```

## 📚 Enhanced Knowledge Base

### **Live + Curated Content**
- **Microsoft Learn MCP**: Real-time documentation and examples
- **Curated Knowledge**: Comprehensive Office Scripts fundamentals
- **Combined Intelligence**: Best of both live and static knowledge

### **Coverage Areas**
- 🔤 **Basic Scripting**: Fundamentals, syntax, main function patterns
- 🏗️ **Advanced Automation**: Complex workflows, data processing, integrations
- 📖 **API Reference**: ExcelScript namespace, objects, methods, properties
- 🔗 **Power Automate**: Cloud flow integration, triggers, data passing
- 🎯 **Best Practices**: Performance, error handling, enterprise patterns

## 🌐 MCP Server Integration

Your agent automatically enhances responses with:

```json
{
  "live_content": "Current Microsoft Learn documentation",
  "code_examples": "Latest TypeScript samples",  
  "api_updates": "Most recent Office Scripts APIs",
  "best_practices": "Updated guidance from Microsoft",
  "citations": "Direct links to Microsoft Learn sources"
}
```

### **Automatic Enhancement**
1. **Detects Office Scripts queries** using intelligent keyword matching
2. **Searches Microsoft Learn** via MCP server for current content  
3. **Retrieves live code examples** in TypeScript
4. **Combines with curated knowledge** for comprehensive responses
5. **Provides official citations** to Microsoft Learn sources

## 🎯 What Makes This Special

- 🔄 **Always Current**: Content updates automatically from Microsoft Learn
- 📚 **Comprehensive**: Combines official docs with practical examples
- 🎯 **Accurate**: No outdated APIs or deprecated methods
- 🔗 **Authoritative**: Direct citations to official Microsoft sources  
- ⚡ **Real-time**: Includes latest features and updates
- 💼 **Enterprise Ready**: Built for production Office Scripts development

## What's included in the template

| Folder       | Contents                                            |
| - | - |
| `.vscode`    | VSCode files for debugging                          |
| `appPackage` | Templates for the application manifest        |
| `env`        | Environment files                                   |
| `infra`      | Templates for provisioning Azure resources          |
| `src`        | The source code for the application                 |

The following files can be customized and demonstrate an example implementation to get you started.

| File                                 | Contents                                           |
| - | - |
|`src/index.ts`| Application entry point.|
|`src/config.ts`| Defines the environment variables.|
|`src/app/app.ts`| Main application code with MCP integration.|
|`src/app/microsoftLearnMCPService.ts`| Live Microsoft Learn MCP access.|
|`src/app/officeScriptsService.ts`| Office Scripts expertise service.|
|`src/app/instructions.txt`| Specialized Office Scripts prompts.|
|`src/data/*.md`| Office Scripts knowledge base.|

Your Office Scripts agent is now powered by **chain of thought reasoning and live Microsoft Learn integration** - ensuring you get transparent, well-reasoned, and always-current assistance for Excel automation! 🧠🚀

## 🏃‍♂️ Quick Start Examples  

Ask any Office Scripts question and get enhanced chain of thought responses:

```json
// Example enhanced response includes:
{
  "chainOfThought": {
    "analysis": "User needs analysis and requirement identification",
    "planning": "Strategic approach and implementation roadmap",
    "reasoning": "Step-by-step technical logic and API decisions", 
    "validation": "Edge cases, error handling, and best practices",
    "synthesis": "Complete solution bringing all elements together"
  },
  "results": [{
    "answer": "Comprehensive solution with current API usage and live examples",
    "citationTitle": "Microsoft Learn - Office Scripts (Live MCP)",
    "citationContent": "Current Microsoft documentation and best practices"
  }]
}
```

## 📖 Learn More

- [Chain of Thought Guide](./CHAIN_OF_THOUGHT_GUIDE.md) - Complete guide to transparent reasoning capabilities
- [MCP Integration Guide](./MCP_INTEGRATION_GUIDE.md) - Complete guide to Microsoft Learn MCP integration  
- [Office Scripts Documentation](https://learn.microsoft.com/en-us/office/dev/scripts/) - Official Microsoft Learn resources
- [Microsoft 365 Agents Toolkit](https://aka.ms/teams-toolkit) - Build intelligent agents for Microsoft 365

The following are Microsoft 365 Agents Toolkit specific project files. You can [visit a complete guide on Github](https://github.com/OfficeDev/TeamsFx/wiki/Teams-Toolkit-Visual-Studio-Code-v5-Guide#overview) to understand how Microsoft 365 Agents Toolkit works.

| File                                 | Contents                                           |
| - | - |
|`m365agents.yml`|This is the main Microsoft 365 Agents Toolkit project file. The project file defines two primary things:  Properties and configuration Stage definitions. |
|`m365agents.local.yml`|This overrides `m365agents.yml` with actions that enable local execution and debugging.|
|`m365agents.playground.yml`| This overrides `m365agents.yml` with actions that enable local execution and debugging in Microsoft 365 Agents Playground.|

## Extend the template

To extend the Basic AI Chatbot template with more AI capabilities, explore [Teams AI library V2 documentation](https://aka.ms/m365-agents-toolkit/teams-agent-extend-ai).

## Additional information and references

- [Microsoft 365 Agents Toolkit Documentations](https://docs.microsoft.com/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
- [Microsoft 365 Agents Toolkit Samples](https://github.com/OfficeDev/TeamsFx-Samples)