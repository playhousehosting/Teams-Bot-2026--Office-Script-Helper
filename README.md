# Office Scripts Agent with Chain of Thought Reasoning & Live Microsoft Learn Integration 🧠🚀

> **The most advanced Office Scripts AI assistant available** - combining sophisticated chain of thought reasoning with live Microsoft Learn documentation for transparent, expert-level Excel automation assistance.

This Microsoft 365 agent specializes in helping you create, debug, and optimize Office Scripts for Excel automation. **Enhanced with sophisticated chain of thought reasoning and live Microsoft Learn MCP server integration** for transparent, step-by-step problem solving with always up-to-date documentation and code examples.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![TypeScript](https://img.shields.io/badge/TypeScript-007ACC?style=flat&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Teams](https://img.shields.io/badge/Microsoft%20Teams-6264A7?style=flat&logo=microsoft-teams&logoColor=white)](https://teams.microsoft.com/)
[![Office Scripts](https://img.shields.io/badge/Office%20Scripts-217346?style=flat&logo=microsoft-excel&logoColor=white)](https://learn.microsoft.com/en-us/office/dev/scripts/)

---

## 📖 Table of Contents

- [🎯 Overview](#-overview)
- [🌟 Key Features](#-key-features)
- [🚀 Quick Start Guide](#-quick-start-guide)
- [📋 Prerequisites](#-prerequisites)
- [⚙️ Installation & Setup](#️-installation--setup)
- [🏃‍♂️ Running the Agent](#️-running-the-agent)
- [💡 Example Interactions](#-example-interactions)
- [🔧 Advanced Configuration](#-advanced-configuration)
- [🛠️ Troubleshooting](#️-troubleshooting)
- [📚 Documentation](#-documentation)
- [🤝 Contributing](#-contributing)

---

## 🎯 Overview

This agent represents the **cutting edge of AI-powered Office Scripts development assistance**, featuring:

- **🧠 Transparent Problem Solving**: See exactly how the AI thinks through complex Office Scripts challenges
- **📚 Live Documentation**: Real-time access to current Microsoft Learn resources
- **⚙️ Expert Automation**: Professional-grade Excel automation guidance
- **🎨 Beautiful Interface**: Clean, modern chain of thought display
- **💼 Enterprise Ready**: Production-quality architecture and error handling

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

---

## 📋 Prerequisites

### System Requirements
| Component | Version | Download Link | Notes |
|-----------|---------|---------------|-------|
| **Node.js** | 20 or 22 | [Download](https://nodejs.org/) | LTS versions only |
| **npm** | ≥8.0.0 | Included with Node.js | Package manager |
| **Git** | Latest | [Download](https://git-scm.com/) | Version control |
| **VS Code** | Latest | [Download](https://code.visualstudio.com/) | Recommended editor |

### Microsoft 365 Requirements
- **Microsoft 365 Business or Enterprise license** with Office Scripts enabled
- **Teams Admin permissions** (for deployment to Teams)
- **Excel for Web** access (where Office Scripts execute)
- **OpenAI API account** ([Get API Key](https://platform.openai.com/))

### Required Extensions
- **[Microsoft 365 Agents Toolkit](https://aka.ms/teams-toolkit)** v5.0.0+ for VS Code
- **[Teams Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)** (optional, for command line)

### Environment Verification
```bash
# Check your versions before starting
node --version    # Should show v20.x.x or v22.x.x
npm --version     # Should be 8.0.0 or higher
git --version     # Any recent version works
code --version    # VS Code version
```

---

## ⚙️ Installation & Setup

### Method 1: Quick Start (Recommended for Beginners)
```bash
# 1. Clone the repository
git clone https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper.git
cd Teams-Bot-2026--Office-Script-Helper

# 2. Install dependencies
npm install

# 3. Setup environment file
copy env\.env.playground.example env\.env.playground.user

# 4. Add your OpenAI API key to env/.env.playground.user
# SECRET_OPENAI_API_KEY=your-openai-key-here

# 5. Verify installation
npm run build
```

### Method 2: VS Code Integration Setup
1. **Open VS Code** and install the **Microsoft 365 Agents Toolkit** extension
2. **Clone this repository** or download ZIP and extract
3. **Open folder** in VS Code: File → Open Folder → Select the project directory
4. **Install dependencies**:
   ```bash
   npm install
   ```
5. **Configure environment**:
   - Copy `env/.env.playground.example` to `env/.env.playground.user`
   - Add your OpenAI API key: `SECRET_OPENAI_API_KEY=your-key-here`

### Environment Configuration Options

#### For Playground Testing (Recommended First Start)
```env
# File: env/.env.playground.user
SECRET_OPENAI_API_KEY=your-openai-api-key-here
OPENAI_MODEL_NAME=gpt-4o
SECRET_OPENAI_ENDPOINT=https://api.openai.com/v1
```

#### For Production Deployment  
```env
# File: env/.env.local.user
SECRET_OPENAI_API_KEY=your-openai-api-key-here
MICROSOFT_APP_ID=your-teams-app-id
MICROSOFT_APP_PASSWORD=your-teams-app-password
```

---

## 🏃‍♂️ Running the Agent

### Option 1: Microsoft 365 Agents Playground (Best for First-Time Users)

> **⭐ Recommended**: Perfect for testing without Teams deployment complexity

**Using VS Code (Easiest)**:
1. **Open VS Code** in your project folder
2. **Press F5** or click the debug icon
3. **Select "Debug in Microsoft 365 Agents Playground"**
4. **Wait for browser** to open automatically
5. **Start chatting** with your Office Scripts agent!

**Using Terminal**:
```bash
# Start playground mode
npm run dev:teamsfx:testtool

# In another terminal, launch the playground
npm run dev:teamsfx:launch-testtool
```

**Expected Output**:
```
✅ Agent is running on http://localhost:3978
✅ Playground launched in browser
✅ Ready to chat about Office Scripts!
```

### Option 2: Local Development Mode

**For development and debugging**:
```bash
# Start local development server
npm run dev

# Or use VS Code Tasks
# Ctrl+Shift+P → "Tasks: Run Task" → "Start Agent Locally"
```

### Option 3: Teams Integration (Advanced Users)

**Deploy to Microsoft Teams**:
```bash
# Provision resources and deploy
npm run provision
npm run deploy

# Or use VS Code
# Press F5 → Select "Start Agent in Desktop Client"
```

---

## 💡 First Steps & Example Interactions

### Your First Conversation

Once the agent is running, try these example questions:

#### **Beginner Questions**
```
🔰 "How do I create my first Office Script?"
🔰 "What is the basic structure of an Office Script?"
🔰 "How do I read data from an Excel cell?"
```

#### **Intermediate Questions**  
```
⚙️ "Create a script to format a data table with borders and colors"
⚙️ "How do I loop through rows and calculate totals?"
⚙️ "Debug this Office Script error: [paste your code]"
```

#### **Advanced Questions**
```
🚀 "Optimize my Office Script for processing 10,000+ rows"
🚀 "Create a script that integrates with Power Automate"
🚀 "How do I handle errors and implement retry logic?"
```

### Chain of Thought Example Response

When you ask a question, you'll see transparent reasoning like this:

```markdown
🧠 **Chain of Thought Reasoning**

📊 **Analysis**
- User wants to create a table formatting script
- Needs to handle borders, colors, and styling
- Should be reusable and error-resistant

⚡ **Planning**  
- Use ExcelScript.Range object for selection
- Apply borders using RangeBorder interface
- Set colors using RangeFormat properties
- Add error handling for edge cases

🔧 **Implementation Strategy**
- Get worksheet and data range
- Apply borders using getBorder() method
- Set background colors with setFill()
- Format headers differently from data rows

✅ **Validation & Best Practices**
- Check if range exists before formatting
- Handle empty ranges gracefully
- Use efficient bulk operations
- Follow Microsoft's recommended patterns

🎯 **Solution**
[Complete, working Office Script with explanations]
```

---

## 🔧 Advanced Configuration

### Custom OpenAI Settings
```env
# Use different model
OPENAI_MODEL_NAME=gpt-4o-mini

# Custom endpoint (for Azure OpenAI)
SECRET_OPENAI_ENDPOINT=https://your-resource.openai.azure.com/
OPENAI_API_VERSION=2024-02-01
```

### Microsoft Learn MCP Integration

The agent automatically uses live Microsoft documentation. To configure:

```typescript
// src/app/microsoftLearnMCPService.ts
export class MicrosoftLearnMCPService {
  // Customize search parameters
  private readonly searchConfig = {
    maxResults: 10,
    includeCodeSamples: true,
    officialOnly: true
  };
}
```

### Performance Tuning
```env
# Optimize for faster responses
OPENAI_MAX_TOKENS=2000
RESPONSE_TIMEOUT=30000
ENABLE_CACHING=true
```

---

## 🛠️ Troubleshooting

### Common Issues & Solutions

#### ❌ "Node.js version not supported"
```bash
# Check your Node.js version
node --version

# If not v20 or v22, download from https://nodejs.org/
# Install LTS version only
```

#### ❌ "OpenAI API key not found"
```bash
# Verify your environment file exists
ls env/.env.playground.user

# Check the file contains your key
cat env/.env.playground.user
# Should show: SECRET_OPENAI_API_KEY=sk-...

# If missing, create the file:
echo "SECRET_OPENAI_API_KEY=your-key-here" > env/.env.playground.user
```

#### ❌ "Port 3978 already in use"
```bash
# Find what's using the port
netstat -ano | findstr :3978

# Kill the process (replace PID with actual process ID)
taskkill /PID <PID> /F

# Or use different port in configuration
```

#### ❌ "Microsoft 365 Agents Toolkit not found"
1. **Open VS Code Extensions** (Ctrl+Shift+X)
2. **Search**: "Microsoft 365 Agents Toolkit"  
3. **Install** the official extension
4. **Reload VS Code** (Ctrl+Shift+P → "Developer: Reload Window")

#### ❌ "Build errors in TypeScript"
```bash
# Clean and reinstall dependencies
rm -rf node_modules package-lock.json
npm install

# Rebuild the project
npm run build

# Check for TypeScript errors
npm run lint
```

### Debug Mode
```bash
# Run with verbose logging
DEBUG=* npm run dev

# Check agent logs
tail -f logs/agent.log

# Test specific functions
npm run test -- --verbose
```

### Getting Help

If you're still stuck:
1. **Check the logs**: Look at console output for detailed error messages
2. **Verify prerequisites**: Ensure all required software is installed correctly
3. **Check environment**: Verify your `.env` files have correct values
4. **Test step-by-step**: Start with playground mode before trying Teams integration
5. **GitHub Issues**: [Create an issue](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/issues) with your error details

---

## 🎯 Quick Start Summary

**For absolute beginners**, follow these exact steps:

```bash
# 1. Download and setup
git clone https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper.git
cd Teams-Bot-2026--Office-Script-Helper
npm install

# 2. Add your OpenAI key
copy env\.env.playground.example env\.env.playground.user
# Edit env/.env.playground.user and add: SECRET_OPENAI_API_KEY=your-key-here

# 3. Run in playground mode
# Open VS Code, press F5, select "Debug in Microsoft 365 Agents Playground"

# 4. Start asking Office Scripts questions!
```

**Expected result**: Browser opens with playground interface where you can chat with your Office Scripts expert agent featuring chain of thought reasoning and live Microsoft Learn integration! 🧠🚀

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

---

## 🏗️ Technical Architecture

### **High-Level Architecture**
```mermaid
graph TD
    A[User Question] --> B[Teams AI Library]
    B --> C[Chain of Thought Service]
    C --> D[Office Scripts Service] 
    D --> E[Microsoft Learn MCP]
    E --> F[Live Documentation]
    F --> G[Enhanced Response]
    
    B --> H[OpenAI GPT-4o]
    H --> I[AI Response]
    I --> G
```

### **MCP Integration Layer**
```typescript
// Live Microsoft Learn access through MCP server architecture
interface MCPIntegration {
  microsoft_docs_search: "Real-time documentation search",
  microsoft_code_sample_search: "Current TypeScript examples",  
  microsoft_docs_fetch: "Complete documentation pages",
  auto_enhancement: "Automatic response enrichment"
}
```

### **Project Structure**
```
📁 Teams-Bot-2026--Office-Script-Helper/
├── 📂 src/
│   ├── 📂 app/
│   │   ├── 🎯 app.ts                           # Main agent with MCP integration
│   │   ├── 🔄 chainOfThoughtService.ts         # 5-phase reasoning system  
│   │   ├── 📚 microsoftLearnMCPService.ts      # Live Microsoft Learn access
│   │   ├── ⚙️ officeScriptsService.ts          # Office Scripts expertise
│   │   └── 📝 instructions.txt                 # Specialized prompts
│   ├── 📂 data/                                # Curated knowledge base
│   │   ├── 📖 Office_Scripts_Fundamentals.md
│   │   ├── 🚀 Office_Scripts_Advanced_Examples.md  
│   │   └── 📋 Office_Scripts_API_Reference.md
│   ├── 🔧 config.ts                            # Environment configuration
│   └── 🚪 index.ts                             # Application entry point
├── 📂 appPackage/                              # Teams app manifest
├── 📂 env/                                     # Environment files
├── 📂 infra/                                   # Azure deployment templates
├── 📋 package.json                             # Dependencies and scripts
└── 📖 README.md                                # This comprehensive guide
```

### **Core Services Deep Dive**

#### **Chain of Thought Service** 
```typescript
interface ChainOfThoughtPhases {
  analysis: "Requirement analysis and constraint identification",
  planning: "Strategic approach and implementation roadmap", 
  reasoning: "Step-by-step technical logic and API decisions",
  validation: "Edge cases, error handling, and best practices",
  synthesis: "Complete solution bringing all elements together"
}
```

#### **Microsoft Learn MCP Service**
```typescript
class MicrosoftLearnMCPService {
  // Live documentation retrieval
  async searchOfficeScriptsDocumentation(query: string)
  async getOfficeScriptsCodeSamples(topic: string)  
  async getComprehensiveContext(userQuery: string)
  
  // Automatic enhancement pipeline
  private enhanceWithLiveContent(response: string)
  private addOfficialCitations(content: any[])
}
```

#### **Office Scripts Service**
```typescript
class OfficeScriptsService {
  // Expert knowledge base
  private knowledgeBase: OfficeScriptsKnowledge[]
  
  // Specialized assistance
  async getOfficeScriptsGuidance(query: string)
  async searchKnowledgeBase(keywords: string[])
  private analyzeComplexity(query: string)
}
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

---

## 📊 Response Enhancement Pipeline

### **Enhanced Response Structure**
```json
{
  "chainOfThought": {
    "analysis": "🔍 User needs analysis and requirement identification",
    "planning": "⚡ Strategic approach and implementation roadmap",
    "reasoning": "🔧 Step-by-step technical logic and API decisions", 
    "validation": "✅ Edge cases, error handling, and best practices",
    "synthesis": "🎯 Complete solution bringing all elements together"
  },
  "liveEnhancement": {
    "microsoftLearnContent": "📚 Current documentation and API updates",
    "codeExamples": "💻 Latest TypeScript samples from Microsoft",
    "bestPractices": "🏆 Updated guidance and recommendations",
    "citations": "🔗 Direct links to official Microsoft Learn sources"
  },
  "response": {
    "answer": "Complete solution with reasoning, live content, and citations",
    "complexity": "Beginner | Intermediate | Advanced",
    "estimatedTime": "Implementation time estimate",
    "prerequisites": "Required knowledge or setup steps"
  }
}
```

### **Quality Assurance Features**

#### **Automatic Validation**
- ✅ **Syntax Checking**: All code examples validated for TypeScript/Office Scripts syntax
- ✅ **API Currency**: Verified against latest Microsoft Learn documentation  
- ✅ **Best Practices**: Compliance with Microsoft's recommended patterns
- ✅ **Error Prevention**: Common pitfalls identified and solutions provided

#### **Response Enrichment**
- 🔄 **Live Documentation**: Real-time Microsoft Learn content integration
- 📚 **Comprehensive Context**: Both official docs and curated expertise  
- 🎯 **Targeted Solutions**: Responses tailored to user's expertise level
- 🔗 **Official Citations**: Direct links to Microsoft Learn sources

---

## 🧪 Testing & Development

### **Testing Your Setup**
```bash
# Run comprehensive tests
npm test

# Test specific functionality
npm run test:chain-of-thought
npm run test:mcp-integration  
npm run test:office-scripts

# Performance testing
npm run test:performance
```

### **Development Workflow**
```bash
# 1. Start development mode with hot reloading
npm run dev

# 2. Make your changes to source files
# Files automatically rebuild on save

# 3. Test your changes
npm run test

# 4. Lint code quality
npm run lint

# 5. Build for deployment
npm run build
```

### **Available Scripts**
| Script | Purpose | When to Use |
|--------|---------|-------------|
| `npm run dev` | Development server with hot reload | Active development |
| `npm run dev:playground` | Playground testing environment | Safe testing |
| `npm run build` | Production build | Pre-deployment |  
| `npm run test` | Full test suite | Quality assurance |
| `npm run lint` | Code quality check | Code standards |
| `npm run clean` | Clean build artifacts | Troubleshooting |

---

## 🔒 Security & Best Practices

### **Environment Security**
```bash
# ✅ DO: Use environment files for secrets
SECRET_OPENAI_API_KEY=your-key-here

# ❌ DON'T: Hardcode secrets in source code
const apiKey = "sk-1234567890abcdef"; // NEVER do this
```

### **API Key Management**
```env
# Production security checklist:
# ✅ Store API keys in environment variables
# ✅ Use different keys for dev/staging/production  
# ✅ Rotate keys regularly
# ✅ Monitor API usage and costs
# ✅ Implement rate limiting
```

### **Code Quality Standards**
- **TypeScript Strict Mode**: Enabled for type safety
- **ESLint Rules**: Enforced coding standards  
- **Error Handling**: Comprehensive try/catch blocks
- **Input Validation**: All user inputs sanitized
- **Logging**: Structured logging for debugging

---

## 🚀 Deployment Options

### **Local Development**
```bash
# Quick local testing
npm run dev
# ✅ Fast development cycle
# ✅ Immediate feedback
# ❌ Limited Teams integration
```

### **Microsoft 365 Agents Playground**  
```bash
# Safe testing environment
npm run dev:playground
# ✅ Full agent testing without deployment
# ✅ Realistic Teams-like interface
# ✅ No production impact
# ✅ Perfect for demos
```

### **Teams Integration (Sandbox)**
```bash
# Deploy to Teams sandbox
npm run deploy:sandbox
# ✅ Full Teams experience
# ✅ Safe testing environment  
# ❌ Requires Teams admin approval
```

### **Production Deployment**
```bash
# Production deployment 
npm run deploy:prod
# ✅ Full production features
# ✅ Enterprise-ready scaling
# ❌ Requires comprehensive testing
# ❌ Requires Teams admin approval
```

---

## 📈 Performance & Scalability

### **Response Time Optimization**
```typescript
// Optimized for sub-2-second responses
const performanceConfig = {
  maxTokens: 2000,           // Balanced response length
  temperature: 0.1,          // Consistent, focused responses  
  timeout: 30000,           // 30-second timeout
  caching: true,            // Enable response caching
  parallelProcessing: true  // Concurrent MCP calls
};
```

### **Scalability Features**
- **Stateless Architecture**: Scales horizontally without session dependencies
- **Efficient Caching**: Reduces API calls and improves response times
- **Rate Limiting**: Prevents API abuse and manages costs
- **Error Recovery**: Graceful degradation when services are unavailable

### **Cost Management** 
```env
# Monitor and control OpenAI costs
OPENAI_MAX_TOKENS=2000      # Limit response length
ENABLE_CACHING=true         # Reduce duplicate API calls
RATE_LIMIT_RPM=60          # Requests per minute limit
COST_ALERT_THRESHOLD=50     # Alert at $50/month
```

---

## � Documentation & Resources

### **Project Documentation**
| Guide | Description | Audience |
|-------|-------------|----------|
| 🧠 [Chain of Thought Guide](./docs/CHAIN_OF_THOUGHT_GUIDE.md) | Complete guide to transparent reasoning | Developers & AI enthusiasts |
| 🔄 [MCP Integration Guide](./docs/MCP_INTEGRATION_GUIDE.md) | Microsoft Learn MCP server integration | Technical implementers |
| ⚙️ [Office Scripts Examples](./docs/OFFICE_SCRIPTS_EXAMPLES.md) | Comprehensive code examples | Script developers |
| 🚀 [Deployment Guide](./docs/DEPLOYMENT_GUIDE.md) | Production deployment steps | DevOps teams |
| 🐛 [Troubleshooting Guide](./docs/TROUBLESHOOTING.md) | Common issues and solutions | All users |

### **Official Microsoft Resources**
- 📖 [Office Scripts Documentation](https://learn.microsoft.com/en-us/office/dev/scripts/) - Official Microsoft Learn
- 🛠️ [Microsoft 365 Agents Toolkit](https://aka.ms/teams-toolkit) - Agent development platform
- 💻 [TypeScript for Office Scripts](https://learn.microsoft.com/en-us/office/dev/scripts/develop/typescript-restrictions) - Language reference
- 🔗 [Power Automate Integration](https://learn.microsoft.com/en-us/office/dev/scripts/develop/power-automate-integration) - Workflow automation
- 🎓 [Office Scripts Learning Path](https://learn.microsoft.com/en-us/training/paths/excel-office-scripts/) - Comprehensive tutorials

### **Community & Support**
- 🐙 [GitHub Repository](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper) - Source code & issues
- 💬 [GitHub Discussions](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/discussions) - Community Q&A
- 🐛 [Issue Tracker](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/issues) - Bug reports & features
- 📧 [Microsoft Tech Community](https://techcommunity.microsoft.com/t5/office-scripts/ct-p/OfficeScripts) - Official support

---

## 🤝 Contributing

We welcome contributions from the community! Here's how you can help make this agent even better:

### **Ways to Contribute**
- 🐛 **Report Bugs**: Found an issue? [Create a bug report](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/issues/new?template=bug_report.md)
- 💡 **Request Features**: Have an idea? [Suggest an enhancement](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/issues/new?template=feature_request.md)  
- 📝 **Improve Documentation**: Help make our docs clearer and more comprehensive
- 💻 **Code Contributions**: Submit pull requests for bug fixes or new features
- 🧪 **Testing**: Help test new features and provide feedback

### **Development Setup**
```bash
# 1. Fork the repository on GitHub
# 2. Clone your fork locally
git clone https://github.com/YOUR_USERNAME/Teams-Bot-2026--Office-Script-Helper.git
cd Teams-Bot-2026--Office-Script-Helper

# 3. Install dependencies
npm install

# 4. Create a feature branch
git checkout -b feature/amazing-new-feature

# 5. Make your changes and test
npm run dev
npm run test
npm run lint

# 6. Commit and push
git add .
git commit -m "feat: add amazing new feature"
git push origin feature/amazing-new-feature

# 7. Create a pull request on GitHub
```

### **Contribution Guidelines**
- ✅ **Code Style**: Follow existing TypeScript/ESLint conventions
- ✅ **Testing**: Add tests for new functionality  
- ✅ **Documentation**: Update relevant documentation
- ✅ **Commits**: Use conventional commit messages
- ✅ **Reviews**: All PRs require review before merging

### **Code of Conduct**
We are committed to providing a welcoming and inclusive experience. Please read our [Code of Conduct](./CODE_OF_CONDUCT.md) before contributing.

---

## 🆘 Support & Help

### **Getting Help**
1. **📖 Check Documentation**: Start with this comprehensive README
2. **🔍 Search Issues**: Look for existing solutions in [GitHub Issues](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/issues)
3. **💬 Ask Community**: Use [GitHub Discussions](https://github.com/playhousehosting/Teams-Bot-2026--Office-Script-Helper/discussions) for Q&A
4. **🐛 Report Bugs**: Create detailed bug reports with reproduction steps
5. **📧 Contact Maintainers**: For security issues or private concerns

### **Frequently Asked Questions**

**Q: Can I use this agent with Azure OpenAI instead of OpenAI?**  
A: Yes! Update your environment configuration:
```env
SECRET_OPENAI_ENDPOINT=https://your-resource.openai.azure.com/
OPENAI_API_VERSION=2024-02-01
```

**Q: How do I deploy this to my organization's Teams?**  
A: Follow our [Deployment Guide](./docs/DEPLOYMENT_GUIDE.md) for step-by-step instructions including admin approval processes.

**Q: Can I customize the chain of thought reasoning?**  
A: Absolutely! Modify `src/app/chainOfThoughtService.ts` to adjust the reasoning phases and prompts.

**Q: Is this agent secure for enterprise use?**  
A: Yes, the agent follows Microsoft security best practices and doesn't store sensitive data. See our [Security Guide](./docs/SECURITY.md).

**Q: How much does it cost to run?**  
A: Costs depend on usage and your OpenAI plan. Typical usage is $5-20/month for moderate use. Monitor usage in your OpenAI dashboard.

---

## 📄 License & Legal

### **License**
This project is licensed under the **MIT License** - see the [LICENSE](LICENSE) file for details.

### **Third-Party Licenses**
- **Microsoft 365 Agents Toolkit**: Microsoft License
- **OpenAI API**: OpenAI Terms of Service  
- **Node.js Dependencies**: Various open source licenses (see package.json)

### **Disclaimer**
This agent is an independent project and is not officially endorsed by Microsoft. Office Scripts and Microsoft 365 are trademarks of Microsoft Corporation.

---

## 🏆 Acknowledgments

### **Special Thanks**
- 🙏 **Microsoft Office Scripts Team** for the excellent platform and documentation
- 🎯 **Microsoft 365 Agents Toolkit Team** for the powerful development framework  
- 🧠 **OpenAI** for the GPT-4o model that powers our chain of thought reasoning
- 👥 **Open Source Community** for inspiration and best practices
- 🔍 **Beta Testers** who provided valuable feedback during development

### **Built With**
- ⚡ [Microsoft 365 Agents Toolkit](https://aka.ms/teams-toolkit) - Agent development platform
- 🧠 [OpenAI GPT-4o](https://openai.com/gpt-4) - Advanced language model
- 📚 [Microsoft Learn MCP](https://github.com/microsoft/mcp-server) - Live documentation
- 💻 [TypeScript](https://www.typescriptlang.org/) - Type-safe JavaScript
- 🚀 [Node.js](https://nodejs.org/) - JavaScript runtime

---

## 🎯 Project Status & Roadmap

### **Current Status: Production Ready** ✅
- ✅ Chain of thought reasoning fully implemented
- ✅ Microsoft Learn MCP integration active  
- ✅ Comprehensive Office Scripts knowledge base
- ✅ Professional UI with enhanced formatting
- ✅ Full test coverage and documentation
- ✅ Enterprise security compliance

### **Upcoming Features** 🚧
- 🔄 **Enhanced MCP Integration**: More Microsoft Learn endpoints
- 📊 **Analytics Dashboard**: Usage statistics and performance metrics
- 🎨 **UI Themes**: Customizable chain of thought display styles  
- 🔗 **Power Platform Integration**: Enhanced Power Automate connectivity
- 📱 **Mobile Optimization**: Better experience on mobile Teams clients
- 🌍 **Multi-language Support**: Localization for global teams

### **Version History**
- **v2.0.0** (Current) - Chain of thought reasoning + MCP integration
- **v1.5.0** - Enhanced Office Scripts knowledge base
- **v1.0.0** - Initial release with basic Office Scripts assistance

---

**Ready to revolutionize your Excel automation with AI-powered Office Scripts assistance?** 🚀

Get started now with transparent chain of thought reasoning and always-current Microsoft Learn integration!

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