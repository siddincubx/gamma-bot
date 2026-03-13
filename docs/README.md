# Gamma Bot Documentation

Welcome to the Gamma Bot documentation. This bot integrates with Microsoft Teams to provide proposal refinement capabilities powered by AI.

## Documentation Index

### Getting Started

- **[Local Development Guide](./LOCAL_DEVELOPMENT.md)**  
  Learn how to run and test the bot locally using Bot Framework Emulator.

- **[Azure Deployment Guide](./AZURE_DEPLOYMENT.md)**  
  Complete guide for deploying the bot to Azure and Microsoft Teams.

## Quick Start

### Local Development (5 minutes)

1. **Install dependencies:**
   ```bash
   npm install
   ```

2. **Start FastAPI backend:**
   ```bash
   cd ../gamma-agent-server
   .venv\Scripts\Activate.ps1
   # Start your FastAPI server
   ```

3. **Start the bot:**
   ```bash
   npm run dev:local
   ```

4. **Test in Bot Framework Emulator:**
   - Open Bot Framework Emulator
   - Connect to `http://localhost:3978/api/messages` (blank credentials)
   - Send `/hi` to test

### Azure Deployment (30 minutes)

1. Install [Teams Toolkit](https://marketplace.visualstudio.com/items?itemName=TeamsDevApp.ms-teams-vscode-extension) for VS Code

2. Sign in to Azure and Microsoft 365

3. Provision resources:
   ```bash
   npm run teamsfx provision --env dev
   ```

4. Configure backend URL in Azure App Service

5. Deploy:
   ```bash
   npm run teamsfx deploy --env dev
   ```

6. Upload app manifest to Teams

See [Azure Deployment Guide](./AZURE_DEPLOYMENT.md) for detailed steps.

## Project Structure

```
gamma-bot/
├── index.ts              # Entry point for Azure/Teams deployment
├── index.local.ts        # Entry point for local Bot Framework testing
├── app.ts                # Bot logic using Teams SDK (Azure)
├── config.ts             # Configuration management
├── apiClient.ts          # FastAPI backend integration
├── package.json          # Dependencies and scripts
├── tsconfig.json         # TypeScript configuration
│
├── appPackage/           # Teams app manifest and metadata
│   ├── manifest.json     # Teams app definition
│   └── build/            # Built app packages
│
├── env/                  # Environment-specific configuration
│   ├── .env.dev          # Development environment
│   └── .env.playground   # Playground environment
│
├── docs/                 # Documentation (you are here)
│   ├── README.md
│   ├── LOCAL_DEVELOPMENT.md
│   └── AZURE_DEPLOYMENT.md
│
└── infra/                # Azure infrastructure as code
    └── azure.bicep       # Azure resource definitions
```

## Bot Commands

### Available Commands

| Command | Description | Environment |
|---------|-------------|-------------|
| `/hi` | Health check - tests connection to Proposal Agent API | All |
| `/state` | View current conversation state | All |
| `/count` | Show message counter | All |
| `/diag` | Display activity diagnostics (JSON) | All |
| `/runtime` | Show Node.js and SDK version | All |
| `/reset` | Clear conversation state | All |
| `/refine-proposal` | Generate refined proposal from feedback | All (requires linked project) |

### Command Examples

**Test API Connection:**
```
/hi
```

**Send Feedback and Refine:**
```
User: Add security features
User: Include data encryption
User: /refine-proposal
```

## Architecture Overview

### Two Deployment Modes

The bot runs in two different modes depending on the environment:

#### 1. Local Development Mode
- **Entry:** `index.local.ts`
- **SDK:** `botbuilder` (Bot Framework SDK)
- **Server:** Restify
- **Auth:** No authentication (blank credentials)
- **Testing:** Bot Framework Emulator
- **Use Case:** Rapid development and testing

#### 2. Azure/Teams Mode
- **Entry:** `index.ts` → `app.ts`
- **SDK:** `@microsoft/teams.apps` (Teams SDK)
- **Server:** Teams SDK built-in HTTP server
- **Auth:** Azure Managed Identity
- **Testing:** Microsoft Teams
- **Use Case:** Production deployment

### Component Diagram

```
┌─────────────────────────────────────────────────────────────┐
│                     Microsoft Teams                         │
│                   (or Bot Framework Emulator)               │
└─────────────────────────┬───────────────────────────────────┘
                          │
                          │ Bot Protocol (HTTP POST)
                          │
┌─────────────────────────▼───────────────────────────────────┐
│                     Gamma Bot Server                        │
│  ┌────────────────────────────────────────────────────────┐ │
│  │  Mode Selection (index.ts / index.local.ts)           │ │
│  └───────┬────────────────────────────────┬───────────────┘ │
│          │                                │                  │
│  ┌───────▼────────┐             ┌────────▼────────┐        │
│  │ Local Dev Mode │             │ Azure/Teams Mode│        │
│  │ (botbuilder)   │             │ (teams.apps)    │        │
│  │ No Auth        │             │ Managed Identity│        │
│  └───────┬────────┘             └────────┬────────┘        │
│          │                                │                  │
│  ┌───────▼────────────────────────────────▼───────────────┐ │
│  │        Message Handler & Command Router               │ │
│  │  • /hi → API health check                            │ │
│  │  • /refine-proposal → Generate proposal              │ │
│  │  • Regular messages → Track in buffer                │ │
│  └────────────────────────┬──────────────────────────────┘ │
└───────────────────────────┼────────────────────────────────┘
                            │
                            │ HTTPS (API Client)
                            │
┌───────────────────────────▼────────────────────────────────┐
│              Proposal Agent API (FastAPI)                  │
│  ┌──────────────────────────────────────────────────────┐  │
│  │  Endpoints:                                          │  │
│  │  • GET  /hi                                          │  │
│  │  • GET  /project-by-conversation/{conversation_id}   │  │
│  │  • POST /generate                                    │  │
│  └──────────────────────────────────────────────────────┘  │
└────────────────────────────────────────────────────────────┘
```

## Key Features

### 1. Dual-Mode Operation
- Seamlessly switch between local development and production deployment
- Same bot logic, different authentication and hosting layers

### 2. Stateful Conversations
- Tracks messages since last proposal
- Remembers project associations
- Maintains message counters

### 3. FastAPI Integration
- Health checks (`/hi`)
- Project lookup by conversation ID
- Proposal generation with feedback messages

### 4. Error Handling
- Graceful API failure messages
- User-friendly error descriptions
- Detailed logging for debugging

## Environment Variables

### Local Development
Set via npm script (`npm run dev:local`):
```bash
LOCAL_DEV=true
AGENT_API_URL=http://localhost:8000
PORT=3978
```

### Azure Deployment
Set in Azure App Service Configuration:
```bash
CLIENT_ID=<azure-bot-app-id>
TENANT_ID=<azure-tenant-id>
BOT_TYPE=UserAssignedMsi
AGENT_API_URL=https://your-api.azurewebsites.net
PORT=3978
```

## Common Tasks

### Add a New Command

1. **Edit the message handler** in `index.local.ts` (local) or `app.ts` (Azure):

```typescript
if (text === "/mycommand") {
  await context.sendActivity("My custom response");
  return;
}
```

2. **Test locally** with Bot Framework Emulator

3. **Deploy to Azure** when ready

### Modify API Integration

1. **Add new API function** in `apiClient.ts`:

```typescript
export async function myNewApiCall(): Promise<MyResponse> {
  const response = await fetch(`${AGENT_API_URL}/my-endpoint`);
  return await response.json();
}
```

2. **Import and use** in message handler:

```typescript
import { myNewApiCall } from "./apiClient";

if (text === "/mycommand") {
  const result = await myNewApiCall();
  await context.sendActivity(JSON.stringify(result));
}
```

### Update Teams App Manifest

1. **Edit** `appPackage/manifest.json`

2. **Update app metadata:**
   - Name, description, icons
   - Bot commands (for command suggestions in Teams)
   - Permissions and capabilities

3. **Rebuild package:**
   ```bash
   # Teams Toolkit will rebuild on next deploy
   npm run teamsfx deploy --env dev
   ```

## Troubleshooting

### Local Development Issues

| Problem | Solution |
|---------|----------|
| 401 errors in Emulator | Ensure using `npm run dev:local` and blank credentials |
| Port already in use | Kill process on port 3978: `netstat -ano \| findstr :3978` |
| API connection fails | Verify FastAPI server running: `curl localhost:8000/hi` |
| TypeScript errors | Run `npm install` and `npm run build` |

### Azure Deployment Issues

| Problem | Solution |
|---------|----------|
| Bot doesn't respond | Check App Service logs, verify endpoint URL in Bot Service |
| 401 errors in Teams | Verify Managed Identity setup and CLIENT_ID |
| Can't find bot in Teams | Upload app manifest to Teams Admin Center |
| API calls fail | Check AGENT_API_URL and backend deployment |

See detailed troubleshooting in [Azure Deployment Guide](./AZURE_DEPLOYMENT.md#monitoring-and-troubleshooting).

## Contributing

### Code Style
- Use TypeScript strict mode
- Follow existing code patterns
- Add comments for complex logic
- Update documentation for new features

### Testing Checklist
- [ ] Test locally in Bot Framework Emulator
- [ ] Verify all commands work
- [ ] Check error handling
- [ ] Test with FastAPI backend running
- [ ] Test with backend unavailable (error scenarios)
- [ ] Deploy to Azure dev environment
- [ ] Test in Microsoft Teams
- [ ] Verify Azure logs show no errors

## Support

For issues or questions:
1. Check this documentation first
2. Review Bot Framework Emulator logs
3. Check Azure App Service logs (for production)
4. Review FastAPI backend logs

## License

MIT License - see LICENSE file for details

## Related Documentation

- [Bot Framework Documentation](https://docs.microsoft.com/en-us/azure/bot-service/)
- [Teams Toolkit Documentation](https://learn.microsoft.com/en-us/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Microsoft Teams App Documentation](https://learn.microsoft.com/en-us/microsoftteams/platform/)
- [TypeScript Handbook](https://www.typescriptlang.org/docs/handbook/intro.html)
