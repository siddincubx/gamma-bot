# Local Development Guide

This guide explains how to run and test the Gamma Bot locally using Bot Framework Emulator.

## Overview

The bot supports two local development modes:

1. **Bot Framework Emulator Testing** (`npm run dev:local`) - For testing bot logic without Teams
2. **Teams Local Debugging** (`npm run dev:teamsfx`) - For testing within Teams using local tunnel

This guide focuses on **Bot Framework Emulator testing**, which is faster and simpler for development.

## Prerequisites

### Required Software

1. **Node.js** v20.x or later
   - [Download Node.js](https://nodejs.org/)
   - Verify: `node --version`

2. **Bot Framework Emulator** v4.14 or later
   - [Download Bot Framework Emulator](https://github.com/Microsoft/BotFramework-Emulator/releases)
   - Available for Windows, macOS, and Linux

3. **FastAPI Backend** (Proposal Agent)
   - Must be running locally or accessible remotely
   - Default: `http://localhost:8000`

### Install Dependencies

```bash
cd gamma-bot
npm install
```

## Running the Bot Locally

### 1. Start the FastAPI Backend

In a separate terminal:

```bash
cd ../gamma-agent-server
.venv\Scripts\Activate.ps1  # Windows PowerShell
# or
source .venv/bin/activate    # Linux/macOS

# Start your FastAPI server (uvicorn, fastapi dev, etc.)
uvicorn main:app --reload --port 8000
```

Verify the API is running:
```bash
curl http://localhost:8000/hi
# Should return: {"message":"Hello from Proposal Agent!","status":"ok"}
```

### 2. Start the Bot Server

In the gamma-bot directory:

```bash
npm run dev:local
```

You should see:
```
🔧 Running in LOCAL DEVELOPMENT mode (Bot Framework Emulator compatible)
restify listening to http://[::]:3978
Bot started, app listening to 3978
```

The bot is now running on **http://localhost:3978/api/messages**

## Testing with Bot Framework Emulator

### 1. Open Bot Framework Emulator

Launch the Bot Framework Emulator application.

### 2. Connect to Your Bot

**Option A: Quick Connect**
- Click "Open Bot"
- Enter Bot URL: `http://localhost:3978/api/messages`
- Leave App ID and App Password **blank**
- Click "Connect"

**Option B: Create Bot Configuration**
- Click "Create new bot configuration"
- Name: "Gamma Bot Local"
- Endpoint URL: `http://localhost:3978/api/messages`
- Microsoft App ID: (leave blank)
- Microsoft App Password: (leave blank)
- Click "Save and connect"

### 3. Test Bot Commands

Once connected, try these commands in the emulator chat:

#### Health Check
```
/hi
```
**Expected Response:**
```
🔄 Checking connection to Proposal Agent...
✅ Hello from Proposal Agent!

Status: ok
```

#### View Conversation State
```
/state
```
Shows current conversation data including message count, project ID, and messages buffer.

#### Message Counter
```
/count
```
Shows how many messages have been sent in this conversation.

#### Diagnostics
```
/diag
```
Displays the full activity JSON (useful for debugging).

#### Runtime Information
```
/runtime
```
Shows Node.js version and Bot Framework SDK version.

#### Reset Conversation
```
/reset
```
Clears conversation state and starts fresh.

#### Regular Messages
```
Hello, bot!
```
Bot echoes messages back with a counter: `[1] you said: Hello, bot!`

All non-command messages are stored in the message buffer for future proposal refinement.

### 4. Test Proposal Refinement (Advanced)

The `/refine-proposal` command requires a linked project. To test:

1. **First, send some feedback messages:**
   ```
   We need better security features
   Add multi-factor authentication
   Include data encryption at rest
   ```

2. **Manually set project ID in conversation state:**
   
   You'll need to either:
   - Use the FastAPI backend to create a project and link it to the conversation ID
   - Or modify the bot code temporarily to set a test project ID

3. **Invoke refinement:**
   ```
   /refine-proposal
   ```

This will send the collected feedback messages to the FastAPI backend for proposal generation.

## Architecture: Local Development Mode

### Key Components

**Entry Point:** `index.local.ts`
- Uses `botbuilder` SDK instead of `@microsoft/teams.apps`
- Creates Restify HTTP server
- Configures `BotFrameworkAdapter` with blank credentials

**Adapter Configuration:**
```typescript
const adapter = new BotFrameworkAdapter({
  appId: "",
  appPassword: ""
});
```

**Storage:**
- Uses `MemoryStorage` (in-memory, resets on restart)
- Conversation state managed with `ConversationState`
- Data persists during bot runtime, cleared on restart

**API Client:**
- Configured via `AGENT_API_URL` environment variable
- Default: `http://localhost:8000`
- All API calls use standard `fetch()`

## Environment Variables

The `dev:local` script sets these automatically:

```bash
LOCAL_DEV=true                           # Enables local development mode
AGENT_API_URL=http://localhost:8000      # FastAPI backend URL
PORT=3978                                # Bot server port
```

To override:

```bash
# Windows PowerShell
$env:AGENT_API_URL="http://192.168.1.100:8000"
npm run dev:local

# Linux/macOS
AGENT_API_URL="http://192.168.1.100:8000" npm run dev:local
```

## Development Workflow

### 1. Make Code Changes

Edit bot logic in:
- `index.local.ts` - Local development entry point
- `apiClient.ts` - API communication
- `config.ts` - Configuration

### 2. Automatic Reload

The bot uses `nodemon` to automatically restart on file changes:
- Save your TypeScript file
- Watch terminal for `[nodemon] restarting due to changes...`
- Emulator connection remains active (no need to reconnect)

### 3. Debug with Breakpoints

The bot runs with debugger enabled on port **9239**.

**VS Code Debug Configuration:**

Create `.vscode/launch.json`:
```json
{
  "version": "0.2.0",
  "configurations": [
    {
      "type": "node",
      "request": "attach",
      "name": "Attach to Bot",
      "port": 9239,
      "restart": true,
      "skipFiles": ["<node_internals>/**"]
    }
  ]
}
```

**To debug:**
1. Start bot with `npm run dev:local`
2. In VS Code, press `F5` or click "Run" → "Start Debugging"
3. Select "Attach to Bot"
4. Set breakpoints in your code
5. Send messages from Bot Framework Emulator

## Troubleshooting

### Port Already in Use

**Error:** `listen EADDRINUSE: address already in use :::3978`

**Solution:**
```bash
# Windows
netstat -ano | findstr :3978
taskkill /PID <PID> /F

# Linux/macOS
lsof -ti:3978 | xargs kill -9
```

### Bot Framework Emulator Cannot Connect

**Error:** Connection refused or timeout

**Solutions:**
1. Verify bot is running: check terminal for "Bot started, app listening to 3978"
2. Check URL is `http://localhost:3978/api/messages`
3. Ensure App ID and Password are **blank**
4. Try `http://127.0.0.1:3978/api/messages` instead of localhost
5. Disable Windows Firewall temporarily to test

### API Connection Fails (/hi returns error)

**Error:** `Failed to connect to Proposal Agent API`

**Solutions:**
1. Check FastAPI server is running: `curl http://localhost:8000/hi`
2. Verify `AGENT_API_URL` environment variable
3. Check for port conflicts on 8000
4. Review bot terminal output for API errors

### TypeScript Compilation Errors

**Error:** `Cannot find module` or type errors

**Solution:**
```bash
npm install
npm run build  # Verify TypeScript compiles
```

### 401 Unauthorized Errors

**Error:** `Request failed with status code 401`

**This should NOT happen in local mode.** If you see this:
1. Verify you're running `npm run dev:local` (not `npm run dev:teamsfx`)
2. Check `index.local.ts` is being used (see terminal output)
3. Ensure Emulator App ID/Password are blank

## Differences from Azure/Teams Deployment

| Feature | Local Development | Azure/Teams |
|---------|------------------|-------------|
| **Entry Point** | `index.local.ts` | `index.ts` |
| **SDK** | `botbuilder` | `@microsoft/teams.apps` |
| **Server** | Restify | Teams SDK HTTP server |
| **Authentication** | None (blank credentials) | Managed Identity |
| **Storage** | In-memory | Azure Storage (recommended) |
| **Endpoint** | `http://localhost:3978/api/messages` | `https://<bot>.azurewebsites.net/api/messages` |
| **Testing Tool** | Bot Framework Emulator | Microsoft Teams |
| **Debugging** | VS Code + Emulator | Teams + App Insights |

## Best Practices

### 1. Test Locally First
- Always test bot logic in Emulator before deploying to Azure
- Faster iteration cycle
- Easier to debug

### 2. Mock API Responses
- Consider creating mock endpoints in FastAPI for testing
- Reduces dependency on real backend during bot development

### 3. Use Debugger
- Set breakpoints to understand message flow
- Inspect conversation state and activity objects

### 4. Test Error Scenarios
- Simulate API failures (stop FastAPI server)
- Test with invalid project IDs
- Verify error messages are user-friendly

### 5. Check Logs
- Watch bot terminal output for errors
- Bot Framework Emulator shows request/response logs
- Use `/diag` command to inspect activities

## Next Steps

- See [AZURE_DEPLOYMENT.md](./AZURE_DEPLOYMENT.md) for deploying to Azure
- Review [apiClient.ts](../apiClient.ts) for API integration details
- Explore [app.ts](../app.ts) for Teams SDK implementation (Azure deployment)

## Additional Resources

- [Bot Framework Emulator GitHub](https://github.com/Microsoft/BotFramework-Emulator)
- [Bot Builder SDK Documentation](https://learn.microsoft.com/en-us/azure/bot-service/bot-builder-basics)
- [Restify Documentation](http://restify.com/)
- [TypeScript Handbook](https://www.typescriptlang.org/docs/handbook/intro.html)
