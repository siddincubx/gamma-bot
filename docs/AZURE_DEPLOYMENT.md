# Azure Deployment Guide

## Prerequisites

- Azure subscription with resource creation permissions
- Microsoft 365 account with Teams
- Node.js v20.x or later
- [Teams Toolkit for VS Code](https://marketplace.visualstudio.com/items?itemName=TeamsDevApp.ms-teams-vscode-extension)
- [Azure CLI](https://docs.microsoft.com/cli/azure/install-azure-cli)
- FastAPI backend deployed and accessible

## Required Azure Resources

- **Azure Bot Service** - Bot identity and Teams channel connection
- **Azure App Service** - Hosts the Node.js bot (Node.js 20+ runtime)
- **User-Assigned Managed Identity** - Authentication to Bot Framework
- **Application Insights** (optional) - Monitoring and logs

## Configuration

### Environment Variables (App Service)

```bash
CLIENT_ID=<azure-bot-app-id>
TENANT_ID=<azure-tenant-id>
BOT_TYPE=UserAssignedMsi
AGENT_API_URL=https://your-fastapi-backend.azurewebsites.net
PORT=3978
```

### env/.env.dev

```bash
TEAMSFX_ENV=dev
AZURE_SUBSCRIPTION_ID=<subscription-id>
AZURE_RESOURCE_GROUP_NAME=<resource-group>
BOT_ID=<azure-bot-app-id>
TEAMS_APP_ID=<teams-app-id>
BOT_DOMAIN=<webapp-name>.azurewebsites.net
```

## Manual Deployment Steps

### 1. Create Azure Resources

```bash
# Create resource group
az group create --name <resource-group> --location eastus

# Create App Service Plan
az appservice plan create \
  --name <plan-name> \
  --resource-group <resource-group> \
  --sku B1 --is-linux

# Create User-Assigned Managed Identity
az identity create \
  --resource-group <resource-group> \
  --name <identity-name>

# Save the identity client ID
IDENTITY_CLIENT_ID=$(az identity show \
  --resource-group <resource-group> \
  --name <identity-name> \
  --query clientId -o tsv)

# Create App Service
az webapp create \
  --resource-group <resource-group> \
  --plan <plan-name> \
  --name <webapp-name> \
  --runtime "NODE:20-lts"

# Assign identity to App Service
az webapp identity assign \
  --resource-group <resource-group> \
  --name <webapp-name> \
  --identities <identity-resource-id>

# Create Azure Bot
az bot create \
  --resource-group <resource-group> \
  --name <bot-name> \
  --kind azurebot \
  --sku F0 \
  --appid $IDENTITY_CLIENT_ID \
  --tenant-id <tenant-id> \
  --app-type UserAssignedMsi \
  --msi-resource-id <identity-resource-id>
```

### 2. Configure App Service

```bash
# Set environment variables
az webapp config appsettings set \
  --resource-group <resource-group> \
  --name <webapp-name> \
  --settings \
    CLIENT_ID=$IDENTITY_CLIENT_ID \
    TENANT_ID=<tenant-id> \
    BOT_TYPE=UserAssignedMsi \
    AGENT_API_URL=https://your-api.azurewebsites.net \
    PORT=3978
```

### 3. Build and Deploy Code

```bash
# Build locally
npm install
npm run build

# Create deployment zip
cd lib
zip -r ../deploy.zip .
cd ..

# Deploy to App Service
az webapp deployment source config-zip \
  --resource-group <resource-group> \
  --name <webapp-name> \
  --src deploy.zip
```

### 4. Update Bot Endpoint

```bash
az bot update \
  --resource-group <resource-group> \
  --name <bot-name> \
  --endpoint https://<webapp-name>.azurewebsites.net/api/messages
```

### 5. Enable Teams Channel

1. Go to Azure Portal → Bot Service → Channels
2. Click "Microsoft Teams"
3. Accept terms and click "Apply"

### 6. Create and Upload Teams App Package

Update `appPackage/manifest.json` with your bot ID, then:

```bash
# Create a zip with manifest.json and icons
cd appPackage
zip appPackage.zip manifest.json color.png outline.png
```

Upload to Teams:
1. Go to [Teams Admin Center](https://admin.teams.microsoft.com/)
2. Teams apps → Manage apps → Upload
3. Upload `appPackage.zip`
4. Approve and publish

### 7. Test in Teams

1. Open Microsoft Teams
2. Apps → Search for your bot name
3. Click "Add"
4. Test commands: `/hi`, `/state`, `/refine-proposal`

## Troubleshooting

| Issue | Solution |
|-------|----------|
| Bot returns 401 | Verify `CLIENT_ID`, Managed Identity assignment, `BOT_TYPE=UserAssignedMsi` |
| Bot doesn't respond | Check App Service logs, verify endpoint URL in Bot Service |
| Can't find bot in Teams | Upload app package to Teams Admin Center |
| `/hi` fails | Check `AGENT_API_URL` and backend accessibility |

### View Logs

```bash
# Stream App Service logs
az webapp log tail --resource-group <rg> --name <webapp-name>

# Restart App Service
az webapp restart --resource-group <rg> --name <webapp-name>
```

## Architecture: Local vs Azure

| Component | Local | Azure |
|-----------|-------|-------|
| Entry Point | `index.local.ts` | `index.ts` |
| SDK | Bot Framework (`botbuilder`) | Teams SDK (`@microsoft/teams.apps`) |
| Auth | None | Managed Identity |
| Testing | Bot Framework Emulator | Microsoft Teams |

## Resources

- [Teams Toolkit Docs](https://learn.microsoft.com/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Azure Bot Service Docs](https://learn.microsoft.com/azure/bot-service/)
- [Managed Identity Docs](https://learn.microsoft.com/azure/active-directory/managed-identities-azure-resources/)
