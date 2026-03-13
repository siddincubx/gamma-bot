import { stripMentionsText, TokenCredentials } from "@microsoft/teams.api";
import { App } from "@microsoft/teams.apps";
import { LocalStorage } from "@microsoft/teams.common";
import config from "./config";
import { ManagedIdentityCredential } from "@azure/identity";
import { sayHi, getProjectByConversation, generateProposal } from "./apiClient";

// Create storage for conversation history
const storage = new LocalStorage();

let appConfig: any = { storage };

// Configure authentication based on environment
if (config.LocalDev) {
  // For Bot Framework Emulator: use blank credentials
  appConfig = {
    storage,
    appId: "",
    appPassword: "",
  };
  console.log("🔧 Running in LOCAL DEVELOPMENT mode (Bot Framework Emulator compatible)");
} else {
  // For Azure deployment: use Managed Identity
  const createTokenFactory = () => {
    return async (scope: string | string[], tenantId?: string): Promise<string> => {
      const managedIdentityCredential = new ManagedIdentityCredential({
        clientId: process.env.CLIENT_ID,
      });
      const scopes = Array.isArray(scope) ? scope : [scope];
      const tokenResponse = await managedIdentityCredential.getToken(scopes, {
        tenantId: tenantId,
      });

      return tokenResponse.token;
    };
  };

  const tokenCredentials: TokenCredentials = {
    clientId: process.env.CLIENT_ID || "",
    token: createTokenFactory(),
  };

  const credentialOptions =
    config.MicrosoftAppType === "UserAssignedMsi" ? { ...tokenCredentials } : undefined;

  appConfig = {
    ...credentialOptions,
    storage,
  };
  console.log("🔐 Running with Azure Managed Identity authentication");
}

// Create the app with environment-specific configuration
const app = new App(appConfig);

// Interface for conversation state
interface ConversationState {
  count: number;
  projectId?: string;
  lastProposalVersion?: number;
  lastProposalActivityId?: string;
  messagesSinceLastProposal: string[];
}

const getConversationState = (conversationId: string): ConversationState => {
  let state = storage.get(conversationId);
  if (!state) {
    state = { 
      count: 0,
      messagesSinceLastProposal: []
    };
    storage.set(conversationId, state);
  }
  return state;
};

app.on("message", async (context) => {
  const activity = context.activity;
  const text: string = stripMentionsText(activity);
  const conversationId = activity.conversation.id;
  const state = getConversationState(conversationId);

  // Existing debug commands
  if (text === "/reset") {
    storage.delete(conversationId);
    await context.send("Ok I've deleted the current conversation state.");
    return;
  }

  if (text === "/count") {
    await context.send(`The count is ${state.count}`);
    return;
  }

  if (text === "/diag") {
    await context.send(JSON.stringify(activity));
    return;
  }

  if (text === "/state") {
    await context.send(JSON.stringify(state));
    return;
  }

  if (text === "/runtime") {
    const runtime = {
      nodeversion: process.version,
      sdkversion: "2.0.0", // Microsoft Teams SDK
    };
    await context.send(JSON.stringify(runtime));
    return;
  }

  // Health check command - test API connectivity
  if (text === "/hi") {
    try {
      await context.send("🔄 Checking connection to Proposal Agent...");
      const response = await sayHi();
      await context.send(`✅ ${response.message}\n\nStatus: ${response.status}`);
    } catch (error) {
      await context.send(`❌ Failed to connect to Proposal Agent API.\n\nError: ${error}`);
    }
    return;
  }

  // Refine proposal command - generate refined proposal based on team feedback
  if (text === "/refine-proposal") {
    try {
      await context.send("🔄 Processing your request...");

      // Lookup project_id for this conversation
      if (!state.projectId) {
        // Try to fetch from API
        const projectId = await getProjectByConversation(conversationId);
        if (!projectId) {
          await context.send(
            "❌ No project is linked to this conversation.\n\n" +
            "Please initialize a project via the dashboard first, then link it to this conversation."
          );
          return;
        }
        state.projectId = projectId;
        storage.set(conversationId, state);
      }

      // Check if we have messages to process
      if (!state.messagesSinceLastProposal || state.messagesSinceLastProposal.length === 0) {
        await context.send(
          "⚠️ No feedback messages found since the last proposal.\n\n" +
          "Please provide feedback or suggestions before refining the proposal."
        );
        return;
      }

      await context.send(`📝 Refining proposal with ${state.messagesSinceLastProposal.length} feedback message(s)...`);

      // Generate refined proposal
      const proposal = await generateProposal(
        state.projectId,
        state.messagesSinceLastProposal,
        state.lastProposalVersion
      );

      // Format and send the proposal
      const proposalMessage = 
        `## 📄 Proposal Version ${proposal.version}\n\n` +
        `**Project ID:** ${proposal.project_id}\n` +
        `**Generated:** ${new Date(proposal.timestamp).toLocaleString()}\n\n` +
        `---\n\n` +
        `${truncateContent(proposal.content, 4000)}\n\n` +
        `---\n\n` +
        `*Use /refine-proposal again to generate the next version based on additional feedback.*`;

      const sentActivity = await context.send(proposalMessage);

      // Update state with new proposal metadata
      state.lastProposalVersion = proposal.version;
      state.lastProposalActivityId = sentActivity?.id;
      state.messagesSinceLastProposal = []; // Clear message buffer
      storage.set(conversationId, state);

      await context.send("✅ Proposal refined successfully!");

    } catch (error) {
      console.error("Error refining proposal:", error);
      await context.send(`❌ Failed to refine proposal.\n\nError: ${error}`);
    }
    return;
  }

  // Default: track messages for future refinement (exclude bot's own messages)
  if (activity.from.id !== activity.recipient.id) {
    state.count++;
    
    // Add message to buffer for next refinement
    if (!state.messagesSinceLastProposal) {
      state.messagesSinceLastProposal = [];
    }
    state.messagesSinceLastProposal.push(text);
    storage.set(conversationId, state);
    
    // Echo behavior for non-command messages
    await context.send(`[${state.count}] you said: ${text}`);
  }
});

/**
 * Truncate content to specified length, adding ellipsis if truncated
 */
function truncateContent(content: string, maxLength: number): string {
  if (content.length <= maxLength) {
    return content;
  }
  return content.substring(0, maxLength) + "\n\n... *(Content truncated due to length limits)*";
}

export default app;
