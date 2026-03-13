import { stripMentionsText, TokenCredentials } from "@microsoft/teams.api";
import { App } from "@microsoft/teams.apps";
import { LocalStorage } from "@microsoft/teams.common";
import config from "./config";
import { ManagedIdentityCredential } from "@azure/identity";
import * as apiClient from "./apiClient";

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
  qaInitialized?: boolean;
  lastAskMessageIndex?: number;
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

  // Link project command - manually link a project to this conversation for testing
  if (text.startsWith("/link-project ")) {
    const projectId = text.substring(14).trim();
    
    if (!projectId) {
      await context.send("❌ Please provide a project ID.\n\nUsage: /link-project <project_id>");
      return;
    }
    
    try {
      await context.send(`🔗 Linking project ${projectId} to this conversation...`);
      
      await apiClient.linkProject(projectId, conversationId);
      
      // Update state with the linked project
      state.projectId = projectId;
      state.messagesSinceLastProposal = [];
      state.lastProposalVersion = undefined;
      storage.set(conversationId, state);
      
      await context.send(`✅ Successfully linked project **${projectId}** to this conversation!\n\nYou can now use:\n- /show-proposal to view the latest proposal\n- /refine-proposal to generate a new version\n- /ask to query about the proposal`);
      
    } catch (error) {
      console.error("Error linking project:", error);
      await context.send(`❌ Failed to link project.\n\nError: ${error}`);
    }
    return;
  }

  // Show proposal command - display the latest proposal
  if (text === "/show-proposal") {
    try {
      await context.send("🔄 Fetching latest proposal...");

      // Lookup project_id for this conversation
      if (!state.projectId) {
        const projectId = await apiClient.getProjectByConversation(conversationId);
        if (!projectId) {
          await context.send(
            "❌ No project is linked to this conversation.\n\n" +
            "Use `/link-project <project_id>` to link a project, or initialize via the dashboard."
          );
          return;
        }
        state.projectId = projectId;
        storage.set(conversationId, state);
      }

      // Fetch the latest proposal
      const proposal = await apiClient.getLatestProposal(state.projectId);

      // Update state with latest version
      state.lastProposalVersion = proposal.version;
      storage.set(conversationId, state);

      // Format and send the proposal
      const proposalMessage = 
        `## 📄 Current Proposal (Version ${proposal.version})\n\n` +
        `**Project ID:** ${proposal.project_id}\n` +
        `**Last Updated:** ${new Date(proposal.timestamp).toLocaleString()}\n\n` +
        `---\n\n` +
        `${truncateContent(proposal.content, 4000)}\n\n` +
        `---\n\n` +
        `*Provide feedback in the chat, then use /refine-proposal to generate an updated version.*`;

      await context.send(proposalMessage);

    } catch (error) {
      console.error("Error fetching proposal:", error);
      await context.send(`❌ Failed to fetch proposal.\n\nError: ${error}`);
    }
    return;
  }

  // Ask command - query QA agent with project context
  if (text.startsWith("/ask ")) {
    const question = text.substring(5).trim();
    
    if (!question) {
      await context.send("❌ Please provide a question after /ask");
      return;
    }
    
    if (!state.projectId) {
      await context.send("❌ No project found. Please initialize a project first.");
      return;
    }
    
    try {
      // Get only new messages since last /ask call
      const lastIndex = state.lastAskMessageIndex ?? 0;
      const newMessages = state.messagesSinceLastProposal.slice(lastIndex);
      
      // Call the QA endpoint
      const result = await apiClient.askQuestion(
        state.projectId,
        question,
        newMessages
      );
      
      // Update the last ask message index
      state.lastAskMessageIndex = state.messagesSinceLastProposal.length;
      state.qaInitialized = true;
      storage.set(conversationId, state);
      
      // Send the answer (truncated if needed)
      const truncatedAnswer = truncateContent(result.answer, 4000);
      await context.send(truncatedAnswer);
      
    } catch (error) {
      console.error("Error processing /ask command:", error);
      await context.send(`❌ Failed to process question.\n\nError: ${error}`);
    }
    return;
  }

  // Health check command - test API connectivity
  if (text === "/hi") {
    try {
      await context.send("🔄 Checking connection to Proposal Agent...");
      const response = await apiClient.sayHi();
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
        const projectId = await apiClient.getProjectByConversation(conversationId);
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
      const proposal = await apiClient.generateProposal(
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
