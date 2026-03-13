import * as restify from "restify";
import { BotFrameworkAdapter, TurnContext, MemoryStorage, ConversationState, UserState } from "botbuilder";
import * as apiClient from "./apiClient";
import config from "./config";

// Create adapter for Bot Framework Emulator
const adapter = new BotFrameworkAdapter({
  appId: "",
  appPassword: ""
});

// Error handling
adapter.onTurnError = async (context, error) => {
  console.error(`\n [onTurnError] unhandled error: ${error}`);
  await context.sendActivity("The bot encountered an error or bug.");
  await context.sendActivity(error.message);
};

// Create storage and conversation state
const memoryStorage = new MemoryStorage();
const conversationState = new ConversationState(memoryStorage);
const conversationData = conversationState.createProperty("conversationData");

interface ConversationData {
  count: number;
  projectId?: string;
  lastProposalVersion?: number;
  lastProposalActivityId?: string;
  messagesSinceLastProposal: string[];
  qaInitialized?: boolean;
  lastAskMessageIndex?: number;
}

// Create HTTP server
const server = restify.createServer();
server.use(restify.plugins.bodyParser());

server.listen(process.env.PORT || 3978, () => {
  console.log(`🔧 Running in LOCAL DEVELOPMENT mode (Bot Framework Emulator compatible)`);
  console.log(`\n${server.name} listening to ${server.url}`);
  console.log(`\nBot started, app listening to ${process.env.PORT || 3978}`);
});

// Listen for incoming requests
server.post("/api/messages", async (req, res) => {
  await adapter.process(req, res, async (context) => {
    await handleMessage(context);
  });
});

// Bot message handler
async function handleMessage(context: TurnContext) {
  if (context.activity.type === "message") {
    const text = context.activity.text?.trim() || "";
    const conversationId = context.activity.conversation.id;
    
    // Get conversation data
    const data = (await conversationData.get(context, {
      count: 0,
      messagesSinceLastProposal: []
    } as ConversationData)) as ConversationData;

    // Handle commands
    if (text === "/reset") {
      await conversationData.set(context, {
        count: 0,
        messagesSinceLastProposal: []
      });
      await conversationState.saveChanges(context);
      await context.sendActivity("Ok I've deleted the current conversation state.");
      return;
    }

    if (text === "/count") {
      await context.sendActivity(`The count is ${data.count}`);
      return;
    }

    if (text === "/diag") {
      await context.sendActivity(JSON.stringify(context.activity, null, 2));
      return;
    }

    if (text === "/state") {
      await context.sendActivity(JSON.stringify(data, null, 2));
      return;
    }

    if (text === "/runtime") {
      const runtime = {
        nodeversion: process.version,
        sdkversion: "4.x", // Bot Framework SDK
      };
      await context.sendActivity(JSON.stringify(runtime, null, 2));
      return;
    }

    // Link project command - manually link a project to this conversation for testing
    if (text.startsWith("/link-project ")) {
      const projectId = text.substring(14).trim();
      
      if (!projectId) {
        await context.sendActivity("❌ Please provide a project ID.\n\nUsage: /link-project <project_id>");
        return;
      }
      
      try {
        await context.sendActivity(`🔗 Linking project ${projectId} to this conversation...`);
        
        await apiClient.linkProject(projectId, conversationId);
        
        // Update state with the linked project
        data.projectId = projectId;
        data.messagesSinceLastProposal = [];
        data.lastProposalVersion = undefined;
        await conversationData.set(context, data);
        await conversationState.saveChanges(context);
        
        await context.sendActivity(`✅ Successfully linked project **${projectId}** to this conversation!\n\nYou can now use:\n- /show-proposal to view the latest proposal\n- /refine-proposal to generate a new version\n- /ask to query about the proposal`);
        
      } catch (error) {
        console.error("Error linking project:", error);
        await context.sendActivity(`❌ Failed to link project.\n\nError: ${error}`);
      }
      return;
    }

    // Show proposal command - display the latest proposal
    if (text === "/show-proposal") {
      try {
        await context.sendActivity("🔄 Fetching latest proposal...");

        // Lookup project_id for this conversation
        if (!data.projectId) {
          const projectId = await apiClient.getProjectByConversation(conversationId);
          if (!projectId) {
            await context.sendActivity(
              "❌ No project is linked to this conversation.\n\n" +
              "Use `/link-project <project_id>` to link a project, or initialize via the dashboard."
            );
            return;
          }
          data.projectId = projectId;
          await conversationData.set(context, data);
          await conversationState.saveChanges(context);
        }

        // Fetch the latest proposal
        const proposal = await apiClient.getLatestProposal(data.projectId);

        // Update state with latest version
        data.lastProposalVersion = proposal.version;
        await conversationData.set(context, data);
        await conversationState.saveChanges(context);

        // Format and send the proposal
        const proposalMessage = 
          `## 📄 Current Proposal (Version ${proposal.version})\n\n` +
          `**Project ID:** ${proposal.project_id}\n` +
          `**Last Updated:** ${new Date(proposal.timestamp).toLocaleString()}\n\n` +
          `---\n\n` +
          `${truncateContent(proposal.content, 4000)}\n\n` +
          `---\n\n` +
          `*Provide feedback in the chat, then use /refine-proposal to generate an updated version.*`;

        await context.sendActivity(proposalMessage);

      } catch (error) {
        console.error("Error fetching proposal:", error);
        await context.sendActivity(`❌ Failed to fetch proposal.\n\nError: ${error}`);
      }
      return;
    }

    // Ask command - query QA agent with project context
    if (text.startsWith("/ask ")) {
      const question = text.substring(5).trim();
      
      if (!question) {
        await context.sendActivity("❌ Please provide a question after /ask");
        return;
      }
      
      if (!data.projectId) {
        await context.sendActivity("❌ No project found. Please initialize a project first.");
        return;
      }
      
      try {
        // Get only new messages since last /ask call
        const lastIndex = data.lastAskMessageIndex ?? 0;
        const newMessages = data.messagesSinceLastProposal.slice(lastIndex);
        
        // Call the QA endpoint
        const result = await apiClient.askQuestion(
          data.projectId,
          question,
          newMessages
        );
        
        // Update the last ask message index
        data.lastAskMessageIndex = data.messagesSinceLastProposal.length;
        data.qaInitialized = true;
        await conversationData.set(context, data);
        await conversationState.saveChanges(context);
        
        // Send the answer (truncated if needed)
        const truncatedAnswer = truncateContent(result.answer, 4000);
        await context.sendActivity(truncatedAnswer);
        
      } catch (error) {
        console.error("Error processing /ask command:", error);
        await context.sendActivity(`❌ Failed to process question.\n\nError: ${error}`);
      }
      return;
    }

    // Health check command - test API connectivity
    if (text === "/hi") {
      try {
        await context.sendActivity("🔄 Checking connection to Proposal Agent...");
        const response = await apiClient.sayHi();
        await context.sendActivity(`✅ ${response.message}\n\nStatus: ${response.status}`);
      } catch (error) {
        await context.sendActivity(`❌ Failed to connect to Proposal Agent API.\n\nError: ${error}`);
      }
      return;
    }

    // Refine proposal command
    if (text === "/refine-proposal") {
      try {
        await context.sendActivity("🔄 Processing your request...");

        // Lookup project_id for this conversation
        if (!data.projectId) {
          const projectId = await apiClient.getProjectByConversation(conversationId);
          if (!projectId) {
            await context.sendActivity(
              "❌ No project is linked to this conversation.\n\n" +
              "Please initialize a project via the dashboard first, then link it to this conversation."
            );
            return;
          }
          data.projectId = projectId;
          await conversationData.set(context, data);
          await conversationState.saveChanges(context);
        }

        // Check if we have messages to process
        if (!data.messagesSinceLastProposal || data.messagesSinceLastProposal.length === 0) {
          await context.sendActivity(
            "⚠️ No feedback messages found since the last proposal.\n\n" +
            "Please provide feedback or suggestions before refining the proposal."
          );
          return;
        }

        await context.sendActivity(`📝 Refining proposal with ${data.messagesSinceLastProposal.length} feedback message(s)...`);

        // Generate refined proposal
        const proposal = await apiClient.generateProposal(
          data.projectId,
          data.messagesSinceLastProposal,
          data.lastProposalVersion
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

        await context.sendActivity(proposalMessage);

        // Update state with new proposal metadata
        data.lastProposalVersion = proposal.version;
        data.messagesSinceLastProposal = [];
        await conversationData.set(context, data);
        await conversationState.saveChanges(context);

        await context.sendActivity("✅ Proposal refined successfully!");

      } catch (error) {
        console.error("Error refining proposal:", error);
        await context.sendActivity(`❌ Failed to refine proposal.\n\nError: ${error}`);
      }
      return;
    }

    // Default: echo and track messages
    data.count++;
    if (!data.messagesSinceLastProposal) {
      data.messagesSinceLastProposal = [];
    }
    data.messagesSinceLastProposal.push(text);
    await conversationData.set(context, data);
    await conversationState.saveChanges(context);
    
    await context.sendActivity(`[${data.count}] you said: ${text}`);
  }
}

function truncateContent(content: string, maxLength: number): string {
  if (content.length <= maxLength) {
    return content;
  }
  return content.substring(0, maxLength) + "\n\n... *(Content truncated due to length limits)*";
}
