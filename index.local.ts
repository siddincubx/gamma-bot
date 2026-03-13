import * as restify from "restify";
import { BotFrameworkAdapter, TurnContext, MemoryStorage, ConversationState, UserState } from "botbuilder";
import { sayHi, getProjectByConversation, generateProposal } from "./apiClient";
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

    // Health check command - test API connectivity
    if (text === "/hi") {
      try {
        await context.sendActivity("🔄 Checking connection to Proposal Agent...");
        const response = await sayHi();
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
          const projectId = await getProjectByConversation(conversationId);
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
        const proposal = await generateProposal(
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
