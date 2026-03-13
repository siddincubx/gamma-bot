/**
 * HTTP client for communicating with the Proposal Agent API
 */

import config from "./config";

const AGENT_API_URL = config.AgentApiUrl;

export interface ProposalResponse {
  project_id: string;
  version: number;
  content: string;
  timestamp: string;
}

export interface ChatResponse {
  answer: string;
}

export interface HealthResponse {
  message: string;
  status: string;
}

export interface ProjectLookupResponse {
  project_id: string;
}

/**
 * Simple health check to verify API connectivity
 */
export async function sayHi(): Promise<HealthResponse> {
  try {
    const response = await fetch(`${AGENT_API_URL}/hi`, {
      method: "GET",
      headers: {
        "Content-Type": "application/json",
      },
    });

    if (!response.ok) {
      throw new Error(`API returned status ${response.status}`);
    }

    return await response.json();
  } catch (error) {
    console.error("Error calling /hi endpoint:", error);
    throw new Error(`Failed to connect to Proposal Agent API: ${error}`);
  }
}

/**
 * Get project_id for a given Teams conversation_id
 */
export async function getProjectByConversation(
  conversationId: string
): Promise<string | null> {
  try {
    const response = await fetch(
      `${AGENT_API_URL}/project-by-conversation/${encodeURIComponent(conversationId)}`,
      {
        method: "GET",
        headers: {
          "Content-Type": "application/json",
        },
      }
    );

    if (response.status === 404) {
      // No project linked to this conversation
      return null;
    }

    if (!response.ok) {
      throw new Error(`API returned status ${response.status}`);
    }

    const data: ProjectLookupResponse = await response.json();
    return data.project_id;
  } catch (error) {
    console.error("Error looking up project by conversation:", error);
    throw new Error(`Failed to lookup project: ${error}`);
  }
}

/**
 * Generate a refined proposal based on team feedback messages
 */
export async function generateProposal(
  projectId: string,
  messages: string[],
  lastProposalId?: number
): Promise<ProposalResponse> {
  try {
    const requestBody = {
      project_id: projectId,
      messages: messages,
      last_proposal_id: lastProposalId,
    };

    const response = await fetch(`${AGENT_API_URL}/generate`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(requestBody),
    });

    if (response.status === 404) {
      throw new Error("Project not found. Please initialize the project first.");
    }

    if (response.status === 400) {
      const errorData = await response.json();
      throw new Error(errorData.detail || "Invalid request");
    }

    if (!response.ok) {
      throw new Error(`API returned status ${response.status}`);
    }

    return await response.json();
  } catch (error) {
    console.error("Error generating proposal:", error);
    throw error;
  }
}

/**
 * Ask a question to the QA agent with project context
 */
export async function askQuestion(
  projectId: string,
  question: string,
  messages: string[]
): Promise<ChatResponse> {
  try {
    const requestBody = {
      project_id: projectId,
      question: question,
      messages: messages,
    };

    const response = await fetch(`${AGENT_API_URL}/chat`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(requestBody),
    });

    if (response.status === 404) {
      throw new Error("Project not found. Please initialize the project first.");
    }

    if (response.status === 400) {
      const errorData = await response.json();
      throw new Error(errorData.detail || "Invalid request");
    }

    if (!response.ok) {
      throw new Error(`API returned status ${response.status}`);
    }

    return await response.json();
  } catch (error) {
    console.error("Error asking question:", error);
    throw error;
  }
}

/**
 * Get the latest proposal for a project
 */
export async function getLatestProposal(
  projectId: string
): Promise<ProposalResponse> {
  try {
    const response = await fetch(
      `${AGENT_API_URL}/proposal/${encodeURIComponent(projectId)}`,
      {
        method: "GET",
        headers: {
          "Content-Type": "application/json",
        },
      }
    );

    if (response.status === 404) {
      throw new Error("No proposals found for this project.");
    }

    if (!response.ok) {
      throw new Error(`API returned status ${response.status}`);
    }

    return await response.json();
  } catch (error) {
    console.error("Error fetching latest proposal:", error);
    throw error;
  }
}

/**
 * Link a project to a Teams conversation
 */
export async function linkProject(
  projectId: string,
  conversationId: string
): Promise<void> {
  try {
    const requestBody = {
      project_id: projectId,
      conversation_id: conversationId,
    };

    const response = await fetch(`${AGENT_API_URL}/link-project`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(requestBody),
    });

    if (!response.ok) {
      const errorData = await response.json();
      throw new Error(errorData.detail || `API returned status ${response.status}`);
    }
  } catch (error) {
    console.error("Error linking project:", error);
    throw error;
  }
}
