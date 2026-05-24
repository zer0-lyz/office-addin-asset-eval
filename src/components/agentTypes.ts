export type AgentSessionStatus = "idle" | "sending" | "success" | "error";

export type AgentToolLogStatus = "running" | "success" | "error";

export type AgentChatRole = "assistant" | "user";

export type AgentChatMessage = {
  id: string;
  role: AgentChatRole;
  content: string;
  createdAt: string;
};

export type AgentToolLog = {
  id?: string;
  at: string;
  tool: string;
  status: AgentToolLogStatus;
  summary: string;
};

export type AgentMessageRequest = {
  sessionId: string;
  message: string;
  model: string;
  agent: string;
  context: {
    host: string;
    platform: string;
  };
};

export type AgentMessageResponse = {
  sessionId: string;
  status: "success" | "error";
  reply: string;
  toolLogs: AgentToolLog[];
  errorMessage?: string;
  createdAt: string;
};
