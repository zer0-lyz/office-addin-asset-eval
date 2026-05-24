import { AgentMessageRequest, AgentMessageResponse, AgentToolLogStatus } from "./agentTypes";

const LOCAL_SERVICE_HINT = "请先启动 npm run service，再重试。";
const API_NOT_READY_HINT = "Agent API 未就绪，请先升级 ws-api。";
const GENERIC_ERROR_HINT = "消息发送失败，请稍后重试。";

type AgentApiErrorCode = "SERVICE_OFFLINE" | "API_NOT_READY" | "REQUEST_FAILED";

export class AgentApiError extends Error {
  code: AgentApiErrorCode;
  userMessage: string;
  httpStatus?: number;

  constructor(code: AgentApiErrorCode, userMessage: string, httpStatus?: number) {
    super(code);
    this.code = code;
    this.userMessage = userMessage;
    this.httpStatus = httpStatus;
  }
}

function resolveApiBase() {
  if (typeof window !== "undefined" && /^https?:\/\//.test(window.location.origin)) {
    return window.location.origin;
  }

  return "https://localhost:3000";
}

function normalizeToolStatus(input: unknown): AgentToolLogStatus {
  if (input === "running" || input === "success" || input === "error") {
    return input;
  }
  return "success";
}

function normalizeToolLogs(input: unknown): AgentMessageResponse["toolLogs"] {
  if (!Array.isArray(input)) {
    return [];
  }

  return input.map((item, index) => {
    const source = item as Record<string, unknown>;
    return {
      id: typeof source.id === "string" ? source.id : `tool-${Date.now()}-${index}`,
      at: typeof source.at === "string" ? source.at : new Date().toLocaleTimeString("zh-CN", { hour12: false }),
      tool: typeof source.tool === "string" ? source.tool : "unknown.tool",
      status: normalizeToolStatus(source.status),
      summary: typeof source.summary === "string" ? source.summary : "工具执行结果已返回"
    };
  });
}

function normalizeAgentResponse(input: unknown): AgentMessageResponse {
  const source = (input ?? {}) as Record<string, unknown>;
  return {
    sessionId: typeof source.sessionId === "string" ? source.sessionId : "",
    status: source.status === "error" ? "error" : "success",
    reply: typeof source.reply === "string" ? source.reply : "",
    toolLogs: normalizeToolLogs(source.toolLogs),
    errorMessage: typeof source.errorMessage === "string" ? source.errorMessage : undefined,
    createdAt: typeof source.createdAt === "string" ? source.createdAt : new Date().toISOString()
  };
}

export async function postAgentMessage(payload: AgentMessageRequest): Promise<AgentMessageResponse> {
  const endpoint = `${resolveApiBase()}/api/agent/message`;
  let response: Response;

  try {
    response = await fetch(endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });
  } catch {
    throw new AgentApiError("SERVICE_OFFLINE", LOCAL_SERVICE_HINT);
  }

  if (response.status === 404 || response.status === 501 || response.status >= 500) {
    throw new AgentApiError("API_NOT_READY", API_NOT_READY_HINT, response.status);
  }

  let parsed: unknown = {};
  try {
    parsed = await response.json();
  } catch {
    parsed = {};
  }

  if (!response.ok) {
    throw new AgentApiError("REQUEST_FAILED", GENERIC_ERROR_HINT, response.status);
  }

  const normalized = normalizeAgentResponse(parsed);
  if (normalized.status === "error") {
    throw new AgentApiError("REQUEST_FAILED", normalized.errorMessage || GENERIC_ERROR_HINT);
  }

  return normalized;
}

export function getAgentErrorMessage(input: unknown): string {
  if (input instanceof AgentApiError) {
    return input.userMessage;
  }
  return GENERIC_ERROR_HINT;
}
