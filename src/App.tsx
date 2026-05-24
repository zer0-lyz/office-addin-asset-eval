import { FormEvent, KeyboardEvent, useEffect, useMemo, useRef, useState } from "react";
import { executeRibbonCommand, isCommandName, normalizeErrorMessage as normalizeRibbonError } from "./ribbon/command-core";

type OfficeHostState = {
  isReady: boolean;
  host: string;
  platform: string;
};

type ServiceState = {
  ok: boolean;
  loading: boolean;
  message: string;
  detail: string;
};

type SessionStatus = "idle" | "sending" | "success" | "error";
type ToolLogStatus = "success" | "error" | "running";

type ChatMessage = {
  id: string;
  role: "assistant" | "user";
  content: string;
  createdAt: string;
};

type ToolLogRecord = {
  id: string;
  at: string;
  tool: string;
  status: ToolLogStatus;
  summary: string;
};

type AgentMessageRequest = {
  sessionId: string;
  message: string;
  model: string;
  agent: string;
  context: {
    host: string;
    platform: string;
  };
};

type AgentMessageResponse = {
  sessionId: string;
  status: "success";
  reply: string;
  toolLogs: ToolLogRecord[];
  createdAt: string;
};

const LOCAL_SERVICE_HINT = "请先启动 npm run service，再重试。";
const GENERIC_ERROR_HINT = "消息发送失败，请点击“重试发送”。";
const RIBBON_FEEDBACK_KEY = "asset-eval-ribbon-feedback";
const RIBBON_CMD_KEY = "asset-eval-ribbon-cmd-seen";
const STATUS_LABELS: Record<SessionStatus, string> = {
  idle: "空闲",
  sending: "发送中",
  success: "成功",
  error: "异常"
};

const defaultHostState: OfficeHostState = {
  isReady: false,
  host: "未连接",
  platform: "未识别"
};

function normalizeErrorMessage(input: unknown): string {
  const raw = input instanceof Error ? input.message : String(input ?? "");
  const lower = raw.toLowerCase();

  if (
    lower.includes("failed to fetch") ||
    lower.includes("networkerror") ||
    lower.includes("load failed") ||
    lower.includes("string did not match the expected pattern")
  ) {
    return LOCAL_SERVICE_HINT;
  }

  return GENERIC_ERROR_HINT;
}

const wait = (ms: number) =>
  new Promise<void>((resolve) => {
    window.setTimeout(resolve, ms);
  });

async function mockSendMessage(payload: AgentMessageRequest): Promise<AgentMessageResponse> {
  await wait(520);

  if (payload.message.includes("模拟失败")) {
    throw new Error("MOCK_FAILED");
  }

  const now = new Date();
  const time = now.toLocaleTimeString("zh-CN", { hour12: false });
  const toolLogs: ToolLogRecord[] = [
    {
      id: `tool-${Date.now()}-ctx`,
      at: time,
      tool: "context.read",
      status: "success",
      summary: `已读取宿主上下文：${payload.context.host}/${payload.context.platform}`
    },
    {
      id: `tool-${Date.now()}-compose`,
      at: time,
      tool: "agent.compose",
      status: "success",
      summary: `已完成 mock 响应生成（模型：${payload.model}）`
    }
  ];

  if (payload.message.includes("扫描")) {
    toolLogs.push({
      id: `tool-${Date.now()}-scan`,
      at: time,
      tool: "project.scan.preview",
      status: "success",
      summary: "已模拟扫描结果：3 个文件样例"
    });
  }

  return {
    sessionId: payload.sessionId,
    status: "success",
    reply: `已收到：${payload.message}\n（mock）我会继续按“资产评估助手”流程处理下一步。`,
    toolLogs,
    createdAt: now.toISOString()
  };
}

export default function App() {
  const sessionIdRef = useRef(`session-${Date.now()}`);
  const messageEndRef = useRef<HTMLDivElement | null>(null);
  const handledCmdRef = useRef<string>("");

  const [officeState, setOfficeState] = useState<OfficeHostState>(defaultHostState);
  const [serviceState, setServiceState] = useState<ServiceState>({
    ok: false,
    loading: true,
    message: "检测本地服务",
    detail: "正在连接 /api/health"
  });
  const [sessionStatus, setSessionStatus] = useState<SessionStatus>("idle");
  const [recentError, setRecentError] = useState<string>("");
  const [model] = useState("mock-agent-v1");
  const [agent] = useState("asset-eval-assistant");
  const [draft, setDraft] = useState("");
  const [lastFailedMessage, setLastFailedMessage] = useState<string | null>(null);
  const [toolLogs, setToolLogs] = useState<ToolLogRecord[]>([]);
  const [lastRibbonFeedback, setLastRibbonFeedback] = useState<string>("暂未收到功能区动作反馈。");
  const [messages, setMessages] = useState<ChatMessage[]>([
    {
      id: "welcome",
      role: "assistant",
      content: "你好，我是资产评估助手。请先选择数据区域，然后告诉我你的需求。",
      createdAt: new Date().toLocaleTimeString("zh-CN", { hour12: false })
    }
  ]);

  useEffect(() => {
    if (typeof Office === "undefined" || typeof Office.onReady !== "function") {
      return;
    }

    Office.onReady((info) => {
      setOfficeState({
        isReady: true,
        host: info.host ? String(info.host) : "未知宿主",
        platform: info.platform ? String(info.platform) : "未知平台"
      });
    });
  }, []);

  useEffect(() => {
    let cancelled = false;

    async function checkService() {
      try {
        const response = await fetch("/api/health");
        const payload = await response.json();
        if (cancelled) return;
        setServiceState({
          ok: response.ok && payload.ok === true,
          loading: false,
          message: response.ok && payload.ok === true ? "本地服务已连接" : "本地服务异常",
          detail: response.ok
            ? `服务：${payload.service ?? "unknown"}，端口：${payload.port ?? "-"}`
            : `HTTP ${response.status}`
        });
      } catch (error) {
        if (cancelled) return;
        const detail = normalizeErrorMessage(error);
        setServiceState({
          ok: false,
          loading: false,
          message: "本地服务未连接",
          detail
        });
      }
    }

    void checkService();
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    messageEndRef.current?.scrollIntoView({ behavior: "smooth", block: "end" });
  }, [messages, sessionStatus]);

  useEffect(() => {
    const readFeedback = (raw: string | null) => {
      if (!raw) return;
      try {
        const payload = JSON.parse(raw) as {
          at?: string;
          command?: string;
          status?: "ok" | "error";
          detail?: string;
        };
        const at = payload.at ?? "--:--:--";
        const command = payload.command ?? "unknown";
        const status = payload.status === "error" ? "失败" : "成功";
        const detail = payload.detail ?? "";
        setLastRibbonFeedback(`${at} | ${command} | ${status}${detail ? ` | ${detail}` : ""}`);
      } catch {
        // Ignore malformed payloads.
      }
    };

    readFeedback(window.localStorage.getItem(RIBBON_FEEDBACK_KEY));

    const onStorage = (event: StorageEvent) => {
      if (event.key !== RIBBON_FEEDBACK_KEY) return;
      readFeedback(event.newValue);
    };

    window.addEventListener("storage", onStorage);
    return () => {
      window.removeEventListener("storage", onStorage);
    };
  }, []);

  const serviceStatusText = useMemo(() => {
    if (serviceState.loading) {
      return "正在检测本地服务...";
    }
    return serviceState.message;
  }, [serviceState]);
  const isWordHost = useMemo(() => /word/i.test(officeState.host), [officeState.host]);

  const appendMessage = (role: "assistant" | "user", content: string) => {
    setMessages((current) => [
      ...current,
      {
        id: `${role}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        role,
        content,
        createdAt: new Date().toLocaleTimeString("zh-CN", { hour12: false })
      }
    ]);
  };

  const appendToolLog = (record: ToolLogRecord) => {
    setToolLogs((current) => [record, ...current].slice(0, 80));
  };

  const runRibbonCmdFromTaskpane = async (cmd: string) => {
    if (!isCommandName(cmd)) {
      return;
    }
    const at = new Date().toLocaleTimeString("zh-CN", { hour12: false });
    appendToolLog({
      id: `tool-${Date.now()}-cmd-start`,
      at,
      tool: `ribbon.${cmd}`,
      status: "running",
      summary: "收到功能区命令，开始执行"
    });

    try {
      const resultText = await executeRibbonCommand(cmd);
      appendMessage("assistant", `已执行功能区命令：${cmd}`);
      appendToolLog({
        id: `tool-${Date.now()}-cmd-ok`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: `ribbon.${cmd}`,
        status: "success",
        summary: resultText
      });
    } catch (error) {
      const reason = normalizeRibbonError(error);
      appendMessage("assistant", `功能区命令执行失败：${reason}`);
      appendToolLog({
        id: `tool-${Date.now()}-cmd-fail`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: `ribbon.${cmd}`,
        status: "error",
        summary: reason
      });
    }
  };

  useEffect(() => {
    const readCmd = () => {
      const fromSearch = new URLSearchParams(window.location.search).get("cmd");
      const fromHash = new URLSearchParams(window.location.hash.replace(/^#/, "")).get("cmd");
      return fromSearch ?? fromHash;
    };

    const trigger = () => {
      const cmd = readCmd();
      if (!cmd) return;
      const dedupe = `${window.location.pathname}${window.location.search}${window.location.hash}`;
      if (handledCmdRef.current === dedupe) return;
      handledCmdRef.current = dedupe;
      window.sessionStorage.setItem(RIBBON_CMD_KEY, dedupe);
      void runRibbonCmdFromTaskpane(cmd);
    };

    trigger();
    window.addEventListener("hashchange", trigger);
    return () => {
      window.removeEventListener("hashchange", trigger);
    };
  }, []);

  const sendAgentMessage = async (messageText: string, isRetry = false) => {
    const text = messageText.trim();
    if (!text || sessionStatus === "sending") {
      return;
    }

    if (!isRetry) {
      appendMessage("user", text);
      setDraft("");
    } else {
      appendMessage("assistant", "正在重试上一条消息...");
    }

    setSessionStatus("sending");
    setRecentError("");

    if (!serviceState.ok) {
      setSessionStatus("error");
      setRecentError(LOCAL_SERVICE_HINT);
      setLastFailedMessage(text);
      appendMessage("assistant", LOCAL_SERVICE_HINT);
      appendToolLog({
        id: `tool-${Date.now()}-service-error`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "api.agent.message",
        status: "error",
        summary: "本地服务未连接，消息未发送"
      });
      return;
    }

    try {
      const response = await mockSendMessage({
        sessionId: sessionIdRef.current,
        message: text,
        model,
        agent,
        context: {
          host: officeState.host,
          platform: officeState.platform
        }
      });

      appendMessage("assistant", response.reply);
      response.toolLogs.forEach((record) => appendToolLog(record));
      setSessionStatus("success");
      setLastFailedMessage(null);
    } catch (error) {
      const reason = normalizeErrorMessage(error);
      setSessionStatus("error");
      setRecentError(reason);
      setLastFailedMessage(text);
      appendMessage("assistant", reason);
      appendToolLog({
        id: `tool-${Date.now()}-message-error`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "api.agent.message",
        status: "error",
        summary: "mock 请求失败，等待重试"
      });
    }
  };

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    void sendAgentMessage(draft);
  };

  const handleInputKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (event.key === "Enter" && !event.shiftKey) {
      event.preventDefault();
      if (draft.trim() && sessionStatus !== "sending") {
        void sendAgentMessage(draft);
      }
    }
  };

  return (
    <main className="agent-root">
      <header className="session-status-panel">
        <div>
          <p className="status-eyebrow">Asset Evaluation Assistant</p>
          <h1>Agent 对话面板</h1>
          <p className="status-meta">
            会话状态：
            <span className={`status-chip status-${sessionStatus}`}>{STATUS_LABELS[sessionStatus]}</span>
            <span className="status-divider">|</span>
            服务：{serviceStatusText}
          </p>
        </div>
        <div className="status-detail">
          {sessionStatus === "error" && recentError ? (
            <p className="error-text">最近错误：{recentError}</p>
          ) : (
            <p className="hint-text">提示：输入“模拟失败”可验证失败重试流程。</p>
          )}
          <div className="quick-action-row">
            <button
              type="button"
              className="retry-btn"
              onClick={() => void runRibbonCmdFromTaskpane("word-table-format")}
              disabled={!isWordHost || sessionStatus === "sending"}
            >
              统一当前文档表格格式
            </button>
          </div>
          <p className="hint-text">功能区最近动作：{lastRibbonFeedback}</p>
        </div>
      </header>

      <section className="panel-layout" aria-label="Agent 面板主体">
        <article className="chat-panel">
          <div className="message-stream" aria-label="消息列表">
            {messages.map((message) => (
              <article key={message.id} className={`message-row ${message.role}`}>
                <div className="message-role">{message.role === "user" ? "你" : "助手"}</div>
                <p>{message.content}</p>
                <time>{message.createdAt}</time>
              </article>
            ))}
            {sessionStatus === "sending" ? (
              <article className="message-row assistant sending">
                <div className="message-role">助手</div>
                <p>正在生成回复...</p>
              </article>
            ) : null}
            <div ref={messageEndRef} />
          </div>

          <form className="composer" onSubmit={handleSubmit}>
            <textarea
              value={draft}
              onChange={(event) => setDraft(event.target.value)}
              onKeyDown={handleInputKeyDown}
              rows={3}
              placeholder="请先选择数据区域，然后告诉我你的需求"
              disabled={sessionStatus === "sending"}
            />
            <div className="composer-footer">
              <span className="host-meta">
                宿主：{officeState.host} / {officeState.platform} / {officeState.isReady ? "已就绪" : "初始化中"}
              </span>
              <div className="composer-actions">
                <button
                  type="button"
                  className="retry-btn"
                  onClick={() => (lastFailedMessage ? void sendAgentMessage(lastFailedMessage, true) : undefined)}
                  disabled={sessionStatus === "sending" || !lastFailedMessage}
                >
                  重试发送
                </button>
                <button type="submit" className="send-btn" disabled={sessionStatus === "sending" || !draft.trim()}>
                  {sessionStatus === "sending" ? "发送中..." : "发送"}
                </button>
              </div>
            </div>
          </form>
        </article>

        <aside className="log-panel">
          <details open>
            <summary>工具日志（Mock，可替换 API 返回）</summary>
            <div className="tool-log-list">
              {toolLogs.length === 0 ? <p className="tool-log-empty">暂时没有工具调用记录。</p> : null}
              {toolLogs.map((log) => (
                <article key={log.id} className="tool-log-item">
                  <div className="tool-log-head">
                    <span className="tool-log-time">{log.at}</span>
                    <span className={`tool-log-status status-${log.status}`}>{log.status}</span>
                  </div>
                  <p className="tool-log-tool">{log.tool}</p>
                  <p className="tool-log-summary">{log.summary}</p>
                </article>
              ))}
            </div>
          </details>
        </aside>
      </section>
    </main>
  );
}
