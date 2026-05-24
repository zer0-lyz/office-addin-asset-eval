import { FormEvent, KeyboardEvent, useEffect, useMemo, useRef, useState } from "react";
import { getAgentErrorMessage, postAgentMessage } from "./components/agentApi";
import type { AgentChatMessage, AgentSessionStatus, AgentToolLog } from "./components/agentTypes";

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

const LOCAL_SERVICE_HINT = "请先启动 npm run service，再重试。";
const GENERIC_ERROR_HINT = "消息发送失败，请点击“重试发送”。";
const STATUS_LABELS: Record<AgentSessionStatus, string> = {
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

export default function App() {
  const sessionIdRef = useRef(`session-${Date.now()}`);
  const messageEndRef = useRef<HTMLDivElement | null>(null);

  const [officeState, setOfficeState] = useState<OfficeHostState>(defaultHostState);
  const [serviceState, setServiceState] = useState<ServiceState>({
    ok: false,
    loading: true,
    message: "检测本地服务",
    detail: "正在连接 /api/health"
  });
  const [sessionStatus, setSessionStatus] = useState<AgentSessionStatus>("idle");
  const [recentError, setRecentError] = useState<string>("");
  const [model] = useState("mock-agent-v1");
  const [agent] = useState("asset-eval-assistant");
  const [draft, setDraft] = useState("");
  const [lastFailedMessage, setLastFailedMessage] = useState<string | null>(null);
  const [toolLogs, setToolLogs] = useState<AgentToolLog[]>([]);
  const [toolLogNotice, setToolLogNotice] = useState("");
  const [messages, setMessages] = useState<AgentChatMessage[]>([
    {
      id: "welcome",
      role: "assistant",
      content: "你好，我是资产评估助手。请先选择数据区域，然后告诉我你的需求。",
      createdAt: new Date().toLocaleTimeString("zh-CN", { hour12: false })
    }
  ]);

  const sessionShortId = useMemo(() => sessionIdRef.current.slice(-8), []);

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

  const serviceStatusText = useMemo(() => {
    if (serviceState.loading) {
      return "正在检测本地服务...";
    }
    return serviceState.message;
  }, [serviceState]);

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

  const appendToolLog = (record: AgentToolLog) => {
    setToolLogs((current) => [record, ...current].slice(0, 80));
  };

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
    setToolLogNotice("");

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
      const response = await postAgentMessage({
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
      if (response.toolLogs.length > 0) {
        response.toolLogs.forEach((record) => appendToolLog(record));
      } else {
        setToolLogNotice("本次无工具调用记录。");
      }
      setSessionStatus("success");
      setLastFailedMessage(null);
    } catch (error) {
      const reason = getAgentErrorMessage(error);
      setSessionStatus("error");
      setRecentError(reason);
      setLastFailedMessage(text);
      appendMessage("assistant", reason);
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
        <div className="status-main">
          <div>
            <p className="status-eyebrow">Asset Evaluation Assistant</p>
            <h1>Agent 对话面板</h1>
          </div>
          <div className="status-tags">
            <span className={`status-chip status-${sessionStatus}`}>{STATUS_LABELS[sessionStatus]}</span>
            <span className={`status-chip ${serviceState.ok ? "status-success" : "status-error"}`}>{serviceStatusText}</span>
          </div>
        </div>
        <p className="status-meta">
          会话：#{sessionShortId} | 模型：{model} | 宿主：{officeState.host}/{officeState.platform}
        </p>
        <div className="status-detail">
          {sessionStatus === "error" && recentError ? (
            <p className="error-text">最近错误：{recentError}</p>
          ) : (
            <p className="hint-text">提示：输入“模拟失败”可验证失败重试流程。</p>
          )}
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
              <div className="composer-meta">
                <span className="host-meta">宿主状态：{officeState.isReady ? "已就绪" : "初始化中"}</span>
                <span className="composer-status">
                  {sessionStatus === "sending" ? "正在发送请求..." : `输入长度：${draft.trim().length} 字`}
                </span>
              </div>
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
            <summary>工具日志（API 回传）</summary>
            <div className="tool-log-list">
              {toolLogNotice ? <p className="tool-log-notice">{toolLogNotice}</p> : null}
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
