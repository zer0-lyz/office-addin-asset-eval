import { useEffect, useMemo, useRef, useState } from "react";
import FeatureGrid from "./components/FeatureGrid";
import HostDiagnostics from "./components/HostDiagnostics";

type OfficeHostState = {
  isReady: boolean;
  host: string;
  platform: string;
};

const defaultHostState: OfficeHostState = {
  isReady: false,
  host: "未连接",
  platform: "未识别"
};

type ServiceState = {
  ok: boolean;
  loading: boolean;
  message: string;
  detail: string;
};

const COMMAND_EVENT_KEY = "asset-eval-command-event";
const LOCAL_SERVICE_HINT = "请先启动本地服务（npm run service），再重试。";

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
  if (!raw.trim()) {
    return "未知错误";
  }
  return raw;
}

export default function App() {
  const handledCommandRef = useRef<string | null>(null);
  const [officeState, setOfficeState] = useState<OfficeHostState>(defaultHostState);
  const [serviceState, setServiceState] = useState<ServiceState>({
    ok: false,
    loading: true,
    message: "检测本地服务",
    detail: "正在连接 /api/health"
  });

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
    if (!officeState.isReady || typeof window === "undefined") {
      return;
    }

    const getCurrentCommand = () => {
      const searchCmd = new URLSearchParams(window.location.search).get("cmd");
      if (searchCmd) return searchCmd;

      const hash = window.location.hash.startsWith("#") ? window.location.hash.slice(1) : window.location.hash;
      return new URLSearchParams(hash).get("cmd");
    };

    const writeSelectedText = async (text: string) => {
      const host = Office.context?.host ? String(Office.context.host) : "";
      if (host === "Excel" || host === String((Office as any).HostType?.Excel ?? "Excel")) {
        await Excel.run(async (context) => {
          const range = context.workbook.getSelectedRange();
          range.values = [[text]];
          await context.sync();
        });
        return;
      }

      await new Promise<void>((resolve, reject) => {
        Office.context.document.setSelectedDataAsync(text, (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            resolve();
            return;
          }
          reject(new Error(result.error?.message ?? "写入失败"));
        });
      });
    };

    const apiBase =
      typeof window !== "undefined" && /^https?:\/\//.test(window.location.origin)
        ? window.location.origin
        : "https://localhost:3000";
    const apiUrl = (path: string) => `${apiBase}${path}`;

    const runQuickCommand = async (cmd: string) => {
      try {
        if (cmd === "health") {
          const response = await fetch(apiUrl("/api/health"));
          const payload = await response.json();
          const text = response.ok
            ? `健康检查通过: ${payload.service ?? "local-service"} / ${payload.port ?? "-"} / ${payload.timestamp ?? ""}`
            : `健康检查失败: HTTP ${response.status}`;
          await writeSelectedText(text);
          return;
        }

        if (cmd === "health-verbose") {
          const response = await fetch(apiUrl("/api/health"));
          const payload = await response.json();
          const hostText = `${officeState.host}/${officeState.platform}`;
          const text = response.ok
            ? `健康详细: ${payload.service ?? "local-service"} | ${payload.port ?? "-"} | ${payload.timestamp ?? ""} | ${hostText}`
            : `健康详细失败: HTTP ${response.status} | ${hostText}`;
          await writeSelectedText(text);
          return;
        }

        if (cmd === "scan") {
          const pathResponse = await fetch(apiUrl("/api/project/default-path"));
          const pathPayload = await pathResponse.json();
          const inputDir = pathPayload?.data?.defaultInputDir;

          const response = await fetch(apiUrl("/api/project/analyze"), {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ inputDir })
          });
          const payload = await response.json();
          const text = response.ok
            ? `资料扫描: ${payload.fileCount ?? 0} 个文件`
            : `资料扫描失败: ${payload.error ?? "SCAN_FAILED"}`;
          await writeSelectedText(text);
          return;
        }

        if (cmd === "scan-preview") {
          const pathResponse = await fetch(apiUrl("/api/project/default-path"));
          const pathPayload = await pathResponse.json();
          const inputDir = pathPayload?.data?.defaultInputDir;
          const response = await fetch(apiUrl("/api/project/analyze"), {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ inputDir })
          });
          const payload = await response.json();
          const sample = Array.isArray(payload?.files)
            ? payload.files.slice(0, 3).map((f: { name?: string }) => f.name ?? "unknown").join(", ")
            : "";
          const text = response.ok
            ? `扫描预览: ${payload.fileCount ?? 0} 个 | ${sample || "无样例"}`
            : `扫描预览失败: ${payload.error ?? "SCAN_PREVIEW_FAILED"}`;
          await writeSelectedText(text);
          return;
        }

        if (cmd === "stamp") {
          await writeSelectedText(`资产评估助手打点: ${new Date().toLocaleString()}`);
          return;
        }

        if (cmd === "stamp-iso") {
          await writeSelectedText(`资产评估助手ISO: ${new Date().toISOString()}`);
          return;
        }

        if (cmd === "word-stamp") {
          await writeSelectedText(`资产评估助手测试标记: ${new Date().toLocaleString()}`);
        }
      } catch (error) {
        const reason = normalizeErrorMessage(error);
        await writeSelectedText(`命令执行失败：${reason}`);
      }
    };

    const triggerFromLocation = () => {
      const cmd = getCurrentCommand();
      if (!cmd || handledCommandRef.current === cmd) {
        return;
      }
      handledCommandRef.current = cmd;
      void runQuickCommand(cmd);
    };

    const triggerFromStorage = (event: StorageEvent) => {
      if (event.key !== COMMAND_EVENT_KEY || !event.newValue) {
        return;
      }

      try {
        const payload = JSON.parse(event.newValue) as { command?: string; id?: string };
        if (!payload.command || !payload.id || handledCommandRef.current === payload.id) {
          return;
        }
        handledCommandRef.current = payload.id;
        void runQuickCommand(payload.command);
      } catch {
        // Ignore malformed command payloads.
      }
    };

    const triggerFromCustomEvent = (event: Event) => {
      const custom = event as CustomEvent<{ command?: string; id?: string }>;
      const payload = custom.detail;
      if (!payload?.command || !payload?.id || handledCommandRef.current === payload.id) {
        return;
      }
      handledCommandRef.current = payload.id;
      void runQuickCommand(payload.command);
    };

    triggerFromLocation();
    window.addEventListener("hashchange", triggerFromLocation);
    window.addEventListener("storage", triggerFromStorage);
    window.addEventListener("asset-eval-command", triggerFromCustomEvent);

    return () => {
      window.removeEventListener("hashchange", triggerFromLocation);
      window.removeEventListener("storage", triggerFromStorage);
      window.removeEventListener("asset-eval-command", triggerFromCustomEvent);
    };
  }, [officeState.isReady]);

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

  const serviceStatus = useMemo(() => {
    if (serviceState.loading) {
      return {
        label: "检测本地服务",
        detail: "正在连接本机 API"
      };
    }

    return {
      label: serviceState.message,
      detail: serviceState.detail
    };
  }, [serviceState]);

  return (
    <main className="shell">
      <header className="hero">
        <div>
          <p className="eyebrow">Asset Evaluation Assistant</p>
          <h1>资产评估助手</h1>
          <p className="summary">
            本地侧载 Office 插件 v0。当前版本用于验证 Word/Excel 任务窗格、本地服务、宿主诊断和基础功能入口。
          </p>
        </div>
      </header>

      <section className="status-grid" aria-label="插件状态">
        <article className="panel">
          <h2>宿主环境</h2>
          <dl className="kv">
            <div>
              <dt>连接状态</dt>
              <dd>{officeState.isReady ? "已初始化" : "等待中"}</dd>
            </div>
            <div>
              <dt>宿主应用</dt>
              <dd>{officeState.host}</dd>
            </div>
            <div>
              <dt>运行平台</dt>
              <dd>{officeState.platform}</dd>
            </div>
          </dl>
        </article>

        <article className="panel">
          <h2>服务状态</h2>
          <div className={`service-card ${serviceState.ok ? "service-ok" : "service-warn"}`}>
            <strong>{serviceStatus.label}</strong>
            <p>{serviceStatus.detail}</p>
          </div>
        </article>
      </section>

      <HostDiagnostics />

      <section className="panel" aria-label="资产评估功能">
        <div className="section-head">
          <h2>功能导航</h2>
          <span className="badge">v0 骨架</span>
        </div>
        <FeatureGrid />
      </section>
    </main>
  );
}
