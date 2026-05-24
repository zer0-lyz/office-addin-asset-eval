type RibbonEvent = Office.AddinCommands.Event;

type CommandName =
  | "health"
  | "health-verbose"
  | "scan"
  | "scan-preview"
  | "stamp"
  | "stamp-iso"
  | "word-stamp";

type AnalyzePayload = {
  fileCount?: number;
  files?: Array<{ name?: string }>;
  error?: string;
};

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

function getApiBase(): string {
  if (typeof window !== "undefined" && /^https?:\/\//.test(window.location.origin)) {
    return window.location.origin;
  }
  return "https://localhost:3000";
}

async function writeSelectedText(text: string): Promise<void> {
  return new Promise<void>((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(text, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
        return;
      }
      reject(new Error(result.error?.message ?? "写入失败"));
    });
  });
}

async function fetchJson(path: string, init?: RequestInit): Promise<{ ok: boolean; status: number; payload: any }> {
  const response = await fetch(`${getApiBase()}${path}`, init);
  let payload: any = {};
  try {
    payload = await response.json();
  } catch {
    payload = {};
  }
  return { ok: response.ok, status: response.status, payload };
}

async function runAnalyze(): Promise<AnalyzePayload> {
  const pathRes = await fetchJson("/api/project/default-path");
  if (!pathRes.ok) {
    throw new Error(`读取默认目录失败（HTTP ${pathRes.status}）`);
  }

  const inputDir = pathRes.payload?.data?.defaultInputDir;
  const analyzeRes = await fetchJson("/api/project/analyze", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ inputDir })
  });

  if (!analyzeRes.ok) {
    const reason = String(analyzeRes.payload?.error ?? `HTTP ${analyzeRes.status}`);
    throw new Error(`资料扫描失败：${reason}`);
  }
  return analyzeRes.payload as AnalyzePayload;
}

async function executeCommand(command: CommandName): Promise<string> {
  if (command === "health") {
    const res = await fetchJson("/api/health");
    if (!res.ok) {
      return `健康检查失败：HTTP ${res.status}`;
    }
    return `健康检查通过：${res.payload?.service ?? "local-service"} / ${res.payload?.port ?? "-"} / ${res.payload?.timestamp ?? ""}`;
  }

  if (command === "health-verbose") {
    const res = await fetchJson("/api/health");
    const host = Office.context?.host ? String(Office.context.host) : "未知宿主";
    if (!res.ok) {
      return `健康检查（详细）失败：HTTP ${res.status} / ${host}`;
    }
    return `健康检查（详细）：${res.payload?.service ?? "local-service"} / ${res.payload?.port ?? "-"} / ${res.payload?.timestamp ?? ""} / ${host}`;
  }

  if (command === "scan") {
    const payload = await runAnalyze();
    return `资料扫描：${payload.fileCount ?? 0} 个文件`;
  }

  if (command === "scan-preview") {
    const payload = await runAnalyze();
    const sample = Array.isArray(payload.files)
      ? payload.files
          .slice(0, 3)
          .map((item) => item?.name ?? "unknown")
          .join("、")
      : "";
    return `执行摘要：共 ${payload.fileCount ?? 0} 个；样例 ${sample || "无"}`;
  }

  if (command === "stamp") {
    return `写入结果：${new Date().toLocaleString()}`;
  }

  if (command === "stamp-iso") {
    return `写入结果（ISO）：${new Date().toISOString()}`;
  }

  if (command === "word-stamp") {
    return `资产评估助手测试标记：${new Date().toLocaleString()}`;
  }

  throw new Error(`不支持的命令：${command}`);
}

async function runRibbonCommand(command: CommandName, event: RibbonEvent): Promise<void> {
  try {
    const output = await executeCommand(command);
    await writeSelectedText(output);
  } catch (error) {
    const reason = normalizeErrorMessage(error);
    await writeSelectedText(`命令执行失败：${reason}`);
  } finally {
    event.completed();
  }
}

async function runHealthCheckFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("health", event);
}

async function runHealthCheckVerboseFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("health-verbose", event);
}

async function scanProjectFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("scan", event);
}

async function scanProjectPreviewFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("scan-preview", event);
}

async function writeExcelStampFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("stamp", event);
}

async function writeExcelIsoStampFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("stamp-iso", event);
}

async function insertWordStampFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("word-stamp", event);
}

Office.onReady(() => {
  Office.actions.associate("runHealthCheckFromRibbon", runHealthCheckFromRibbon);
  Office.actions.associate("runHealthCheckVerboseFromRibbon", runHealthCheckVerboseFromRibbon);
  Office.actions.associate("scanProjectFromRibbon", scanProjectFromRibbon);
  Office.actions.associate("scanProjectPreviewFromRibbon", scanProjectPreviewFromRibbon);
  Office.actions.associate("writeExcelStampFromRibbon", writeExcelStampFromRibbon);
  Office.actions.associate("writeExcelIsoStampFromRibbon", writeExcelIsoStampFromRibbon);
  Office.actions.associate("insertWordStampFromRibbon", insertWordStampFromRibbon);
});
