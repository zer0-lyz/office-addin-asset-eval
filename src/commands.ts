import { applyWordDefaultTableTemplate, insertRandomWordTestTables } from "./office";

type RibbonEvent = Office.AddinCommands.Event;

type CommandName =
  | "health"
  | "health-verbose"
  | "scan"
  | "scan-preview"
  | "stamp"
  | "stamp-iso"
  | "word-stamp"
  | "word-table-format"
  | "word-table-test";

const LOCAL_SERVICE_HINT = "请先启动本地服务（npm run service），再重试。";
const API_BASE = "https://localhost:3000";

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
  return raw.trim() || "未知错误";
}

function getApiUrl(path: string): string {
  return `${API_BASE}${path}`;
}

async function writeSelectedText(text: string): Promise<void> {
  const host = Office.context?.host ? String(Office.context.host) : "";
  const excelHost = String((Office as any).HostType?.Excel ?? "Excel");

  if (host === "Excel" || host === excelHost) {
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
}

async function requestJson(path: string, init?: RequestInit): Promise<{ response: Response; payload: any }> {
  const response = await fetch(getApiUrl(path), init);
  let payload: any = null;
  try {
    payload = await response.json();
  } catch {
    payload = null;
  }
  return { response, payload };
}

async function runQuickCommand(command: CommandName): Promise<void> {
  if (command === "health") {
    const { response, payload } = await requestJson("/api/health");
    const text = response.ok
      ? `健康检查通过: ${payload?.service ?? "local-service"} / ${payload?.port ?? "-"} / ${payload?.timestamp ?? ""}`
      : `健康检查失败: HTTP ${response.status}`;
    await writeSelectedText(text);
    return;
  }

  if (command === "health-verbose") {
    const { response, payload } = await requestJson("/api/health");
    const host = Office.context?.host ? String(Office.context.host) : "UnknownHost";
    const platform = Office.context?.platform ? String(Office.context.platform) : "UnknownPlatform";
    const text = response.ok
      ? `健康详细: ${payload?.service ?? "local-service"} | ${payload?.port ?? "-"} | ${payload?.timestamp ?? ""} | ${host}/${platform}`
      : `健康详细失败: HTTP ${response.status} | ${host}/${platform}`;
    await writeSelectedText(text);
    return;
  }

  if (command === "scan" || command === "scan-preview") {
    const { payload: pathPayload } = await requestJson("/api/project/default-path");
    const inputDir = pathPayload?.data?.defaultInputDir;
    const { response, payload } = await requestJson("/api/project/analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ inputDir })
    });

    if (command === "scan") {
      const text = response.ok
        ? `资料扫描: ${payload?.fileCount ?? 0} 个文件`
        : `资料扫描失败: ${payload?.error ?? `HTTP ${response.status}`}`;
      await writeSelectedText(text);
      return;
    }

    const sample = Array.isArray(payload?.files)
      ? payload.files
          .slice(0, 3)
          .map((f: { name?: string }) => f?.name ?? "unknown")
          .join(", ")
      : "";
    const text = response.ok
      ? `执行摘要: ${payload?.fileCount ?? 0} 个 | ${sample || "无样例"}`
      : `执行摘要失败: ${payload?.error ?? `HTTP ${response.status}`}`;
    await writeSelectedText(text);
    return;
  }

  if (command === "stamp") {
    await writeSelectedText(`写入结果: ${new Date().toLocaleString()}`);
    return;
  }

  if (command === "stamp-iso") {
    await writeSelectedText(`写入结果(ISO): ${new Date().toISOString()}`);
    return;
  }

  if (command === "word-stamp") {
    await writeSelectedText(`资产评估助手测试标记: ${new Date().toLocaleString()}`);
    return;
  }

  if (command === "word-table-format") {
    const result = await applyWordDefaultTableTemplate();
    if (result.appliedCount <= 0) {
      throw new Error(result.message);
    }
    return;
  }

  if (command === "word-table-test") {
    const wrote = await insertRandomWordTestTables();
    if (!wrote) {
      throw new Error("当前不是 Word 宿主，无法插入测试表格。");
    }
    return;
  }
}

async function runRibbonCommand(command: CommandName, event: RibbonEvent): Promise<void> {
  try {
    await runQuickCommand(command);
  } catch (error) {
    const reason = normalizeErrorMessage(error);
    // Avoid polluting Word table cells when table-format commands fail.
    if (command === "word-table-format" || command === "word-table-test") {
      console.warn(`[word-command-failed] ${command}: ${reason}`);
    } else {
      await writeSelectedText(`命令执行失败：${reason}`);
    }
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

async function applyWordDefaultTemplateFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("word-table-format", event);
}

async function insertWordTestTablesFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("word-table-test", event);
}

Office.onReady(() => {
  Office.actions.associate("runHealthCheckFromRibbon", runHealthCheckFromRibbon);
  Office.actions.associate("runHealthCheckVerboseFromRibbon", runHealthCheckVerboseFromRibbon);
  Office.actions.associate("scanProjectFromRibbon", scanProjectFromRibbon);
  Office.actions.associate("scanProjectPreviewFromRibbon", scanProjectPreviewFromRibbon);
  Office.actions.associate("writeExcelStampFromRibbon", writeExcelStampFromRibbon);
  Office.actions.associate("writeExcelIsoStampFromRibbon", writeExcelIsoStampFromRibbon);
  Office.actions.associate("insertWordStampFromRibbon", insertWordStampFromRibbon);
  Office.actions.associate("applyWordDefaultTemplateFromRibbon", applyWordDefaultTemplateFromRibbon);
  Office.actions.associate("insertWordTestTablesFromRibbon", insertWordTestTablesFromRibbon);
});
