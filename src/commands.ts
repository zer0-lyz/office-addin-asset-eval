import { CommandName, executeRibbonCommand, normalizeErrorMessage } from "./ribbon/command-core";

type RibbonEvent = Office.AddinCommands.Event;
const RIBBON_FEEDBACK_KEY = "asset-eval-ribbon-feedback";

async function writeFallbackText(text: string): Promise<void> {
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

function emitRibbonFeedback(command: CommandName, status: "ok" | "error", detail: string): void {
  try {
    const payload = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
      command,
      status,
      detail
    };
    window.localStorage.setItem(RIBBON_FEEDBACK_KEY, JSON.stringify(payload));
  } catch {
    // Ignore storage failures in command runtime.
  }
}

async function runRibbonCommand(command: CommandName, event: RibbonEvent): Promise<void> {
  try {
    const result = await executeRibbonCommand(command);
    emitRibbonFeedback(command, "ok", result);
  } catch (error) {
    const reason = normalizeErrorMessage(error);
    try {
      await writeFallbackText(`命令执行失败：${reason}`);
    } catch {
      // Ignore fallback write failure and keep feedback emission.
    }
    emitRibbonFeedback(command, "error", reason);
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

async function applyWordTableFormatFromRibbon(event: RibbonEvent): Promise<void> {
  await runRibbonCommand("word-table-format", event);
}

Office.onReady(() => {
  Office.actions.associate("runHealthCheckFromRibbon", runHealthCheckFromRibbon);
  Office.actions.associate("runHealthCheckVerboseFromRibbon", runHealthCheckVerboseFromRibbon);
  Office.actions.associate("scanProjectFromRibbon", scanProjectFromRibbon);
  Office.actions.associate("scanProjectPreviewFromRibbon", scanProjectPreviewFromRibbon);
  Office.actions.associate("writeExcelStampFromRibbon", writeExcelStampFromRibbon);
  Office.actions.associate("writeExcelIsoStampFromRibbon", writeExcelIsoStampFromRibbon);
  Office.actions.associate("insertWordStampFromRibbon", insertWordStampFromRibbon);
  Office.actions.associate("applyWordTableFormatFromRibbon", applyWordTableFormatFromRibbon);
});
