type RibbonEvent = Office.AddinCommands.Event;

function writeSelectedText(text: string): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(text, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
        return;
      }
      reject(new Error(result.error?.message ?? "写入失败"));
    });
  });
}

async function safeWriteSelectedText(text: string): Promise<void> {
  try {
    await writeSelectedText(text);
  } catch {
    // Swallow write failures in command runtime to prevent debug window popups.
  }
}

async function runHealthCheckFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    const response = await fetch("/api/health");
    const payload = await response.json();
    const text = response.ok
      ? `健康检查通过: ${payload.service ?? "local-service"} / ${payload.port ?? "-"} / ${payload.timestamp ?? ""}`
      : `健康检查失败: HTTP ${response.status}`;
    await safeWriteSelectedText(text);
  } catch (error) {
    await safeWriteSelectedText(`健康检查异常: ${error instanceof Error ? error.message : "unknown error"}`);
  } finally {
    event.completed();
  }
}

async function scanProjectFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    const pathResponse = await fetch("/api/project/default-path");
    const pathPayload = await pathResponse.json();
    const inputDir = pathPayload?.data?.defaultInputDir;

    const response = await fetch("/api/project/analyze", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ inputDir }),
    });
    const payload = await response.json();
    const text = response.ok
      ? `资料扫描: ${payload.fileCount ?? 0} 个文件`
      : `资料扫描失败: ${payload.error ?? "SCAN_FAILED"}`;
    await safeWriteSelectedText(text);
  } catch (error) {
    await safeWriteSelectedText(`资料扫描异常: ${error instanceof Error ? error.message : "unknown error"}`);
  } finally {
    event.completed();
  }
}

async function writeExcelStampFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    const timestamp = new Date().toLocaleString();
    await safeWriteSelectedText(`资产评估助手打点: ${timestamp}`);
  } catch (error) {
    await safeWriteSelectedText(`写入时间戳失败: ${error instanceof Error ? error.message : "unknown error"}`);
  } finally {
    event.completed();
  }
}

async function insertWordStampFromRibbon(event: RibbonEvent): Promise<void> {
  try {
    const timestamp = new Date().toLocaleString();
    await safeWriteSelectedText(`资产评估助手测试标记: ${timestamp}`);
  } catch (error) {
    await safeWriteSelectedText(`Word 插入失败: ${error instanceof Error ? error.message : "unknown error"}`);
  } finally {
    event.completed();
  }
}

Office.onReady(() => {
  Office.actions.associate("runHealthCheckFromRibbon", runHealthCheckFromRibbon);
  Office.actions.associate("scanProjectFromRibbon", scanProjectFromRibbon);
  Office.actions.associate("writeExcelStampFromRibbon", writeExcelStampFromRibbon);
  Office.actions.associate("insertWordStampFromRibbon", insertWordStampFromRibbon);
});
