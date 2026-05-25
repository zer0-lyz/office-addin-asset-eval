export type CommandName =
  | "health"
  | "health-verbose"
  | "scan"
  | "scan-preview"
  | "stamp"
  | "stamp-iso"
  | "word-stamp"
  | "word-table-format";

export const LOCAL_SERVICE_HINT = "请先启动本地服务（npm run service），再重试。";
const API_BASE = "https://localhost:3000";

const COMMAND_SET = new Set<CommandName>([
  "health",
  "health-verbose",
  "scan",
  "scan-preview",
  "stamp",
  "stamp-iso",
  "word-stamp",
  "word-table-format"
]);

export function isCommandName(value: string): value is CommandName {
  return COMMAND_SET.has(value as CommandName);
}

export function normalizeErrorMessage(input: unknown): string {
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
  const response = await fetch(`${API_BASE}${path}`, init);
  let payload: any = null;
  try {
    payload = await response.json();
  } catch {
    payload = null;
  }
  return { response, payload };
}

function normalizeFailureDetail(error: unknown): string {
  const text = error instanceof Error ? error.message : String(error ?? "未知错误");
  return text.replace(/\s+/g, " ").trim() || "未知错误";
}

async function applyWordTableFormat(): Promise<string> {
  if (typeof Word === "undefined") {
    return "当前宿主不是 Word，未执行表格统一设置。";
  }

  const summary = await Word.run(async (context) => {
    const tables = context.document.body.tables;
    tables.load("items");
    await context.sync();

    const total = tables.items.length;
    if (total === 0) {
      return "当前文档没有表格，未执行统一格式。";
    }

    let success = 0;
    let failed = 0;
    const failures: string[] = [];

    for (let index = 0; index < tables.items.length; index += 1) {
      const table = tables.items[index];
      let tableStepSuccess = 0;
      const runStep = async (label: string, action: () => void) => {
        try {
          action();
          await context.sync();
          tableStepSuccess += 1;
        } catch (error) {
          failures.push(`第 ${index + 1} 张表（${label}）：${normalizeFailureDetail(error)}`);
        }
      };

      try {
        await runStep("表格样式", () => {
          const tableAny = table as any;
          tableAny.styleBuiltIn = "TableGrid";
          tableAny.styleFirstColumn = false;
          tableAny.styleLastColumn = false;
          tableAny.styleBandedRows = false;
          tableAny.styleBandedColumns = false;
        });

        await runStep("字体", () => {
          const range = table.getRange();
          range.font.name = "Calibri";
          (range.font as any).nameFarEast = "等线";
          range.font.size = 10.5;
          range.font.color = "#1F2937";
        });

        await runStep("段落", () => {
          const rangeAny = table.getRange() as any;
          if (!rangeAny.paragraphFormat) {
            throw new Error("当前宿主不支持段落格式属性");
          }
          rangeAny.paragraphFormat.alignment = "Left";
          rangeAny.paragraphFormat.lineSpacing = 16;
          rangeAny.paragraphFormat.spaceBefore = 0;
          rangeAny.paragraphFormat.spaceAfter = 0;
        });

        await runStep("单元格内边距", () => {
          table.setCellPadding("Top", 4);
          table.setCellPadding("Bottom", 4);
          table.setCellPadding("Left", 4);
          table.setCellPadding("Right", 4);
        });

        await runStep("边框", () => {
          const borderLocations: Array<
            "Top" | "Left" | "Bottom" | "Right" | "InsideHorizontal" | "InsideVertical"
          > = ["Top", "Left", "Bottom", "Right", "InsideHorizontal", "InsideVertical"];
          borderLocations.forEach((location) => {
            const border = table.getBorder(location);
            border.type = "Single";
            border.width = 0.75;
            border.color = "#808080";
          });
        });

        await runStep("表头行样式", () => {
          const firstRow = table.rows.getFirstOrNullObject();
          firstRow.load("isNullObject");
        });

        const firstRow = table.rows.getFirstOrNullObject();
        firstRow.load("isNullObject");
        await context.sync();
        if (!firstRow.isNullObject) {
          await runStep("表头行加粗与底色", () => {
            const firstRowAny = firstRow as any;
            if (typeof firstRowAny.getRange === "function") {
              const firstRowRange = firstRowAny.getRange();
              firstRowRange.font.bold = true;
              firstRowRange.shadingColor = "#E8EEF7";
            } else if (firstRowAny.font) {
              firstRowAny.font.bold = true;
            } else {
              throw new Error("无法访问表头行范围");
            }
          });
        }

        if (tableStepSuccess > 0) {
          success += 1;
        } else {
          failed += 1;
          failures.push(`第 ${index + 1} 张表：未成功应用任何格式步骤`);
        }
      } catch (error) {
        failed += 1;
        failures.push(`第 ${index + 1} 张表：${normalizeFailureDetail(error)}`);
      }
    }

    const topFailures = failures.slice(0, 3);
    if (topFailures.length > 0) {
      return `表格统一设置完成：总计 ${total}，成功 ${success}，失败 ${failed}。失败示例：${topFailures.join("；")}`;
    }
    return `表格统一设置完成：总计 ${total}，成功 ${success}，失败 ${failed}。`;
  });

  await writeSelectedText(summary);
  return summary;
}

export async function executeRibbonCommand(command: CommandName): Promise<string> {
  if (command === "health") {
    const { response, payload } = await requestJson("/api/health");
    const text = response.ok
      ? `健康检查通过: ${payload?.service ?? "local-service"} / ${payload?.port ?? "-"} / ${payload?.timestamp ?? ""}`
      : `健康检查失败: HTTP ${response.status}`;
    await writeSelectedText(text);
    return text;
  }

  if (command === "health-verbose") {
    const { response, payload } = await requestJson("/api/health");
    const host = Office.context?.host ? String(Office.context.host) : "UnknownHost";
    const platform = Office.context?.platform ? String(Office.context.platform) : "UnknownPlatform";
    const text = response.ok
      ? `健康详细: ${payload?.service ?? "local-service"} | ${payload?.port ?? "-"} | ${payload?.timestamp ?? ""} | ${host}/${platform}`
      : `健康详细失败: HTTP ${response.status} | ${host}/${platform}`;
    await writeSelectedText(text);
    return text;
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
      return text;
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
    return text;
  }

  if (command === "stamp") {
    const text = `写入结果: ${new Date().toLocaleString()}`;
    await writeSelectedText(text);
    return text;
  }

  if (command === "stamp-iso") {
    const text = `写入结果(ISO): ${new Date().toISOString()}`;
    await writeSelectedText(text);
    return text;
  }

  if (command === "word-table-format") {
    return applyWordTableFormat();
  }

  const text = `资产评估助手测试标记: ${new Date().toLocaleString()}`;
  await writeSelectedText(text);
  return text;
}
