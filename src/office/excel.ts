import type { ExcelContextInfo } from "../types/office";

const EMPTY_SELECTION = {
  address: "-",
  text: "未选择单元格",
};

export async function getExcelContext(): Promise<ExcelContextInfo | null> {
  if (typeof Excel === "undefined") {
    return null;
  }

  return Excel.run(async (context) => {
    const workbook = context.workbook;
    const worksheet = workbook.worksheets.getActiveWorksheet();
    const range = workbook.getSelectedRange();

    workbook.load("name");
    worksheet.load("name");
    range.load(["address", "text"]);

    await context.sync();

    const selectionText = normalizeRangeText(range.text);
    const workbookName = normalizeOptionalString(workbook.name);
    const worksheetName = normalizeOptionalString(worksheet.name);

    return {
      workbookName,
      workbookLabel: workbookName ?? "当前工作簿名称不可用",
      activeWorksheetName: worksheetName,
      activeWorksheetLabel: worksheetName ?? "当前工作表名称不可用",
      selection: {
        address: normalizeOptionalString(range.address) ?? EMPTY_SELECTION.address,
        text: selectionText || EMPTY_SELECTION.text,
      },
    };
  });
}

export async function writeExcelSelectionNote(text: string): Promise<boolean> {
  if (typeof Excel === "undefined") {
    return false;
  }

  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.values = [[text]];
    await context.sync();
    return true;
  });
}

function normalizeRangeText(text: string | string[][] | undefined): string {
  if (typeof text === "string") {
    return text.trim();
  }

  if (Array.isArray(text)) {
    return text
      .map((row) =>
        row
          .map((cell) => (typeof cell === "string" ? cell.trim() : ""))
          .filter(Boolean)
          .join(" | "),
      )
      .filter(Boolean)
      .join("\n");
  }

  return "";
}

function normalizeOptionalString(value: string | undefined | null): string | null {
  if (!value) {
    return null;
  }

  const trimmed = value.trim();
  return trimmed.length > 0 ? trimmed : null;
}
