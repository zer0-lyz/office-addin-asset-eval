import type { WordContextInfo } from "../types/office";

const CONNECTION_TEST_TEXT = "资产评估助手已连接";
const DEFAULT_TEMPLATE_ROW_HEIGHT_PT = 17.01; // 0.6 cm
const DEFAULT_TEMPLATE_LINE_SPACING_PT = 12; // Single line spacing baseline
const DEFAULT_TEMPLATE_FONT_ASCII = "Times New Roman";
const DEFAULT_TEMPLATE_FONT_EAST_ASIA = "宋体";

export type WordTableApplyScope = "single-table" | "all-tables";

export type WordTableFormatSettings = {
  styleBuiltIn: Word.BuiltInStyleName;
  fontName: string;
  fontSize: number;
  fontColor: string;
  headerFill: string;
  bodyFill: string;
  borderColor: string;
  borderType: Word.BorderType;
  borderWidth: number;
  tableAlignment: Word.Alignment;
  cellAlignment: Word.Alignment;
  headerRowCount: number;
  bandedRows: boolean;
  bandedColumns: boolean;
  firstColumn: boolean;
  lastColumn: boolean;
  totalRow: boolean;
};

export type WordTableContextInfo = {
  hasTableSelection: boolean;
  selectedTableIndex: number | null;
  tableCount: number;
};

export const DEFAULT_WORD_TABLE_FORMAT_SETTINGS: WordTableFormatSettings = {
  styleBuiltIn: Word.BuiltInStyleName.tableGrid,
  fontName: DEFAULT_TEMPLATE_FONT_EAST_ASIA,
  fontSize: 9,
  fontColor: "#000000",
  headerFill: "#FFFFFF",
  bodyFill: "#FFFFFF",
  borderColor: "#000000",
  borderType: Word.BorderType.single,
  borderWidth: 1,
  tableAlignment: Word.Alignment.left,
  cellAlignment: Word.Alignment.left,
  headerRowCount: 1,
  bandedRows: false,
  bandedColumns: false,
  firstColumn: false,
  lastColumn: false,
  totalRow: false,
};

type RandomTableTheme = {
  title: string;
  styleBuiltIn: Word.BuiltInStyleName;
  fontName: string;
  fontSize: number;
  fontColor: string;
  headerFill: string;
  bodyFill: string;
  borderColor: string;
  borderType: Word.BorderType;
  borderWidth: number;
  rowCount: number;
  columnCount: number;
};

const RANDOM_TABLE_THEMES: RandomTableTheme[] = [
  {
    title: "表格 A",
    styleBuiltIn: Word.BuiltInStyleName.tableGrid,
    fontName: "Arial",
    fontSize: 10,
    fontColor: "#1E3A5F",
    headerFill: "#DDEBFA",
    bodyFill: "#F7FBFF",
    borderColor: "#4F86C6",
    borderType: Word.BorderType.single,
    borderWidth: 1,
    rowCount: 5,
    columnCount: 4,
  },
  {
    title: "表格 B",
    styleBuiltIn: Word.BuiltInStyleName.gridTable4_Accent3,
    fontName: "Georgia",
    fontSize: 12,
    fontColor: "#244B33",
    headerFill: "#E4F4E8",
    bodyFill: "#FAFFF9",
    borderColor: "#4E8F69",
    borderType: Word.BorderType.double,
    borderWidth: 1.5,
    rowCount: 4,
    columnCount: 3,
  },
  {
    title: "表格 C",
    styleBuiltIn: Word.BuiltInStyleName.listTable2_Accent2,
    fontName: "Consolas",
    fontSize: 9,
    fontColor: "#3A3555",
    headerFill: "#EFEAFB",
    bodyFill: "#FCFAFF",
    borderColor: "#7A67A8",
    borderType: Word.BorderType.dashed,
    borderWidth: 1,
    rowCount: 6,
    columnCount: 5,
  },
];

export async function getWordContext(): Promise<WordContextInfo | null> {
  if (typeof Word === "undefined") {
    return null;
  }

  return Word.run(async (context) => {
    const body = context.document.body;
    const selection = context.document.getSelection();

    body.load("text");
    selection.load("text");

    await context.sync();

    const bodyText = normalizeText(body.text);
    const selectedText = normalizeText(selection.text);

    return {
      hasBody: bodyText.length > 0,
      isEmpty: bodyText.length === 0,
      selectedText,
      selectionLabel: selectedText || "当前未选中文本",
    };
  });
}

export async function getWordTableContext(): Promise<WordTableContextInfo | null> {
  if (typeof Word === "undefined") {
    return null;
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    const selectedTable = selection.parentTableOrNullObject;
    const tables = context.document.body.tables;

    selectedTable.load("isNullObject");
    tables.load("items");

    await context.sync();

    return {
      hasTableSelection: !selectedTable.isNullObject,
      selectedTableIndex: selectedTable.isNullObject ? null : 0,
      tableCount: tables.items.length,
    };
  });
}

export async function insertConnectionTestText(): Promise<boolean> {
  if (typeof Word === "undefined") {
    return false;
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(CONNECTION_TEST_TEXT, Word.InsertLocation.replace);
    await context.sync();
    return true;
  });
}

export async function insertWordTestStamp(text: string): Promise<boolean> {
  if (typeof Word === "undefined") {
    return false;
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(text, Word.InsertLocation.replace);
    await context.sync();
    return true;
  });
}

export async function insertRandomWordTestTables(): Promise<boolean> {
  if (typeof Word === "undefined") {
    return false;
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    let anchor: Word.Range | Word.Paragraph = selection;

    for (const theme of RANDOM_TABLE_THEMES) {
      const values = buildTableValues(theme);
      const table = anchor.insertTable(theme.rowCount, theme.columnCount, Word.InsertLocation.after, values) as Word.Table;

      await context.sync();
      await applyTableThemeSafely(context, table, theme);
      anchor = table.getRange("After");
    }

    return true;
  });
}

export async function applyWordTableFormatting(
  scope: WordTableApplyScope,
  settings: WordTableFormatSettings,
): Promise<{ appliedCount: number; hasSelection: boolean; message: string }> {
  if (typeof Word === "undefined") {
    return {
      appliedCount: 0,
      hasSelection: false,
      message: "当前不是 Word 宿主。"
    };
  }

  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    const selectedTable = selection.parentTableOrNullObject;
    const tables = context.document.body.tables;

    selectedTable.load("isNullObject");
    tables.load("items");

    await context.sync();

    const targetTables =
      scope === "single-table"
        ? selectedTable.isNullObject
          ? []
          : [selectedTable]
        : tables.items;

    if (targetTables.length === 0) {
      return {
        appliedCount: 0,
        hasSelection: !selectedTable.isNullObject,
        message: scope === "single-table" ? "请先把光标放进一个表格里，再应用单表格式。" : "当前文档里没有可应用的表格。"
      };
    }

    for (const table of targetTables) {
      table.load("rowCount");
      table.rows.load("items");
    }

    await context.sync();

    for (const table of targetTables) {
      for (const row of table.rows.items) {
        row.load("cellCount,values");
        row.cells.load("items");
      }
    }

    await context.sync();

    for (const table of targetTables) {
      applyTableSettingsToTable(table, settings);
    }

    await context.sync();

    return {
      appliedCount: targetTables.length,
      hasSelection: !selectedTable.isNullObject,
      message:
        scope === "single-table"
          ? "已将格式应用到当前表格。"
          : `已将格式应用到全文 ${targetTables.length} 个表格。`
    };
  });
}

export async function applyWordDefaultTableTemplate(): Promise<{ appliedCount: number; message: string }> {
  if (typeof Word === "undefined") {
    return {
      appliedCount: 0,
      message: "当前不是 Word 宿主。"
    };
  }

  return Word.run(async (context) => {
    const tables = context.document.body.tables;
    tables.load("items,rowCount");
    await context.sync();

    if (tables.items.length === 0) {
      return {
        appliedCount: 0,
        message: "当前文档里没有可应用的表格。"
      };
    }

    for (const table of tables.items) {
      table.rows.load("items");
    }
    await context.sync();

    let appliedCount = 0;
    const errors: string[] = [];

    for (let index = 0; index < tables.items.length; index += 1) {
      const table = tables.items[index];
      try {
        for (const row of table.rows.items) {
          row.load("rowIndex,cellCount,values");
          row.cells.load("items");
        }
        await context.sync();

        applyDefaultTemplateToTable(table);
        await context.sync();
        appliedCount += 1;
      } catch (error) {
        const reason = error instanceof Error ? error.message : String(error ?? "未知错误");
        errors.push(`第 ${index + 1} 个表格：${reason}`);
      }
    }

    if (errors.length > 0) {
      const top = errors.slice(0, 2).join("；");
      return {
        appliedCount,
        message: `已应用 ${appliedCount}/${tables.items.length} 个表格。部分失败：${top}`
      };
    }

    return {
      appliedCount,
      message: `已按默认模板应用到全文 ${appliedCount} 个表格。`
    };
  });
}

function buildTableValues(theme: RandomTableTheme): string[][] {
  const header = [
    theme.title,
    ...Array.from({ length: theme.columnCount - 1 }, (_, index) => {
      const fieldIndex = index + 1;
      if (fieldIndex === 1) return "数量";
      if (fieldIndex === 2) return "金额";
      return `字段 ${fieldIndex}`;
    }),
  ];
  const rows = Array.from({ length: theme.rowCount - 1 }, (_, rowIndex) => {
    const dataCells = Array.from({ length: theme.columnCount - 1 }, (_, columnOffset) => {
      const fieldIndex = columnOffset + 1;
      if (fieldIndex === 1) {
        return numericIntegerToken(rowIndex + 1);
      }
      if (fieldIndex === 2) {
        return numericDecimalToken(rowIndex + 1);
      }
      return randomToken(theme.title, rowIndex + 1, fieldIndex);
    });
    return [`记录 ${rowIndex + 1}`, ...dataCells];
  });

  return [header, ...rows].map((row) => row.slice(0, theme.columnCount));
}

function numericIntegerToken(rowIndex: number): string {
  return String(1200 + rowIndex * 37);
}

function numericDecimalToken(rowIndex: number): string {
  return (500 + rowIndex * 128.75).toFixed(2);
}

function randomToken(seed: string, rowIndex: number, columnIndex: number): string {
  const randomPart = Math.random().toString(36).slice(2, 6).toUpperCase();
  return `${seed.slice(0, 2).toUpperCase()}-${rowIndex}${columnIndex}-${randomPart}`;
}

async function applyTableThemeSafely(
  context: Word.RequestContext,
  table: Word.Table,
  theme: RandomTableTheme,
): Promise<void> {
  await syncTableStyleStep(context, `${theme.title}-base`, () => {
    table.styleBuiltIn = theme.styleBuiltIn;
    table.styleBandedRows = true;
    table.styleBandedColumns = false;
    table.styleFirstColumn = false;
    table.styleLastColumn = false;
    table.styleTotalRow = false;
    table.alignment = "Centered";
    table.horizontalAlignment = "Left";
    table.verticalAlignment = "Top";
    table.headerRowCount = 1;
    table.shadingColor = theme.bodyFill;
    table.autoFitBehavior("Window");
  });

  await syncTableStyleStep(context, `${theme.title}-padding`, () => {
    table.setCellPadding("Top", 4);
    table.setCellPadding("Bottom", 4);
    table.setCellPadding("Left", 6);
    table.setCellPadding("Right", 6);
  });

  await syncTableStyleStep(context, `${theme.title}-font`, () => {
    table.font.name = theme.fontName;
    table.font.size = theme.fontSize;
    table.font.color = theme.fontColor;
  });

  await syncTableStyleStep(context, `${theme.title}-borders`, () => {
    applyTableBorder(table, "Top", theme.borderColor, theme.borderType, theme.borderWidth);
    applyTableBorder(table, "Left", theme.borderColor, theme.borderType, theme.borderWidth);
    applyTableBorder(table, "Bottom", theme.borderColor, theme.borderType, theme.borderWidth);
    applyTableBorder(table, "Right", theme.borderColor, theme.borderType, theme.borderWidth);
    applyTableBorder(table, "InsideHorizontal", theme.borderColor, theme.borderType, theme.borderWidth);
    applyTableBorder(table, "InsideVertical", theme.borderColor, theme.borderType, theme.borderWidth);
  });

  await syncTableStyleStep(context, `${theme.title}-header`, () => {
    const headerRow = table.rows.getFirst();
    headerRow.font.bold = true;
    headerRow.font.color = theme.fontColor;
    headerRow.shadingColor = theme.headerFill;
    headerRow.horizontalAlignment = "Centered";
    headerRow.verticalAlignment = "Center";
  });
}

async function syncTableStyleStep(
  context: Word.RequestContext,
  label: string,
  apply: () => void,
): Promise<void> {
  try {
    apply();
    await context.sync();
  } catch (error) {
    console.warn(`[word-table-test] skip ${label}`, error);
  }
}

function applyTableSettingsToTable(table: Word.Table, settings: WordTableFormatSettings): void {
  table.styleBuiltIn = settings.styleBuiltIn;
  table.styleBandedRows = settings.bandedRows;
  table.styleBandedColumns = settings.bandedColumns;
  table.styleFirstColumn = settings.firstColumn;
  table.styleLastColumn = settings.lastColumn;
  table.styleTotalRow = settings.totalRow;
  table.alignment = settings.tableAlignment;
  table.horizontalAlignment = settings.cellAlignment;
  table.headerRowCount = settings.headerRowCount;
  table.shadingColor = settings.bodyFill;
  table.autoFitBehavior("Window");

  table.font.name = DEFAULT_TEMPLATE_FONT_ASCII;
  table.font.nameAscii = DEFAULT_TEMPLATE_FONT_ASCII;
  table.font.nameFarEast = settings.fontName || DEFAULT_TEMPLATE_FONT_EAST_ASIA;
  table.font.size = settings.fontSize;
  table.font.color = settings.fontColor;

  applyTableBorder(table, "Top", settings.borderColor, settings.borderType, settings.borderWidth);
  applyTableBorder(table, "Left", settings.borderColor, settings.borderType, settings.borderWidth);
  applyTableBorder(table, "Bottom", settings.borderColor, settings.borderType, settings.borderWidth);
  applyTableBorder(table, "Right", settings.borderColor, settings.borderType, settings.borderWidth);
  applyTableBorder(table, "InsideHorizontal", settings.borderColor, settings.borderType, settings.borderWidth);
  applyTableBorder(table, "InsideVertical", settings.borderColor, settings.borderType, settings.borderWidth);

  const rows = table.rows;
  const headerRows = Math.min(Math.max(settings.headerRowCount, 0), table.rowCount);

  for (let rowIndex = 0; rowIndex < rows.items.length; rowIndex += 1) {
    const row = rows.items[rowIndex];
    const isHeaderRow = rowIndex < headerRows;

    row.font.name = DEFAULT_TEMPLATE_FONT_ASCII;
    row.font.nameAscii = DEFAULT_TEMPLATE_FONT_ASCII;
    row.font.nameFarEast = settings.fontName || DEFAULT_TEMPLATE_FONT_EAST_ASIA;
    row.font.size = settings.fontSize;
    row.font.color = settings.fontColor;
    row.font.bold = isHeaderRow;
    row.horizontalAlignment = settings.cellAlignment;
    row.verticalAlignment = "Center";
    row.preferredHeight = DEFAULT_TEMPLATE_ROW_HEIGHT_PT;
    row.setHeight(DEFAULT_TEMPLATE_ROW_HEIGHT_PT, "Exactly");
    const rowRangeAny = row.range as any;
    if (rowRangeAny.paragraphFormat) {
      rowRangeAny.paragraphFormat.alignment = "Left";
      rowRangeAny.paragraphFormat.lineSpacing = DEFAULT_TEMPLATE_LINE_SPACING_PT;
      rowRangeAny.paragraphFormat.spaceBefore = 0;
      rowRangeAny.paragraphFormat.spaceAfter = 0;
    }
    row.shadingColor = isHeaderRow ? settings.headerFill : settings.bodyFill;

    const rowValues = normalizeRowValues(row.values);
    for (let col = 0; col < row.cells.items.length; col += 1) {
      const cell = row.cells.items[col];
      const value = rowValues[col] ?? "";
      applyCellFonts(cell, settings.fontName || DEFAULT_TEMPLATE_FONT_EAST_ASIA);
      cell.horizontalAlignment = isPureNumeric(value) ? "Right" : settings.cellAlignment;
    }
  }
}

function applyDefaultTemplateToTable(table: Word.Table): void {
  const settings = DEFAULT_WORD_TABLE_FORMAT_SETTINGS;
  table.styleBuiltIn = Word.BuiltInStyleName.plainTable1;
  table.styleBandedRows = false;
  table.styleBandedColumns = false;
  table.styleFirstColumn = false;
  table.styleLastColumn = false;
  table.styleTotalRow = false;
  table.alignment = "Left";
  table.headerRowCount = 1;
  table.autoFitBehavior("Window");

  table.font.name = DEFAULT_TEMPLATE_FONT_ASCII;
  table.font.nameAscii = DEFAULT_TEMPLATE_FONT_ASCII;
  table.font.nameFarEast = DEFAULT_TEMPLATE_FONT_EAST_ASIA;
  table.font.size = settings.fontSize;
  table.font.color = settings.fontColor;

  // Match python-docx border strategy: top/bottom 1.5pt, inner 1pt, left/right none.
  applyTableBorder(table, "Top", "#000000", Word.BorderType.single, 1.5);
  applyTableBorder(table, "Bottom", "#000000", Word.BorderType.single, 1.5);
  applyTableBorder(table, "InsideHorizontal", "#000000", Word.BorderType.single, 1);
  applyTableBorder(table, "InsideVertical", "#000000", Word.BorderType.single, 1);
  applyTableBorder(table, "Left", "#000000", Word.BorderType.none, 0);
  applyTableBorder(table, "Right", "#000000", Word.BorderType.none, 0);

  for (const row of table.rows.items) {
    row.font.name = DEFAULT_TEMPLATE_FONT_ASCII;
    row.font.nameAscii = DEFAULT_TEMPLATE_FONT_ASCII;
    row.font.nameFarEast = DEFAULT_TEMPLATE_FONT_EAST_ASIA;
    row.font.size = settings.fontSize;
    row.font.color = settings.fontColor;
    row.font.bold = false;
    row.horizontalAlignment = "Left";
    row.verticalAlignment = "Center";
    row.preferredHeight = DEFAULT_TEMPLATE_ROW_HEIGHT_PT;
    row.setHeight(DEFAULT_TEMPLATE_ROW_HEIGHT_PT, "Exactly");
    applyRowBorder(row, "Left", "#000000", Word.BorderType.none, 0);
    applyRowBorder(row, "Right", "#000000", Word.BorderType.none, 0);

    if (row.cellCount > 0) {
      const firstCell = row.cells.items[0];
      applyCellBorder(firstCell, "Left", "#000000", Word.BorderType.none, 0);

      const lastCell = row.cells.items[row.cells.items.length - 1];
      applyCellBorder(lastCell, "Right", "#000000", Word.BorderType.none, 0);

      const rowValues = normalizeRowValues(row.values);
      for (let col = 0; col < row.cells.items.length; col += 1) {
        const cell = row.cells.items[col];
        applyCellFonts(cell, DEFAULT_TEMPLATE_FONT_EAST_ASIA);
        const value = rowValues[col] ?? "";
        cell.horizontalAlignment = isPureNumeric(value) ? "Right" : "Left";
      }
    }

    const rowRangeAny = row.range as any;
    if (rowRangeAny.paragraphFormat) {
      rowRangeAny.paragraphFormat.alignment = "Left";
      rowRangeAny.paragraphFormat.lineSpacing = DEFAULT_TEMPLATE_LINE_SPACING_PT;
      rowRangeAny.paragraphFormat.spaceBefore = 0;
      rowRangeAny.paragraphFormat.spaceAfter = 0;
    }
  }
}

function applyTableBorder(
  table: Word.Table,
  location: "Top" | "Left" | "Bottom" | "Right" | "InsideHorizontal" | "InsideVertical",
  color: string,
  type: Word.BorderType,
  width: number,
): void {
  const border = table.getBorder(location);
  border.color = color;
  border.type = type;
  border.width = width;
}

function applyRowBorder(
  row: Word.TableRow,
  location: "Left" | "Right",
  color: string,
  type: Word.BorderType,
  width: number,
): void {
  const border = row.getBorder(location);
  border.color = color;
  border.type = type;
  border.width = width;
}

function applyCellBorder(
  cell: Word.TableCell,
  location: "Left" | "Right",
  color: string,
  type: Word.BorderType,
  width: number,
): void {
  const border = cell.getBorder(location);
  border.color = color;
  border.type = type;
  border.width = width;
}

function applyCellFonts(cell: Word.TableCell, eastAsiaFont: string): void {
  const body = cell.body;
  body.font.name = DEFAULT_TEMPLATE_FONT_ASCII;
  body.font.nameAscii = DEFAULT_TEMPLATE_FONT_ASCII;
  body.font.nameFarEast = eastAsiaFont;
}

function normalizeRowValues(values: string[][]): string[] {
  if (!Array.isArray(values) || values.length === 0 || !Array.isArray(values[0])) {
    return [];
  }
  return values[0].map((value) => String(value ?? "").trim());
}

function isPureNumeric(value: string): boolean {
  return /^-?\d+(?:\.\d+)?$/.test(value.trim());
}


function normalizeText(value: string | undefined | null): string {
  return value?.trim() ?? "";
}
