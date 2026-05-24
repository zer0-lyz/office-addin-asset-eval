export type OfficeHostKind = "excel" | "word" | "office" | "outlook" | "powerpoint" | "unknown";

export interface OfficeHostInfo {
  host: OfficeHostKind;
  platform: string;
  officeReady: boolean;
  isSupported: boolean;
}

export interface ExcelSelectionInfo {
  address: string;
  text: string;
}

export interface ExcelContextInfo {
  workbookName: string | null;
  workbookLabel: string;
  activeWorksheetName: string | null;
  activeWorksheetLabel: string;
  selection: ExcelSelectionInfo;
}

export interface WordContextInfo {
  hasBody: boolean;
  isEmpty: boolean;
  selectedText: string;
  selectionLabel: string;
}

export interface HostDiagnosticsSnapshot {
  host: OfficeHostInfo;
  excel: ExcelContextInfo | null;
  word: WordContextInfo | null;
  refreshedAt: string;
}

export interface ServiceHealthInfo {
  ok: boolean;
  service: string;
  port: number | string;
  timestamp: string;
}

export interface ProjectFileInfo {
  fileName: string;
  filePath: string;
  size: number;
  modifiedTime: string;
  inferredType: string;
  inferredRole: string;
}

export interface ProjectAnalyzeResult {
  ok: boolean;
  targetDir: string;
  fileCount?: number;
  files?: ProjectFileInfo[];
  error?: string;
  message?: string;
}
