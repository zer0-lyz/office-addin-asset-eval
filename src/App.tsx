import { ChangeEvent, FormEvent, useEffect, useMemo, useState } from "react";
import {
  applyWordTableFormatting,
  getWordContext,
  getWordTableContext,
  insertRandomWordTestTables,
  type WordTableApplyScope,
  type WordTableContextInfo,
  type WordTableFormatSettings,
} from "./office";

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

type OperationState = {
  status: "idle" | "running" | "success" | "error";
  message: string;
};

type LogRecord = {
  id: string;
  at: string;
  tool: string;
  status: "success" | "error" | "running";
  summary: string;
};

const LOCAL_SERVICE_HINT = "请先启动 npm run service，再重试。";

const STYLE_OPTIONS = [
  { value: Word.BuiltInStyleName.tableGrid, label: "Table Grid" },
  { value: Word.BuiltInStyleName.tableGridLight, label: "Table Grid Light" },
  { value: Word.BuiltInStyleName.gridTable4_Accent3, label: "Grid Table 4 Accent 3" },
  { value: Word.BuiltInStyleName.gridTable6Colorful_Accent2, label: "Grid Table 6 Colorful Accent 2" },
  { value: Word.BuiltInStyleName.listTable2_Accent2, label: "List Table 2 Accent 2" },
  { value: Word.BuiltInStyleName.plainTable1, label: "Plain Table 1" },
] as const;

const BORDER_OPTIONS = [
  { value: Word.BorderType.single, label: "Single" },
  { value: Word.BorderType.double, label: "Double" },
  { value: Word.BorderType.dotted, label: "Dotted" },
  { value: Word.BorderType.dashed, label: "Dashed" },
  { value: Word.BorderType.dotDashed, label: "Dot Dashed" },
  { value: Word.BorderType.triple, label: "Triple" },
] as const;

const ALIGNMENT_OPTIONS = [
  { value: Word.Alignment.left, label: "Left" },
  { value: Word.Alignment.centered, label: "Centered" },
  { value: Word.Alignment.right, label: "Right" },
] as const;

const CELL_ALIGNMENT_OPTIONS = [
  { value: Word.Alignment.left, label: "Left" },
  { value: Word.Alignment.centered, label: "Centered" },
  { value: Word.Alignment.right, label: "Right" },
  { value: Word.Alignment.justified, label: "Justified" },
] as const;

const DEFAULT_SETTINGS: WordTableFormatSettings = {
  styleBuiltIn: Word.BuiltInStyleName.tableGrid,
  fontName: "Microsoft YaHei",
  fontSize: 10.5,
  fontColor: "#1F2937",
  headerFill: "#DDEBFA",
  bodyFill: "#FAFCFF",
  borderColor: "#4F86C6",
  borderType: Word.BorderType.single,
  borderWidth: 1,
  tableAlignment: Word.Alignment.centered,
  cellAlignment: Word.Alignment.left,
  headerRowCount: 1,
  bandedRows: true,
  bandedColumns: false,
  firstColumn: false,
  lastColumn: false,
  totalRow: false,
};

const defaultHostState: OfficeHostState = {
  isReady: false,
  host: "未连接",
  platform: "未识别",
};

const defaultServiceState: ServiceState = {
  ok: false,
  loading: true,
  message: "检测本地服务",
  detail: "正在连接 /api/health",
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

  return raw.trim() || "执行失败";
}

function createDefaultFormatState(): WordTableFormatSettings {
  return { ...DEFAULT_SETTINGS };
}

function toOptionValue<T extends string>(event: ChangeEvent<HTMLSelectElement | HTMLInputElement>): T {
  return event.target.value as T;
}

export default function App() {
  const [officeState, setOfficeState] = useState<OfficeHostState>(defaultHostState);
  const [serviceState, setServiceState] = useState<ServiceState>(defaultServiceState);
  const [tableContext, setTableContext] = useState<WordTableContextInfo>({
    hasTableSelection: false,
    selectedTableIndex: null,
    tableCount: 0,
  });
  const [operationState, setOperationState] = useState<OperationState>({
    status: "idle",
    message: "等待操作",
  });
  const [formatSettings, setFormatSettings] = useState<WordTableFormatSettings>(createDefaultFormatState);
  const [scope, setScope] = useState<WordTableApplyScope>("single-table");
  const [logs, setLogs] = useState<LogRecord[]>([]);
  const [debugBusy, setDebugBusy] = useState(false);
  const [applying, setApplying] = useState(false);

  const statusText = useMemo(() => {
    if (serviceState.loading) {
      return "正在检测本地服务...";
    }
    return serviceState.message;
  }, [serviceState]);

  useEffect(() => {
    if (typeof Office === "undefined" || typeof Office.onReady !== "function") {
      return;
    }

    Office.onReady((info) => {
      setOfficeState({
        isReady: true,
        host: info.host ? String(info.host) : "未知宿主",
        platform: info.platform ? String(info.platform) : "未知平台",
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
          detail: response.ok ? `服务：${payload.service ?? "unknown"}，端口：${payload.port ?? "-"}` : `HTTP ${response.status}`,
        });
      } catch (error) {
        if (cancelled) return;
        setServiceState({
          ok: false,
          loading: false,
          message: "本地服务未连接",
          detail: normalizeErrorMessage(error),
        });
      }
    }

    void checkService();
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    let cancelled = false;

    async function refreshTableContext() {
      try {
        const info = await getWordTableContext();
        if (cancelled || !info) return;
        setTableContext(info);
      } catch {
        if (!cancelled) {
          setTableContext({
            hasTableSelection: false,
            selectedTableIndex: null,
            tableCount: 0,
          });
        }
      }
    }

    void refreshTableContext();
    return () => {
      cancelled = true;
    };
  }, [officeState.isReady]);

  const appendLog = (record: LogRecord) => {
    setLogs((current) => [record, ...current].slice(0, 50));
  };

  const reloadContext = async () => {
    try {
      const [wordContext, tableInfo] = await Promise.all([getWordContext(), getWordTableContext()]);
      if (wordContext) {
        setOfficeState((current) => ({
          ...current,
          isReady: true,
        }));
      }
      if (tableInfo) {
        setTableContext(tableInfo);
      }
      setOperationState({
        status: "success",
        message: tableInfo?.hasTableSelection
          ? `当前位于表格内，文档共有 ${tableInfo.tableCount} 个表格。`
          : `当前文档共有 ${tableInfo?.tableCount ?? 0} 个表格，光标不在表格内。`,
      });
    } catch (error) {
      const reason = normalizeErrorMessage(error);
      setOperationState({ status: "error", message: reason });
      appendLog({
        id: `log-${Date.now()}-reload-error`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "table.context.reload",
        status: "error",
        summary: reason,
      });
    }
  };

  const handleSettingChange = <K extends keyof WordTableFormatSettings>(
    key: K,
    value: WordTableFormatSettings[K],
  ) => {
    setFormatSettings((current) => ({
      ...current,
      [key]: value,
    }));
  };

  const handleApply = async () => {
    if (applying) {
      return;
    }

    setApplying(true);
    setOperationState({ status: "running", message: "正在应用表格格式..." });
    appendLog({
      id: `log-${Date.now()}-apply-running`,
      at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
      tool: "word.table-format.apply",
      status: "running",
      summary: scope === "single-table" ? "正在应用到当前表格" : "正在应用到全文所有表格",
    });

    try {
      const result = await applyWordTableFormatting(scope, formatSettings);
      setOperationState({
        status: result.appliedCount > 0 ? "success" : "error",
        message: result.message,
      });
      appendLog({
        id: `log-${Date.now()}-apply-result`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "word.table-format.apply",
        status: result.appliedCount > 0 ? "success" : "error",
        summary: `${result.message}（${result.appliedCount} 个表）`,
      });
      await reloadContext();
    } catch (error) {
      const reason = normalizeErrorMessage(error);
      setOperationState({ status: "error", message: reason });
      appendLog({
        id: `log-${Date.now()}-apply-error`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "word.table-format.apply",
        status: "error",
        summary: reason,
      });
    } finally {
      setApplying(false);
    }
  };

  const handleInsertDebugTables = async () => {
    if (debugBusy) {
      return;
    }

    setDebugBusy(true);

    try {
      const wrote = await insertRandomWordTestTables();
      if (!wrote) {
        throw new Error("当前不是 Word 宿主，无法插入测试表格。");
      }
      appendLog({
        id: `log-${Date.now()}-debug-table`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "word.table-test.insert",
        status: "success",
        summary: "已插入 3 个随机测试表格",
      });
      setOperationState({ status: "success", message: "已插入 3 个随机测试表格。" });
      await reloadContext();
    } catch (error) {
      const reason = normalizeErrorMessage(error);
      setOperationState({ status: "error", message: reason });
      appendLog({
        id: `log-${Date.now()}-debug-table-error`,
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        tool: "word.table-test.insert",
        status: "error",
        summary: reason,
      });
    } finally {
      setDebugBusy(false);
    }
  };

  const applyButtonLabel = applying ? "应用中..." : "应用";

  return (
    <main className="table-tool-root">
      <header className="table-tool-header">
        <div>
          <p className="table-tool-eyebrow">Word 表格统一格式</p>
          <h1>表格设置</h1>
          <p className="table-tool-subtitle">
            先调整格式参数，再选择“单表应用”或“全文应用”。
          </p>
        </div>
        <div className="table-tool-meta">
          <span className={`status-chip status-${serviceState.loading ? "running" : serviceState.ok ? "success" : "error"}`}>
            {statusText}
          </span>
          <span className="meta-line">宿主：{officeState.host}</span>
          <span className="meta-line">平台：{officeState.platform}</span>
        </div>
      </header>

      <section className="table-tool-layout" aria-label="表格设置主体">
        <article className="settings-panel">
          <form
            className="settings-form"
            onSubmit={(event: FormEvent<HTMLFormElement>) => {
              event.preventDefault();
              void handleApply();
            }}
          >
            <div className="section-block">
              <div className="section-head">
                <h2>应用范围</h2>
                <p>当前文档共有 {tableContext.tableCount} 个表格。</p>
              </div>
              <div className="scope-toggle" role="radiogroup" aria-label="应用范围">
                <label className={`scope-pill ${scope === "single-table" ? "selected" : ""}`}>
                  <input
                    type="radio"
                    name="scope"
                    checked={scope === "single-table"}
                    onChange={() => setScope("single-table")}
                  />
                  单表应用
                </label>
                <label className={`scope-pill ${scope === "all-tables" ? "selected" : ""}`}>
                  <input
                    type="radio"
                    name="scope"
                    checked={scope === "all-tables"}
                    onChange={() => setScope("all-tables")}
                  />
                  全文应用
                </label>
              </div>
              <p className="hint-text">
                {tableContext.hasTableSelection
                  ? "当前光标位于表格中，可直接应用到当前表格。"
                  : "当前光标不在表格内，单表应用时请先把光标放进目标表格。"}
              </p>
            </div>

            <div className="section-block">
              <div className="section-head">
                <h2>样式</h2>
              </div>
              <div className="field-grid">
                <label className="field">
                  <span>表格样式</span>
                  <select
                    value={formatSettings.styleBuiltIn}
                    onChange={(event) => handleSettingChange("styleBuiltIn", toOptionValue<Word.BuiltInStyleName>(event))}
                  >
                    {STYLE_OPTIONS.map((option) => (
                      <option key={option.value} value={option.value}>
                        {option.label}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="field">
                  <span>表格位置</span>
                  <select
                    value={formatSettings.tableAlignment}
                    onChange={(event) => handleSettingChange("tableAlignment", toOptionValue<Word.Alignment>(event))}
                  >
                    {ALIGNMENT_OPTIONS.map((option) => (
                      <option key={option.value} value={option.value}>
                        {option.label}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="field">
                  <span>单元格对齐</span>
                  <select
                    value={formatSettings.cellAlignment}
                    onChange={(event) => handleSettingChange("cellAlignment", toOptionValue<Word.Alignment>(event))}
                  >
                    {CELL_ALIGNMENT_OPTIONS.map((option) => (
                      <option key={option.value} value={option.value}>
                        {option.label}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="field">
                  <span>表头行数</span>
                  <input
                    type="number"
                    min={0}
                    max={5}
                    step={1}
                    value={formatSettings.headerRowCount}
                    onChange={(event) => handleSettingChange("headerRowCount", Number(event.target.value) || 0)}
                  />
                </label>
              </div>
            </div>

            <div className="section-block">
              <div className="section-head">
                <h2>字体与颜色</h2>
              </div>
              <div className="field-grid">
                <label className="field">
                  <span>字体</span>
                  <input
                    type="text"
                    value={formatSettings.fontName}
                    onChange={(event) => handleSettingChange("fontName", event.target.value)}
                  />
                </label>
                <label className="field">
                  <span>字号</span>
                  <input
                    type="number"
                    min={8}
                    max={24}
                    step={0.5}
                    value={formatSettings.fontSize}
                    onChange={(event) => handleSettingChange("fontSize", Number(event.target.value) || 10)}
                  />
                </label>
                <label className="field">
                  <span>字体颜色</span>
                  <input
                    type="color"
                    value={formatSettings.fontColor}
                    onChange={(event) => handleSettingChange("fontColor", event.target.value)}
                  />
                </label>
                <label className="field">
                  <span>表头填充</span>
                  <input
                    type="color"
                    value={formatSettings.headerFill}
                    onChange={(event) => handleSettingChange("headerFill", event.target.value)}
                  />
                </label>
                <label className="field">
                  <span>正文填充</span>
                  <input
                    type="color"
                    value={formatSettings.bodyFill}
                    onChange={(event) => handleSettingChange("bodyFill", event.target.value)}
                  />
                </label>
              </div>
            </div>

            <div className="section-block">
              <div className="section-head">
                <h2>边框</h2>
              </div>
              <div className="field-grid">
                <label className="field">
                  <span>边框样式</span>
                  <select
                    value={formatSettings.borderType}
                    onChange={(event) => handleSettingChange("borderType", toOptionValue<Word.BorderType>(event))}
                  >
                    {BORDER_OPTIONS.map((option) => (
                      <option key={option.value} value={option.value}>
                        {option.label}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="field">
                  <span>边框颜色</span>
                  <input
                    type="color"
                    value={formatSettings.borderColor}
                    onChange={(event) => handleSettingChange("borderColor", event.target.value)}
                  />
                </label>
                <label className="field">
                  <span>边框宽度</span>
                  <input
                    type="number"
                    min={0.25}
                    max={6}
                    step={0.25}
                    value={formatSettings.borderWidth}
                    onChange={(event) => handleSettingChange("borderWidth", Number(event.target.value) || 1)}
                  />
                </label>
              </div>
            </div>

            <div className="section-block">
              <div className="section-head">
                <h2>布局开关</h2>
              </div>
              <div className="switch-grid">
                {[
                  ["bandedRows", "隔行底纹"],
                  ["bandedColumns", "隔列底纹"],
                  ["firstColumn", "首列强调"],
                  ["lastColumn", "末列强调"],
                  ["totalRow", "汇总行"],
                ].map(([key, label]) => (
                  <label key={key} className="switch-item">
                    <input
                      type="checkbox"
                      checked={formatSettings[key as keyof WordTableFormatSettings] as boolean}
                      onChange={(event) =>
                        handleSettingChange(key as keyof WordTableFormatSettings, event.target.checked as never)
                      }
                    />
                    <span>{label}</span>
                  </label>
                ))}
              </div>
            </div>

            <div className="action-row">
              <button type="button" className="secondary-btn" onClick={() => void reloadContext()}>
                刷新状态
              </button>
              <button type="submit" className="primary-btn" disabled={applying || !officeState.isReady}>
                {applyButtonLabel}
              </button>
            </div>
          </form>
        </article>

        <aside className="side-panel">
          <section className="status-card">
            <h2>当前状态</h2>
            <p>{operationState.message}</p>
            <p className="muted">
              宿主：{officeState.host} / {officeState.platform}
            </p>
            <p className="muted">服务：{serviceState.detail}</p>
          </section>

          <section className="status-card">
            <h2>表格信息</h2>
            <p>文档表格数：{tableContext.tableCount}</p>
            <p>当前是否在表格内：{tableContext.hasTableSelection ? "是" : "否"}</p>
          </section>

          <details className="debug-card">
            <summary>调试</summary>
            <div className="debug-body">
              <button
                type="button"
                className="debug-btn"
                onClick={() => void handleInsertDebugTables()}
                disabled={debugBusy}
              >
                {debugBusy ? "插入中..." : "插入3个测试表格"}
              </button>
              <p className="muted">这是临时测试入口，后续可删除。</p>
            </div>
          </details>

          <section className="log-card">
            <h2>操作日志</h2>
            <div className="log-list">
              {logs.length === 0 ? <p className="log-empty">暂时没有记录。</p> : null}
              {logs.map((log) => (
                <article key={log.id} className={`log-item log-${log.status}`}>
                  <div className="log-head">
                    <span>{log.tool}</span>
                    <span>{log.at}</span>
                  </div>
                  <p>{log.summary}</p>
                </article>
              ))}
            </div>
          </section>
        </aside>
      </section>
    </main>
  );
}
