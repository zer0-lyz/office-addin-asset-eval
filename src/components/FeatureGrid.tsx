import { useCallback, useMemo, useState } from "react";
import type { CSSProperties } from "react";
import {
  getExcelContext,
  insertWordTestStamp,
  writeExcelSelectionNote,
  type ProjectAnalyzeResult,
  type ServiceHealthInfo,
} from "../office";

const FEATURES = [
  { key: "service-health", title: "本地服务健康检查", description: "读取 /api/health，确认本地 API 还能响应。" },
  { key: "project-analyze", title: "资料目录扫描", description: "扫描默认测试目录，列出可识别文件。" },
  { key: "excel-selection", title: "Excel 选区回显", description: "把当前选区内容写入结果区，验证读写链路。" },
  { key: "word-insert", title: "Word 插入测试", description: "在 Word 当前选区插入一段测试标记。" },
];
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
  return raw.trim() ? raw : "执行测试失败";
}

const gridStyle: CSSProperties = {
  display: "grid",
  gap: 12,
  gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))",
};

const cardStyle: CSSProperties = {
  border: "1px solid #d9e2f2",
  borderRadius: 8,
  padding: 14,
  minHeight: 122,
  background: "#ffffff",
};

const titleStyle: CSSProperties = {
  margin: 0,
  fontSize: 15,
  fontWeight: 600,
  color: "#162033",
};

const bodyStyle: CSSProperties = {
  margin: "8px 0 0",
  fontSize: 13,
  lineHeight: 1.5,
  color: "#51607a",
};

const buttonStyle: CSSProperties = {
  marginTop: 12,
  border: "1px solid #c6d3eb",
  borderRadius: 8,
  padding: "8px 12px",
  background: "#f7faff",
  color: "#1d4f91",
  cursor: "pointer",
  fontSize: 13,
  fontWeight: 600,
};

type FeatureResult = {
  label: string;
  value: string;
};

export function FeatureGrid() {
  const [runningKey, setRunningKey] = useState<string | null>(null);
  const [results, setResults] = useState<Record<string, FeatureResult>>({});
  const [error, setError] = useState<string | null>(null);

  const updateResult = useCallback((key: string, label: string, value: string) => {
    setResults((current) => ({
      ...current,
      [key]: { label, value },
    }));
  }, []);

  const healthSummary = useMemo(() => results["service-health"]?.value ?? "未测试", [results]);

  const runFeature = useCallback(
    async (key: string) => {
      setRunningKey(key);
      setError(null);
      const apiBase =
        typeof window !== "undefined" && /^https?:\/\//.test(window.location.origin)
          ? window.location.origin
          : "https://localhost:3000";
      const apiUrl = (path: string) => `${apiBase}${path}`;

      try {
        if (key === "service-health") {
          const response = await fetch(apiUrl("/api/health"));
          const payload = (await response.json()) as ServiceHealthInfo;
          updateResult(
            key,
            "本地服务健康检查",
            response.ok
              ? `${payload.service} · 端口 ${payload.port} · ${payload.timestamp}`
              : `HTTP ${response.status}`,
          );
          return;
        }

        if (key === "project-analyze") {
          const defaultPathResponse = await fetch(apiUrl("/api/project/default-path"));
          const defaultPathPayload = (await defaultPathResponse.json()) as {
            ok: boolean;
            data?: { defaultInputDir?: string };
          };
          const inputDir = defaultPathPayload.data?.defaultInputDir;
          const analyzeResponse = await fetch(apiUrl("/api/project/analyze"), {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
            },
            body: JSON.stringify({ inputDir }),
          });
          const analyzePayload = (await analyzeResponse.json()) as ProjectAnalyzeResult;
          updateResult(
            key,
            "资料目录扫描",
            analyzeResponse.ok
              ? `${analyzePayload.fileCount ?? 0} 个文件 · ${analyzePayload.targetDir}`
              : `${analyzePayload.error ?? "SCAN_FAILED"} · ${analyzePayload.message ?? "扫描失败"}`,
          );
          return;
        }

        if (key === "excel-selection") {
          const context = await getExcelContext();
          if (!context) {
            throw new Error("当前不是 Excel 宿主。");
          }

          const selection = `${context.selection.address} | ${context.selection.text}`;
          const wrote = await writeExcelSelectionNote(`资产评估助手测试：${context.selection.text}`);
          updateResult(
            key,
            "Excel 选区回显",
            `${selection}${wrote ? " · 已回写到当前单元格" : " · 未写入"}`,
          );
          return;
        }

        if (key === "word-insert") {
          const stamp = `资产评估助手测试：${new Date().toLocaleString()}`;
          const wrote = await insertWordTestStamp(stamp);
          if (!wrote) {
            throw new Error("当前不是 Word 宿主，无法插入。");
          }
          updateResult(key, "Word 插入测试", `已插入：${stamp}`);
          return;
        }

        throw new Error("未知测试项");
      } catch (runError) {
        setError(normalizeErrorMessage(runError));
      } finally {
        setRunningKey(null);
      }
    },
    [updateResult],
  );

  return (
    <section aria-label="功能菜单">
      <div style={gridStyle}>
        {FEATURES.map((feature) => (
          <article key={feature.key} style={cardStyle}>
            <h3 style={titleStyle}>{feature.title}</h3>
            <p style={bodyStyle}>{feature.description}</p>
            <button
              type="button"
              style={buttonStyle}
              onClick={() => void runFeature(feature.key)}
              disabled={runningKey === feature.key}
            >
              {runningKey === feature.key ? "执行中..." : "运行测试"}
            </button>
            {results[feature.key] ? (
              <p style={{ margin: "10px 0 0", fontSize: 12, lineHeight: 1.5, color: "#2c4b7a" }}>
                <strong>{results[feature.key].label}：</strong>
                {results[feature.key].value}
              </p>
            ) : null}
          </article>
        ))}
      </div>
      <p style={{ margin: "12px 0 0", fontSize: 12, color: "#627089" }}>健康检查摘要：{healthSummary}</p>
      {error ? (
        <p role="alert" style={{ margin: "8px 0 0", color: "#b42318", fontSize: 13 }}>
          {error}
        </p>
      ) : null}
    </section>
  );
}

export default FeatureGrid;
