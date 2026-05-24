import { useCallback, useEffect, useMemo, useState } from "react";
import { getHostDiagnosticsSnapshot, getHostDisplayName, insertConnectionTestText } from "../office";
import type { HostDiagnosticsSnapshot } from "../types/office";

const panelStyle = {
  border: "1px solid #d9e2f2",
  borderRadius: 8,
  background: "#ffffff",
  padding: 16,
};

const actionsStyle = {
  display: "flex",
  gap: 8,
  flexWrap: "wrap" as const,
  marginTop: 12,
};

const buttonStyle = {
  border: "1px solid #c6d3eb",
  borderRadius: 8,
  padding: "8px 12px",
  background: "#f7faff",
  color: "#1d4f91",
  cursor: "pointer",
  fontSize: 13,
  fontWeight: 600,
};

const mutedTextStyle = {
  color: "#627089",
  fontSize: 13,
};

function buildFallbackSnapshot(): HostDiagnosticsSnapshot {
  return {
    host: {
      host: "unknown",
      platform: "web",
      officeReady: false,
      isSupported: false,
    },
    excel: null,
    word: null,
    refreshedAt: new Date().toISOString(),
  };
}

export function HostDiagnostics() {
  const [snapshot, setSnapshot] = useState<HostDiagnosticsSnapshot>(buildFallbackSnapshot);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [inserting, setInserting] = useState(false);

  const refresh = useCallback(async () => {
    setLoading(true);
    setError(null);

    try {
      const nextSnapshot = await getHostDiagnosticsSnapshot();
      setSnapshot(nextSnapshot);
    } catch (refreshError) {
      const message = refreshError instanceof Error ? refreshError.message : "读取宿主信息失败";
      setSnapshot(buildFallbackSnapshot());
      setError(message);
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void refresh();
  }, [refresh]);

  const hostLabel = useMemo(() => getHostDisplayName(snapshot.host.host), [snapshot.host.host]);
  const canInsertWordText = snapshot.host.host === "word" && snapshot.host.officeReady;

  const handleInsert = useCallback(async () => {
    setInserting(true);
    setError(null);

    try {
      const inserted = await insertConnectionTestText();
      if (!inserted) {
        setError("当前环境不支持 Word 插入测试。");
        return;
      }

      await refresh();
    } catch (insertError) {
      setError(insertError instanceof Error ? insertError.message : "写入测试文本失败");
    } finally {
      setInserting(false);
    }
  }, [refresh]);

  return (
    <section style={panelStyle} aria-label="宿主诊断">
      <h2 style={{ margin: 0, fontSize: 18, color: "#162033" }}>宿主诊断</h2>
      <p style={{ margin: "8px 0 0", ...mutedTextStyle }}>
        当前宿主：{hostLabel} / 平台：{snapshot.host.platform} / 状态：
        {snapshot.host.officeReady ? "已连接" : "未连接"}
      </p>

      <div style={{ marginTop: 14, display: "grid", gap: 12 }}>
        <div>
          <strong>Excel 上下文</strong>
          {snapshot.excel ? (
            <ul style={{ margin: "8px 0 0", paddingLeft: 18, ...mutedTextStyle }}>
              <li>工作簿：{snapshot.excel.workbookLabel}</li>
              <li>工作表：{snapshot.excel.activeWorksheetLabel}</li>
              <li>选区地址：{snapshot.excel.selection.address}</li>
              <li>选区文本：{snapshot.excel.selection.text}</li>
            </ul>
          ) : (
            <p style={{ margin: "8px 0 0", ...mutedTextStyle }}>当前不是 Excel 宿主，或暂未获取到工作簿上下文。</p>
          )}
        </div>

        <div>
          <strong>Word 上下文</strong>
          {snapshot.word ? (
            <ul style={{ margin: "8px 0 0", paddingLeft: 18, ...mutedTextStyle }}>
              <li>文档状态：{snapshot.word.isEmpty ? "空文档" : "存在正文内容"}</li>
              <li>正文可用：{snapshot.word.hasBody ? "是" : "否"}</li>
              <li>当前选择：{snapshot.word.selectionLabel}</li>
            </ul>
          ) : (
            <p style={{ margin: "8px 0 0", ...mutedTextStyle }}>当前不是 Word 宿主，或暂未获取到文档上下文。</p>
          )}
        </div>
      </div>

      <div style={actionsStyle}>
        <button type="button" style={buttonStyle} onClick={() => void refresh()} disabled={loading}>
          {loading ? "刷新中..." : "刷新"}
        </button>
        <button
          type="button"
          style={{
            ...buttonStyle,
            opacity: canInsertWordText ? 1 : 0.6,
            cursor: canInsertWordText ? "pointer" : "not-allowed",
          }}
          onClick={() => void handleInsert()}
          disabled={!canInsertWordText || inserting}
        >
          {inserting ? "写入中..." : "Word 插入测试"}
        </button>
      </div>

      <p style={{ margin: "12px 0 0", ...mutedTextStyle }}>
        最近刷新：{new Date(snapshot.refreshedAt).toLocaleString()}
      </p>

      {error ? (
        <p role="alert" style={{ margin: "8px 0 0", color: "#b42318", fontSize: 13 }}>
          {error}
        </p>
      ) : null}
    </section>
  );
}

export default HostDiagnostics;
