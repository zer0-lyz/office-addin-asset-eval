(function () {
  "use strict";

  var LOCAL_SERVICE_HINT = "请先启动本地服务（npm run service），再重试。";
  var API_BASE = "https://localhost:3000";

  function normalizeErrorMessage(input) {
    var raw = input && input.message ? input.message : String(input || "");
    var lower = raw.toLowerCase();
    if (
      lower.indexOf("failed to fetch") >= 0 ||
      lower.indexOf("networkerror") >= 0 ||
      lower.indexOf("load failed") >= 0 ||
      lower.indexOf("string did not match the expected pattern") >= 0
    ) {
      return LOCAL_SERVICE_HINT;
    }
    return raw.trim() || "未知错误";
  }

  function emitFeedback(command, status, detail) {
    try {
      var payload = {
        id: Date.now() + "-" + Math.random().toString(36).slice(2, 8),
        at: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
        command: command,
        status: status,
        detail: detail || ""
      };
      window.localStorage.setItem("asset-eval-ribbon-feedback", JSON.stringify(payload));
    } catch (_e) {
      // Ignore storage issues.
    }
  }

  function writeSelectedText(text) {
    return new Promise(function (resolve, reject) {
      Office.context.document.setSelectedDataAsync(text, function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve();
          return;
        }
        reject(new Error((result.error && result.error.message) || "写入失败"));
      });
    });
  }

  function requestJson(path, init) {
    return fetch(API_BASE + path, init).then(function (response) {
      return response
        .json()
        .catch(function () {
          return null;
        })
        .then(function (payload) {
          return { response: response, payload: payload };
        });
    });
  }

  function runQuickCommand(command) {
    if (command === "health") {
      return requestJson("/api/health").then(function (result) {
        var text = result.response.ok
          ? "健康检查通过: " +
            ((result.payload && result.payload.service) || "local-service") +
            " / " +
            ((result.payload && result.payload.port) || "-") +
            " / " +
            ((result.payload && result.payload.timestamp) || "")
          : "健康检查失败: HTTP " + result.response.status;
        return writeSelectedText(text).then(function () {
          return text;
        });
      });
    }

    if (command === "scan" || command === "scan-preview") {
      return requestJson("/api/project/default-path")
        .then(function (pathResult) {
          var inputDir = pathResult.payload && pathResult.payload.data && pathResult.payload.data.defaultInputDir;
          return requestJson("/api/project/analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ inputDir: inputDir })
          });
        })
        .then(function (result) {
          if (command === "scan") {
            var scanText = result.response.ok
              ? "资料扫描: " + (((result.payload && result.payload.fileCount) || 0) + " 个文件")
              : "资料扫描失败: " + (((result.payload && result.payload.error) || "HTTP " + result.response.status));
            return writeSelectedText(scanText).then(function () {
              return scanText;
            });
          }

          var files = (result.payload && result.payload.files) || [];
          var sample = Array.isArray(files)
            ? files
                .slice(0, 3)
                .map(function (f) {
                  return (f && f.name) || "unknown";
                })
                .join(", ")
            : "";
          var summaryText = result.response.ok
            ? "执行摘要: " + (((result.payload && result.payload.fileCount) || 0) + " 个 | " + (sample || "无样例"))
            : "执行摘要失败: " + (((result.payload && result.payload.error) || "HTTP " + result.response.status));
          return writeSelectedText(summaryText).then(function () {
            return summaryText;
          });
        });
    }

    if (command === "stamp") {
      var stampText = "写入结果: " + new Date().toLocaleString();
      return writeSelectedText(stampText).then(function () {
        return stampText;
      });
    }

    if (command === "stamp-iso") {
      var isoText = "写入结果(ISO): " + new Date().toISOString();
      return writeSelectedText(isoText).then(function () {
        return isoText;
      });
    }

    var fallback = "命令已触发: " + command;
    return writeSelectedText(fallback).then(function () {
      return fallback;
    });
  }

  function runRibbonCommand(command, event) {
    runQuickCommand(command)
      .then(function (result) {
        emitFeedback(command, "ok", result);
      })
      .catch(function (error) {
        var reason = normalizeErrorMessage(error);
        writeSelectedText("命令执行失败：" + reason)
          .catch(function () {
            // Ignore nested write failure.
          })
          .finally(function () {
            emitFeedback(command, "error", reason);
          });
      })
      .finally(function () {
        event.completed();
      });
  }

  function runHealthCheckFromRibbon(event) {
    runRibbonCommand("health", event);
  }
  function runHealthCheckVerboseFromRibbon(event) {
    runRibbonCommand("health-verbose", event);
  }
  function scanProjectFromRibbon(event) {
    runRibbonCommand("scan", event);
  }
  function scanProjectPreviewFromRibbon(event) {
    runRibbonCommand("scan-preview", event);
  }
  function writeExcelStampFromRibbon(event) {
    runRibbonCommand("stamp", event);
  }
  function writeExcelIsoStampFromRibbon(event) {
    runRibbonCommand("stamp-iso", event);
  }
  function insertWordStampFromRibbon(event) {
    runRibbonCommand("word-stamp", event);
  }

  Office.onReady(function () {
    Office.actions.associate("runHealthCheckFromRibbon", runHealthCheckFromRibbon);
    Office.actions.associate("runHealthCheckVerboseFromRibbon", runHealthCheckVerboseFromRibbon);
    Office.actions.associate("scanProjectFromRibbon", scanProjectFromRibbon);
    Office.actions.associate("scanProjectPreviewFromRibbon", scanProjectPreviewFromRibbon);
    Office.actions.associate("writeExcelStampFromRibbon", writeExcelStampFromRibbon);
    Office.actions.associate("writeExcelIsoStampFromRibbon", writeExcelIsoStampFromRibbon);
    Office.actions.associate("insertWordStampFromRibbon", insertWordStampFromRibbon);
  });
})();
