import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { fileURLToPath } from "node:url";

const DEFAULT_PORT = Number(process.env.PORT || 8789);
const DEFAULT_INPUT_DIR =
  "/Users/zer0y/Library/Mobile Documents/iCloud~md~obsidian/Documents/Zer0_y/Z-工作流程/待测试/";
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, "..");
const SUPPORTED_EXTENSIONS = new Set([".xlsx", ".xls", ".csv", ".pdf", ".docx"]);

function sendJson(res, statusCode, payload) {
  const body = JSON.stringify(payload, null, 2);
  res.writeHead(statusCode, {
    "Content-Type": "application/json; charset=utf-8",
    "Content-Length": Buffer.byteLength(body),
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "GET,POST,OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type",
  });
  res.end(body);
}

function sendNotFound(res) {
  sendJson(res, 404, {
    error: "Not Found",
    message: "The requested endpoint does not exist.",
  });
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let raw = "";
    req.on("data", (chunk) => {
      raw += chunk;
      if (raw.length > 1024 * 1024) {
        reject(new Error("Request body too large."));
        req.destroy();
      }
    });
    req.on("end", () => {
      if (!raw.trim()) {
        resolve({});
        return;
      }
      try {
        resolve(JSON.parse(raw));
      } catch (error) {
        reject(new Error("Invalid JSON body."));
      }
    });
    req.on("error", reject);
  });
}

function inferRoleFromName(baseName) {
  const name = baseName.toLowerCase();
  const rules = [
    { role: "template", keywords: ["模板", "template", "明细表", "评估表"] },
    { role: "ledger", keywords: ["序时账", "明细账", "ledger"] },
    { role: "trial-balance", keywords: ["科目余额表", "余额表", "trial balance"] },
    { role: "statement", keywords: ["资产负债表", "利润表", "财务报表", "statement"] },
    { role: "asset-list", keywords: ["固定资产", "资产清单", "资产明细", "卡片"] },
    { role: "source-document", keywords: ["合同", "发票", "权证", "说明", "附件"] },
  ];

  for (const rule of rules) {
    if (rule.keywords.some((keyword) => name.includes(keyword))) {
      return rule.role;
    }
  }

  return "unknown";
}

function inferFileType(extension) {
  switch (extension) {
    case ".xlsx":
    case ".xls":
      return "spreadsheet";
    case ".csv":
      return "csv";
    case ".pdf":
      return "pdf";
    case ".docx":
      return "document";
    default:
      return "unknown";
  }
}

function inferFileDescriptor(filePath) {
  const extension = path.extname(filePath).toLowerCase();
  const fileName = path.basename(filePath);
  const baseName = fileName.slice(0, fileName.length - extension.length);
  return {
    inferredType: inferFileType(extension),
    inferredRole: inferRoleFromName(baseName),
  };
}

function listFilesRecursive(dirPath) {
  const results = [];
  const entries = fs.readdirSync(dirPath, { withFileTypes: true });

  for (const entry of entries) {
    if (entry.name.startsWith(".")) {
      continue;
    }

    const fullPath = path.join(dirPath, entry.name);
    if (entry.isDirectory()) {
      results.push(...listFilesRecursive(fullPath));
      continue;
    }

    const extension = path.extname(entry.name).toLowerCase();
    if (!SUPPORTED_EXTENSIONS.has(extension)) {
      continue;
    }

    const stats = fs.statSync(fullPath);
    const descriptor = inferFileDescriptor(fullPath);
    results.push({
      fileName: entry.name,
      filePath: fullPath,
      size: stats.size,
      modifiedTime: stats.mtime.toISOString(),
      ...descriptor,
    });
  }

  return results;
}

function analyzeProjectDirectory(inputDir) {
  const targetDir = path.resolve(inputDir || DEFAULT_INPUT_DIR);
  if (!fs.existsSync(targetDir)) {
    return {
      ok: false,
      targetDir,
      error: "INPUT_DIR_NOT_FOUND",
      message: "Input directory does not exist.",
    };
  }

  const stats = fs.statSync(targetDir);
  if (!stats.isDirectory()) {
    return {
      ok: false,
      targetDir,
      error: "INPUT_PATH_NOT_DIRECTORY",
      message: "Input path is not a directory.",
    };
  }

  const files = listFilesRecursive(targetDir).sort((a, b) =>
    a.filePath.localeCompare(b.filePath, "zh-Hans-CN")
  );

  return {
    ok: true,
    targetDir,
    fileCount: files.length,
    files,
  };
}

function getAppContext() {
  return {
    appName: "资产评估助手",
    serviceName: "local-service",
    version: "0.1.0",
    port: DEFAULT_PORT,
    defaultInputDir: DEFAULT_INPUT_DIR,
    rootDir: ROOT_DIR,
    platform: process.platform,
    hostname: os.hostname(),
  };
}

const server = http.createServer(async (req, res) => {
  const requestUrl = new URL(req.url, `http://${req.headers.host || "127.0.0.1"}`);

  if (req.method === "OPTIONS") {
    res.writeHead(204, {
      "Access-Control-Allow-Origin": "*",
      "Access-Control-Allow-Methods": "GET,POST,OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type",
    });
    res.end();
    return;
  }

  try {
    if (req.method === "GET" && requestUrl.pathname === "/api/health") {
      sendJson(res, 200, {
        ok: true,
        service: "local-service",
        port: DEFAULT_PORT,
        timestamp: new Date().toISOString(),
      });
      return;
    }

    if (req.method === "GET" && requestUrl.pathname === "/api/app-context") {
      sendJson(res, 200, {
        ok: true,
        data: getAppContext(),
      });
      return;
    }

    if (req.method === "GET" && requestUrl.pathname === "/api/project/default-path") {
      sendJson(res, 200, {
        ok: true,
        data: {
          defaultInputDir: DEFAULT_INPUT_DIR,
        },
      });
      return;
    }

    if (req.method === "POST" && requestUrl.pathname === "/api/project/analyze") {
      const body = await readJsonBody(req);
      const result = analyzeProjectDirectory(body.inputDir || DEFAULT_INPUT_DIR);
      sendJson(res, result.ok ? 200 : 400, result);
      return;
    }

    sendNotFound(res);
  } catch (error) {
    sendJson(res, 500, {
      ok: false,
      error: "INTERNAL_SERVER_ERROR",
      message: error.message,
    });
  }
});

server.listen(DEFAULT_PORT, "127.0.0.1", () => {
  console.log(`local-service listening on http://127.0.0.1:${DEFAULT_PORT}`);
});
