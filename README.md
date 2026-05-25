# 资产评估助手 Office 插件

## 启动

当前唯一有效仓库目录：
`/Users/lin/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/office-addin-asset-eval`

1. 安装依赖：
   ```bash
   npm install
   ```
2. 启动本地 HTTPS 开发服务器：
   ```bash
   npm run dev
   ```
3. 在 Word 或 Excel 中侧载 [manifest.xml](/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/manifest.xml)。
4. 在功能区找到“资产评估助手”独立标签页，使用以下入口：
   - `打开助手`：打开右侧任务窗格（后续接 AI agent）。
   - `健康检查`：调用本地 `/api/health` 并把结果写入当前单元格。
   - `资料扫描`：调用 `/api/project/analyze` 并把扫描摘要写入当前单元格。
   - `写入时间戳`：在当前单元格写入测试时间戳。

默认任务窗格地址为 `https://localhost:3000/index.html`。

## 安全推送（防漏推）

每次提交后推荐执行：

```bash
npm run push:main:safe
```

该命令会强制校验：
- 当前目录必须是唯一仓库目录；
- 当前分支必须是 `main`；
- 工作区必须干净；
- 推送后远端 `origin/main` 的 HEAD 必须与本地一致。

## 稳定模式（推荐）

为减少“加载项错误 / 按钮无反馈 / 端口没启动”反复问题，推荐使用稳定模式：

```bash
npm run dev:stable
```

常用命令：

```bash
npm run dev:stable:status
npm run dev:stable:stop
npm run dev:stable:restart
```

说明：
- `dev:stable` 会自动拉起并检查 `https://localhost:3000` 与 `http://127.0.0.1:8789`。
- 若端口已有可用进程会直接复用，不重复启动。
- 运行日志输出到 `.dev-runtime/dev.log` 与 `.dev-runtime/service.log`。
- Excel 侧载优先使用 [manifest.local.xml](/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/manifest.local.xml)。

## 侧载与校验

- 校验 manifest：
  ```bash
  npm run validate:manifest
  ```
- 本地开发可优先使用 [manifest.local.xml](/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/manifest.local.xml)。
- 若 Office 尚未信任本地证书，先安装开发证书：
  ```bash
  npm run cert:install
  ```
  然后重启 `npm run dev`，再打开 Excel/Word 侧载测试。

## 构建

```bash
npm run build
npm run preview
```

## Office 基础能力

- `src/office/index.ts` 导出 Office 基础能力封装，可直接供 React App 调用。
- `getHostDiagnosticsSnapshot()` 返回当前宿主、刷新时间，以及 Excel/Word 的上下文快照。
- Excel 能力：
  - `getExcelContext()` 读取工作簿名、活动工作表名、当前选区地址与文本。
  - 当工作簿名或工作表名暂不可用时，会返回友好占位文案。
- Word 能力：
  - `getWordContext()` 读取正文是否为空、是否存在正文内容、当前选中文本。
  - `insertConnectionTestText()` 会在当前选择位置写入“资产评估助手已连接”。
- UI 组件：
  - [src/components/HostDiagnostics.tsx](/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/src/components/HostDiagnostics.tsx) 提供宿主诊断面板、刷新按钮和 Word 插入测试按钮。
  - [src/components/FeatureGrid.tsx](/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/src/components/FeatureGrid.tsx) 提供功能菜单骨架。

## Ribbon 命令入口

- [src/commands.ts](/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发/src/commands.ts) 负责 `ExecuteFunction` 命令绑定，运行于 `Taskpane.Url` 同一页面上下文：
  - `runHealthCheckFromRibbon`
  - `scanProjectFromRibbon`
  - `writeExcelStampFromRibbon`
  - `insertWordStampFromRibbon`
