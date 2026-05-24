# 子任务启动提示词归档

## WS1：Office 插件框架

你负责 WS1：Office 插件框架。工作目录是 `/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发`。当前目录基本为空。项目目标：开发一个本地侧载的 Word/Excel 双端 Office 插件“资产评估助手”，本窗口是总控，其他 GPT-5.4 子任务并行执行。

写入范围：

- `package.json`
- `tsconfig.json`
- `vite.config.ts`
- `index.html`
- `manifest.xml`
- `manifest.local.xml`
- `src/main.tsx`
- `src/App.tsx`
- `src/styles.css`
- `README.md` 中与启动/侧载相关的基础部分

不要创建或修改 `local-service/`、`project-management/`，不要实现业务引擎。

## WS2：本地服务 API

你负责 WS2：本地服务 API。工作目录是 `/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发`。项目目标：开发一个本地侧载的 Word/Excel 双端 Office 插件“资产评估助手”，服务端坚持资料不出本机。

写入范围：

- `local-service/**`
- `README.md` 中可追加“本地服务”小节

不要修改 `package.json`、`manifest.xml`、`src/**`、`project-management/**`。

## WS3/WS4：Office 基础能力

你负责 WS3/WS4：Office 基础能力模块。工作目录是 `/Users/zer0y/Library/CloudStorage/OneDrive-个人/共享/Codex/office 插件开发`。项目目标：开发一个本地侧载的 Word/Excel 双端 Office 插件“资产评估助手”。

写入范围：

- `src/office/**`
- `src/components/HostDiagnostics.tsx`
- `src/components/FeatureGrid.tsx`
- `src/types/**`
- `README.md` 中可追加“Office 基础能力”小节

不要修改 `package.json`、`manifest.xml`、`vite.config.ts`、`index.html`、`src/main.tsx`、`src/App.tsx`、`src/styles.css`、`local-service/**`、`project-management/**`。
