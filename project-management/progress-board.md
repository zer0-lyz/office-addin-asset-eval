# Office 插件开发总控看板

更新时间：2026-05-24

## 总控原则

- 本窗口负责总计划、任务拆分、进度调度、集成验收。
- GPT-5.4 子任务负责具体实现，每个子任务必须限定写入范围。
- v0 先本地侧载运行，资料不出本机，不接云端服务。
- 不修改相邻的 `../资产评估明细表自动填表` 项目，除非后续进入业务引擎接入阶段并单独授权。

## 状态定义

| 状态 | 含义 |
|---|---|
| 未开始 | 任务尚未派发或尚未执行 |
| 执行中 | 子任务已派发，正在实现 |
| 待验收 | 子任务已回报，等待总控检查 |
| 需返工 | 验收未通过，需要补改 |
| 已完成 | 验收通过 |

## 进度表

| 编号 | 任务 | 负责人/子代理 | 目标 | 写入范围 | 当前状态 | 验收标准 | 交付物 | 阻塞项 |
|---|---|---|---|---|---|---|---|---|
| WS0 | 总计划与验收 | 本窗口 | 维护看板、审查成果、控制范围 | `project-management/**` | 执行中 | 看板可用，任务边界清晰，能汇总验收 | 本文件、`status.json`、子任务提示词 | 无 |
| WS1 | Office 插件框架 | GPT-5.4 / Lagrange | Word/Excel 双端 Office Add-in 框架 | `package.json`, `tsconfig.json`, `vite.config.ts`, `index.html`, `manifest*.xml`, `src/main.tsx`, `src/App.tsx`, `src/styles.css`, `README.md` 启动侧载小节 | 已完成 | Word/Excel 可侧载并打开任务窗格 | `package.json`, `tsconfig.json`, `vite.config.ts`, `index.html`, `manifest.xml`, `manifest.local.xml`, `src/main.tsx`, `src/App.tsx`, `src/styles.css`, `README.md` | 无 |
| WS2 | 本地服务 API | GPT-5.4 / Kant | 本地 API 服务和资料目录扫描 | `local-service/**`, `README.md` 本地服务小节 | 已完成 | `/api/health` 和资料目录扫描可用 | `local-service/server.js`, `local-service/README.md`, `README.md` 本地服务说明 | 无 |
| WS3 | Excel 基础能力 | GPT-5.4 / Heisenberg | Excel 上下文读取 | `src/office/**`, `src/components/HostDiagnostics.tsx`, `src/components/FeatureGrid.tsx`, `src/types/**`, `README.md` Office 基础能力小节 | 已完成 | 能读取工作簿、活动 sheet、选区 | `src/office/excel.ts`, `src/office/diagnostics.ts`, `src/office/officeRuntime.ts`, `src/types/office.ts`, `src/components/HostDiagnostics.tsx`, `src/components/FeatureGrid.tsx` | 无 |
| WS4 | Word 基础能力 | GPT-5.4 / Heisenberg | Word 上下文与测试写入 | `src/office/**`, `src/components/HostDiagnostics.tsx`, `src/components/FeatureGrid.tsx`, `src/types/**`, `README.md` Office 基础能力小节 | 已完成 | 能识别 Word 并插入测试文本 | `src/office/word.ts`, `src/office/diagnostics.ts`, `src/office/officeRuntime.ts`, `src/types/office.ts`, `src/components/HostDiagnostics.tsx`, `src/components/FeatureGrid.tsx` | 无 |
| WS5 | 集成验收 | 本窗口 | v0 全链路验收 | 只读检查；必要时小范围集成补丁 | 执行中 | v0 全链路跑通，无越界改动 | Excel 宿主加载已确认 | 继续验证 Word 宿主 |
| WS6 | Agent 任务窗格 UI | 支线 / ws-excel-agent-panel | Sally 类 agent 对话体验 | `src/App.tsx`, `src/components/**`, `src/styles.css`, `project-management/**` | 未开始 | 右侧任务窗格具备对话、消息状态、工具日志、错误引导骨架 | 待交付 | 无 |
| WS7 | Agent 本地服务 API | 支线 / ws-api | 会话 API 与工具注册表 | `local-service/**`, `project-management/**` | 未开始 | 本地服务提供 agent session/message mock 流程并可调用资料扫描 | 待交付 | 无 |
| WS8 | Word/Office Agent 工具桥接 | 支线 / ws-word | Word 宿主与 Office 工具边界 | `manifest*.xml`, `src/office/**`, `src/components/**`, `project-management/**` | 未开始 | Word 宿主完成同构验收，agent 可调用 Word 插入与宿主上下文工具 | 待交付 | 无 |

## 可视化进度

```mermaid
gantt
    title Office 插件 v0 进度
    dateFormat  YYYY-MM-DD
    axisFormat  %m-%d
    section 总控
    WS0 总计划与验收           :active, ws0, 2026-05-23, 2d
    WS5 集成验收               :ws5, after ws1, 1d
    section 并行执行
    WS1 Office 插件框架        :active, ws1, 2026-05-23, 1d
    WS2 本地服务 API           :active, ws2, 2026-05-23, 1d
    WS3/WS4 Office 基础能力    :active, ws34, 2026-05-23, 1d
```

## 当前子任务

| 子代理 | Agent ID | 对应任务 | 状态 |
|---|---|---|---|
| Lagrange | `019e552c-35a3-7413-8e8b-35f079753830` | WS1 Office 插件框架 | 执行中 |
| Kant | `019e552c-5f81-7fe2-beb1-781537688f43` | WS2 本地服务 API | 执行中 |
| Heisenberg | `019e552c-8aee-7263-8745-e6a1f9f9ed94` | WS3/WS4 Office 基础能力 | 执行中 |

## 子任务回报模板

每个子任务完成后必须回报：

1. 修改文件
2. 运行命令
3. 自测结果
4. 未完成事项
5. 对其他任务的影响

## v0 验收清单

- Word 和 Excel 均能侧载插件。
- 两端均能打开同一个“资产评估助手”任务窗格。
- 插件能识别当前运行在 Word 还是 Excel。
- 插件能连接本地服务并显示健康状态。
- Excel 能显示活动工作表和选区信息。
- Word 能插入“资产评估助手已连接”测试文本。
- 本地服务能扫描默认资料目录并返回文件列表。
- v0 不上传资料、不改业务文件、不影响相邻自动填表项目。

## 验收记录

### WS2 本地服务 API

- 子任务回报：Kant 已完成本地 API 骨架。
- 总控验收：首次启动发现项目为 ESM，`server.js` 使用 CommonJS `require` 导致失败。
- 总控补丁：将 `local-service/server.js` 改为 ESM import，并用 `import.meta.url` 恢复目录定位。
- 复测结果：`GET /api/health`、`GET /api/app-context`、`GET /api/project/default-path`、`POST /api/project/analyze` 均通过；默认资料目录扫描到 `股权评估资料清单_样板.xlsx`。

### WS1/WS3/WS4 代码级集成

- 子任务回报：WS1 已完成框架与 manifest，WS3/WS4 已完成 Office 基础能力模块。
- 总控验收：`./node_modules/.bin/tsc -b` 通过，`npm run build` 通过，`./node_modules/.bin/office-addin-manifest validate manifest.xml` 通过。
- 总控补丁：修正 `src/App.tsx` 中 Office 枚举到字符串状态的类型转换，确保整仓可构建。
- 备注：真实 Word/Excel 侧载验证仍需在宿主应用中完成，因此 `WS5` 保持待验收。

### WS5 Excel 宿主加载验证

- 子任务回报：Excel 里已能看到 `资产评估助手`，并成功打开任务窗格。
- 总控处理：安装并信任 `office-addin-dev-certs` 生成的开发证书，切换 Vite 开发服务器到该证书链。
- 复测结果：Excel 任务窗格由“加载项错误”切换为正常业务界面，`HostDiagnostics` 显示宿主为 `Excel / Mac`，`Service Status` 显示 `本地服务已连接`。
- 备注：当前只完成 Excel 的宿主加载确认，Word 仍待同样方式复测。

### WS1 自定义标签页改造

- 目标：让插件像示例插件一样，占用一个独立的功能区标签页，而不是仅出现在“开始 -> 加载项”下。
- 已完成：`manifest.xml` 与 `manifest.local.xml` 改为 `CustomTab`，标签页名称为 `资产评估助手`。
- 校验结果：`office-addin-manifest validate manifest.xml` 通过。
- 后续动作：Excel 需要重新启动或重新加载侧载清单，才能把新 ribbon 标签页刷新出来。

### WS1 Excel Ribbon 实机验证

- 验证方式：重启 Excel，打开实际工作簿，观察功能区顶栏。
- 验证结果：`资产评估助手` 作为独立标签页出现在 Excel 顶栏，并处于可选中状态。
- 备注：标签页下方已显示 `打开助手` 命令入口，说明自定义功能区已成功加载。

### WS5 面板测试功能验证

- 已新增：本地服务健康检查、资料目录扫描、Excel 选区回显、Word 插入测试四个按钮。
- Excel 实测：健康检查返回 `local-service` 与 `8789`，资料目录扫描返回默认测试目录下的 1 个文件，Excel 选区回显成功把当前选区写回当前单元格。
- 约束验证：在 Excel 宿主中点击 Word 插入测试会提示当前不是 Word 宿主，属于预期行为。

### WS1 顶栏自定义命令验证

- 已新增：在 `资产评估助手` 标签页新增顶栏按钮 `健康检查`、`资料扫描`、`写入时间戳`，并保留 `打开助手`。
- 技术实现：引入 `FunctionFile`（`commands.html`）和 `ExecuteFunction` 命令处理（`src/commands.ts`），由 ribbon 按钮直接触发。
- Excel 实测：点击 `健康检查` 后，结果文本已成功写入当前选区单元格（包含 service、port、timestamp）。
- 定位确认：右侧任务窗格继续保留为后续 AI agent 承载区，顶栏命令与任务窗格职责已分离。

### 2026-05-24 当前状态快照

- Excel 端当前状态：`资产评估助手` 独立标签页与顶栏命令已可用，命令可直接写入当前单元格。
- 自动续跑状态：`resume-office-plugin` 已更新并保持 `3:00` 自动继续执行。
- 新一轮目标（按优先级）：
  1. 点击顶栏功能键时不再出现开发者窗口。
  2. 顶栏每个功能键补齐图标，不再是纯文字视觉。
  3. Excel 侧稳定后，继续制作 Word 端插件（同样采用“顶栏优先、右侧窗格用于 agent”的要求）。

### 2026-05-24 命令运行时与图标补丁

- 根因修复：将 Ribbon `ExecuteFunction` 的 `FunctionFile` 从 `index.html` 拆分到独立 `commands.html`，避免命令点击复用任务窗格页面导致调试窗口弹出。
- 结构调整：新增 `commands.html` 与 `src/commands-main.ts`，并在 `vite.config.ts` 配置多入口构建（`index.html` + `commands.html`）。
- 命令隔离：`src/main.tsx` 移除对 `./commands` 的导入，命令注册仅在 FunctionFile 上下文完成。
- 图标补齐：新增 `public/assets` 下应用与命令图标（health/scan/stamp/word-stamp 各 16/32/80），`manifest*.xml` 已按按钮绑定对应图标资源。
- 清单统一：`manifest.xml` 与 `manifest.local.xml` 已统一为 `ExecuteFunction` 模式并通过校验。
- 本地验证：`npm run build` 通过；`npx office-addin-manifest validate manifest.xml` 与 `manifest.local.xml` 均通过。
- 待实机：Word 端需完成一次“点击功能键不弹开发者窗口 + 图标显示正常”的宿主验收。

### 2026-05-24 开发者窗口问题收口

- 最终策略：移除 `ExecuteFunction` / `FunctionFile` 命令运行时链路，顶栏命令统一回到 `ShowTaskpane`。
- 功能保持：`H/S/T` 通过 `index.html?cmd=...` 由任务窗格页面自动执行，不再依赖命令运行时进程。
- 结果：用户实机确认“可以了”，问题关闭。

### 2026-05-24 项目级节点记录机制

- 新增 `project-management/node-state-ledger.json` 作为项目层级成果节点台账。
- 新增 `project-management/node-state-rules.md` 作为统一状态机与填报规则。
- 本次已入账节点：
  - `N-20260524-001` 顶栏图标可见化（已完成）
  - `N-20260524-002` 去除开发者窗口依赖（已完成）
  - `N-20260524-003` 节点台账机制建立（已完成）

### 2026-05-24 并行工作树配置完成

- 已在 `office 插件开发` 初始化 Git，并完成基线提交：`82eb50c`。
- 已创建 3 个并行 worktree：
  - `../office-plugin-ws-ui`（`ws-ui`）
  - `../office-plugin-ws-api`（`ws-api`）
  - `../office-plugin-ws-word`（`ws-word`）
- 节点入账：`N-20260524-004`（并行开发工作树初始化）。

### 2026-05-24 Sally 路线重构节点

- 按用户指令切换到“Sally 路线”：单运行时命令总线。
- 当前实现：
  - `FunctionFile` -> `Taskpane.Url`；
  - 顶栏入口保留 `ShowTaskpane`；
  - 测试中心子命令使用 `ExecuteFunction`；
  - `src/main.tsx` 引入 `./commands`，在 taskpane 页面注册命令；
  - `src/commands.ts` 追加 `CustomEvent` 分发，`src/App.tsx` 监听同页事件。
- 当前版本：`manifest*.xml` 已提升至 `1.0.6.0`（`v=20260524b4`）。
- 构建与清单校验：`npm run build` 通过、`npm run validate:manifest` 通过。
- 节点入账：`N-20260524-005`（状态：`已完成`，用户实机反馈：可以了）。

### 2026-05-24 命令返回文案优化

- 已完成命令执行异常文案清洗：不再回显底层英文 pattern 错误。
- `src/App.tsx` 与 `src/components/FeatureGrid.tsx` 新增错误归一化映射与本地服务引导文案。
- API 请求统一走绝对地址拼接，减少 Office 宿主上下文差异导致的 fetch 异常。
- 节点入账：`N-20260524-006`（状态：`已完成`）。

### 2026-05-24 AI Agent 插件总目标登记

- 新总目标：开发一个类似 Sally 的 Office AI agent 插件。
- 已新增路线文档：`project-management/ai-agent-plugin-roadmap.md`。
- 已拆分新工作流：
  - `WS6` Agent 任务窗格 UI（`ws-ui`）
  - `WS7` Agent 本地服务 API（`ws-api`）
  - `WS8` Word/Office Agent 工具桥接（`ws-word`）
- 节点入账：`N-20260524-007`（状态：`已完成`）。

### 2026-05-24 Excel Agent 面板独立支线

- 已新增独立 worktree 分支：`ws-excel-agent-panel`。
- 目录：`.worktrees/ws-excel-agent-panel`。
- 用途：只负责 Excel 优先的 Agent 对话面板开发与验收。

### 2026-05-24 Excel Ribbon Agent 快捷动作（ws-excel-agent-panel）

- 入口结构：保留 `打开助手`，并在 Excel 组新增 4 个可见按钮：`健康检查`、`资料扫描`、`执行摘要`、`写入结果`。
- 运行时修正：`FunctionFile` 切到 `Taskpane.Commands.Url`，命令从 `commands.html` 运行，不依赖任务窗格先启动。
- 命令执行：`src/commands.ts` 直接执行并写回当前选区；支持本地服务健康检查、资料扫描、扫描摘要、结果打点。
- 稳定性：命令失败文案中文化；本地服务未启动时统一提示“请先启动本地服务（npm run service），再重试。”
- 校验：`npm run build` 通过；`npm run validate:manifest` 通过。

### 2026-05-24 Excel 重载流程固化

- 新增一键脚本：`project-management/reload-excel-addin.sh`。
- 新增操作手册：`project-management/excel-reload-runbook.md`。
- 脚本能力：自动刷新 `v=` 版本戳、自动自增 manifest 版本、执行 `build + manifest` 双校验。
- 本次实跑结果：版本戳已更新为 `v=20260524140532`，构建与双清单校验全部通过。

### 2026-05-24 Excel Ribbon 点击无反馈修复（N-20260524-011）

- 根因收敛：Ribbon 快捷动作仍走 `ShowTaskpane + hash` 路由，宿主未稳定触发命令执行，导致“点击无反馈”。
- 修复动作：
  - `manifest*.xml` 的 `FunctionFile` 统一改为 `Taskpane.Commands.Url`。
  - Excel 4 个快捷动作改为 `ExecuteFunction`（`runHealthCheckFromRibbon` / `scanProjectFromRibbon` / `scanProjectPreviewFromRibbon` / `writeExcelStampFromRibbon`）。
  - `src/commands.ts` 改为直接执行业务命令并回写当前选区（Excel 下用 `Excel.run`），失败提示中文化并给出本地服务启动指引。
  - `src/main.tsx` 移除 `./commands` 导入，避免 taskpane 页面重复注册命令链路。
- 校验结果：
  - `bash project-management/reload-excel-addin.sh` 通过。
  - `npm run build` 通过。
  - `npm run validate:manifest` 通过。
  - `npx office-addin-manifest validate manifest.local.xml` 通过。
- 当前状态：已完成代码修复并生成新版本戳 `v=20260524170831`，用户实机确认可用。
- 收口动作：已关闭 Office 开发者弹窗开关（`OfficeWebAddinDeveloperExtras=0`，Excel/Word），避免命令执行时反复拉起“开发者窗口”。

### 2026-05-24 开发态稳定模式脚本（N-20260524-012）

- 背景：开发期频繁出现“加载项错误 / 无反馈”主要来自 `3000/8789` 未同时就绪、进程被终端关闭、或重复启动后状态不清。
- 新增一体化脚本：`project-management/dev-stable.sh`（`start/status/stop/restart`）。
- 新增 npm 入口：
  - `npm run dev:stable`
  - `npm run dev:stable:status`
  - `npm run dev:stable:stop`
  - `npm run dev:stable:restart`
- 机制：
  - 自动检查并拉起 `https://localhost:3000` 与 `http://127.0.0.1:8789`。
  - 若端口已有可用进程则复用，不重复启动。
  - 输出运行状态与日志路径（`.dev-runtime/dev.log`、`.dev-runtime/service.log`）。
  - 支持遗留端口进程清理，减少“看起来启动了但实际没连上”的状态错觉。
- 文档：README 已补“稳定模式（推荐）”章节，后续默认以 `npm run dev:stable` 作为开发启动方式。
