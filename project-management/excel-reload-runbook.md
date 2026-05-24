# Excel 侧载重载流程（固化）

## 一键命令

在 `ws-excel-agent-panel` 工作树根目录执行：

```bash
bash project-management/reload-excel-addin.sh
```

脚本会自动完成：

1. 刷新 `manifest.xml` / `manifest.local.xml` 的资源版本戳（`v=`）。
2. 自增两个 manifest 的 `<Version>` 最后一段。
3. 运行 `npm run build`。
4. 运行 `npm run validate:manifest` 与 `manifest.local.xml` 校验。

## Excel 侧手动动作（必须）

1. 彻底退出 Excel（`Cmd+Q`）。
2. 删除旧侧载项并重新侧载 `manifest.local.xml`。
3. 打开工作簿，确认顶栏为 4 个独立按钮：
   - `健康检查`
   - `资料扫描`
   - `执行摘要`
   - `写入结果`
