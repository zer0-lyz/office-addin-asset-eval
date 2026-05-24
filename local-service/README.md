# local-service

`local-service/server.js` 是“资产评估助手”插件的本地 API 服务，默认监听 `127.0.0.1:8789`。

## 启动

```bash
node local-service/server.js
```

## 接口

- `GET /api/health`
- `GET /api/app-context`
- `GET /api/project/default-path`
- `POST /api/project/analyze`

### `POST /api/project/analyze`

请求体：

```json
{
  "inputDir": "/absolute/path/to/project"
}
```

返回目录下递归扫描到的 `.xlsx`、`.xls`、`.csv`、`.pdf`、`.docx` 文件，包含文件名、绝对路径、大小、修改时间，以及基于文件名关键词推断的类型和角色。
