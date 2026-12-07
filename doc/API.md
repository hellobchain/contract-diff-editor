# 服务端 HTTP API

`server/` 是一个 Node 原生 `http` 单进程服务，托管 `dist/` 静态产物并暴露比对、比对记录与文档转换接口。所有接口均无鉴权，仅面向内网调用方。

## 启动

```bash
npm run build          # 产出 dist/
npm run server         # 默认 http://0.0.0.0:8080
```

要求 Node ≥ 18（服务端直接运行 JavaScript 源码，无需构建）。

### 环境变量

| 变量               | 默认值               | 说明                                                                         |
| ------------------ | -------------------- | ---------------------------------------------------------------------------- |
| `APP_HOST`         | `0.0.0.0`            | 监听地址                                                                     |
| `APP_PORT`         | `8080`               | 监听端口                                                                     |
| `TASKS_DIR`        | `./tasks`            | 比对任务目录                                                                 |
| `DOCS_DIR`         | `./docs`             | 比对记录存储目录                                                             |
| `DIST_DIR`         | `./dist`             | 静态产物目录                                                                 |
| `MAX_UPLOAD_BYTES` | `67108864`（64 MiB） | 单次上传内容上限                                                             |
| `APP_CORS_ORIGINS` | 空（跨域关闭）       | 允许的浏览器来源，逗号分隔（如 `https://a.com,https://b.com`，`*` 表示全部） |

### CORS

默认只支持同源访问。嵌入式场景下，若浏览器直连本服务，可设置 `APP_CORS_ORIGINS` 开放跨域：

```bash
APP_CORS_ORIGINS=https://app.example.com npm run server
# 或全部放开（仅测试环境）
APP_CORS_ORIGINS=* npm run server
```

- 允许来源的请求会带上 `Access-Control-Allow-Origin`（白名单非 `*` 时回显来源并加 `Vary: Origin`）。
- 跨域预检（`OPTIONS`）自动处理，`POST /convert-docx` 返回的文件名头 `X-Doc-Name` 通过 `Access-Control-Expose-Headers` 暴露给浏览器读取。
- 未列入白名单的来源不会有任何 CORS 头，浏览器侧将拦截响应。

## 端点一览

| 方法与路径                          | 说明                                           |
| ----------------------------------- | ---------------------------------------------- |
| `GET /healthz`                      | 健康检查                                       |
| `POST /api/tasks`                   | 提交比对任务                                   |
| `GET /api/tasks/:id`                | 查询任务状态                                   |
| `GET /api/tasks/:id/result`         | 获取差异结果                                   |
| `DELETE /api/tasks/:id`             | 删除任务                                       |
| `POST /api/records`                 | 创建比对记录（multipart `left`/`right`）       |
| `GET /api/records`                  | 比对记录列表（RecordMeta[]，不含字节）         |
| `GET /api/records/:id`              | 读取比对记录（含 base64 字节）                 |
| `DELETE /api/records/:id`           | 删除比对记录                                   |
| `POST /api/records/:id/sides/:side` | 比对页编辑保存时把某侧写回记录自身             |
| `POST /api/convert-docx`            | 把 `.doc` 转成 `.docx`（需服务端 LibreOffice） |
| `POST /api/template-match`          | 把外部 `template_match` 结果转换为 `chunks[]`  |

错误响应统一为 `{ "error": "说明" }`。常见状态码：`400`（缺文件、非 DOCX、`rules` 非 JSON、multipart 字段数量超限）、`404`（未知任务/接口/记录）、`405`（方法不符）、`409`（结果未就绪 / 删除进行中的任务）、`413`（超过上传上限）、`415`（非 multipart）、`422`（文档转换失败）、`503`（服务端未安装 LibreOffice）。

> multipart 请求的字段数量上限为 `16`；超过该上限的 `multipart/form-data` 请求会以 `400` 拒绝。各上传接口均遵循该限制。

---

## 健康检查

### `GET /healthz`

返回服务存活状态。

**响应 `200`**

```json
{ "status": "ok" }
```

---

## 比对任务

面向外部系统的只读比对服务：提交两份 DOCX 得到任务号，轮询状态，就绪后取差异结果。前端仍使用浏览器内比对，不依赖该接口。

### `POST /api/tasks`

提交比对任务。

**请求**：`multipart/form-data`

| 字段                    | 必填 | 说明                                 |
| ----------------------- | ---- | ------------------------------------ |
| `left`                  | 是   | 旧版 `.docx` 文件                    |
| `right`                 | 是   | 新版 `.docx` 文件                    |
| `rules`                 | 否   | JSON 字符串，忽略规则                |
| `includeHeadersFooters` | 否   | `true`/`false`，是否纳入页眉页脚比对 |

`rules` 字段与界面一致：`{ whitespace, fullwidth, dates, companyNames, companyKeywords[] }`，缺省取界面默认值（`whitespace`、`fullwidth` 为 `true`，其余为 `false`）。

**响应 `201`**

```json
{
  "taskId": "…",
  "status": "queued",
  "createdAt": "2026-12-04T09:00:00.000Z",
  "statusUrl": "/api/tasks/<taskId>",
  "resultUrl": "/api/tasks/<taskId>/result"
}
```

**错误**：`400`（缺 `left`/`right`、非 DOCX、`rules` 非 JSON）、`413`（超上限）、`415`（非 multipart）。

### `GET /api/tasks/:id`

查询任务状态。

**响应 `200`**

```json
{
  "taskId": "…",
  "status": "queued", // queued | running | succeeded | failed
  "createdAt": "…",
  "startedAt": "…", // 可选
  "finishedAt": "…", // 可选
  "error": "…" // 可选，仅 failed
}
```

**错误**：`404`（任务不存在）。

### `GET /api/tasks/:id/result`

获取差异结果（JSON）。任务未成功时返回 `409`。

**响应 `200`**：见下方「结果结构」。

**错误**：`404`（任务不存在）、`409`（任务状态非 `succeeded`）、`500`（结果文件缺失）。

### `DELETE /api/tasks/:id`

删除任务目录。排队或执行中返回 `409`。

**响应 `204`**（无 body）。

**错误**：`404`（任务不存在）、`409`（任务正在排队或执行中）。

### 结果结构

```jsonc
{
  "taskId": "…",
  "generatedAt": "2026-12-04T09:00:00.000Z",
  "rules": {
    "whitespace": true,
    "fullwidth": true,
    "dates": false,
    "companyNames": false,
    "companyKeywords": [],
  },
  "includeHeadersFooters": false,
  "formatDetectionPaused": false, // 任一侧含修订时为 true，此时不做格式比对
  "left": { "fileName": "old.docx", "paragraphs": 879, "revisions": 0, "comments": 0 },
  "right": { "fileName": "new.docx", "paragraphs": 878, "revisions": 0, "comments": 0 },
  "similarity": { "ratio": 0.9812, "leftChars": 41234, "rightChars": 41300, "changedChars": 1548 },
  "stats": { "modified": 81, "added": 4, "deleted": 5, "formatted": 0, "total": 90, "groups": 90 },
  "chunks": [
    {
      "id": "modified:…",
      "kind": "modified", // modified | added | deleted
      "scope": "body", // body | header | footer | other
      "left": { "blockId": "/word/document.xml#0.0.12", "text": "…" }, // 新增时为 null
      "right": { "blockId": "/word/document.xml#0.0.12", "text": "…" }, // 删除时为 null
      "leftRanges": [{ "start": 4, "length": 2 }], // 保留的变更区间（已应用忽略规则）
      "rightRanges": [{ "start": 4, "length": 2 }],
      "leftSensitive": [{ "start": 0, "length": 5, "kind": "amount" }],
      "rightSensitive": [],
      "edits": [{ "leftStart": 4, "leftLength": 2, "rightText": "12" }],
      "sensitiveOnly": false,
      "formatChanged": false,
      "formatSummary": "",
    },
  ],
}
```

字段说明：

- `similarity.ratio`：字符级相似度，`1 − (左变更字符 + 右变更字符) / (左侧总字符 + 右侧总字符)`，钳制在 `[0,1]`。
- `stats`：`modified` 修改、`added` 新增、`deleted` 删除、`formatted` 仅格式差异、`total` 差异总数、`groups` 分组数。
- `chunks[].kind`：`modified` / `added` / `deleted`。
- `chunks[].scope`：`body` / `header` / `footer` / `other`。
- `chunks[].leftSensitive` / `rightSensitive`：敏感字段标记，`kind` 为 `percent` / `duration` / `amount`。
- `chunks[].edits`：行内编辑片段，`leftStart`/`leftLength` 定位左侧被替换区间，`rightText` 为右侧替换文本。

### 任务目录与队列

- 每个任务占一个目录：`TASKS_DIR/<taskId>/{request.json,left.docx,right.docx,status.json,result.json}`。
- 任务串行执行（一次一个，按提交顺序）；服务重启时遗留的 `queued` / `running` 任务会被标记为 `failed`。
- 任务不会自动清理，需要调用方 `DELETE` 或自行维护目录。

### 调用示例

```bash
curl -X POST http://127.0.0.1:8080/api/tasks \
  -F left=@samples/complex-old.docx \
  -F right=@samples/complex-new.docx \
  -F 'rules={"whitespace":true,"fullwidth":true}' \
  -F includeHeadersFooters=false

curl http://127.0.0.1:8080/api/tasks/<taskId>          # 轮询状态
curl http://127.0.0.1:8080/api/tasks/<taskId>/result    # 取结果
curl -X DELETE http://127.0.0.1:8080/api/tasks/<taskId> # 删除任务
```

---

## 比对记录

比对记录是**唯一持久化源**：每条记录各自独立，左右文档只保存在记录里。创建走 `POST /api/records`，比对页编辑保存时把某侧写回记录自身（`POST /api/records/:id/sides/:side`），读取走 `GET /api/records/:id`。无 `recordId` 的宿主嵌（`mountApp({})`）是纯内存态，不持久化、不与其他会话共享。

磁盘布局（`DOCS_DIR` 记录存储目录，默认 `./docs`）：

```
DOCS_DIR/<记录id>/
  left.docx / right.docx              当前字节
  left.original.docx / right.original.docx   原始字节（导出修订的基线）
  meta.json                            记录元数据
```

### `POST /api/records`

创建比对记录。

**请求**：`multipart/form-data`

| 字段    | 必填 | 说明              |
| ------- | ---- | ----------------- |
| `left`  | 是   | 左侧 `.docx` 文件 |
| `right` | 是   | 右侧 `.docx` 文件 |

**响应 `201`**：返回新记录的元数据（含 `id`），并落盘左右字节。

**错误**：`400`（缺 `left`/`right`、非 DOCX）、`413`（超上限）、`415`（非 multipart）。

### `GET /api/records`

比对记录列表。

**响应 `200`**：`RecordMeta[]`（含 `similarity`/`stats` 等元数据，不含字节）。

### `GET /api/records/:id`

读取比对记录，向左返回两侧字节。

**响应 `200`**

```json
{
  "left": { "name": "old.docx", "bytes": "<base64>" },
  "right": { "name": "new.docx", "bytes": "<base64>" }
}
```

**错误**：`404`（记录不存在）。

### `DELETE /api/records/:id`

删除比对记录及其目录。

**响应 `204`**（无 body）。

**错误**：`404`（记录不存在）。

### `POST /api/records/:id/sides/:side`

比对页编辑保存时把该记录某侧写回记录自身；`side` 只能是 `left` 或 `right`。

**请求**：`multipart/form-data`

| 字段         | 必填 | 说明                                                  |
| ------------ | ---- | ----------------------------------------------------- |
| `file`       | 是   | `.docx` 文件（该侧当前字节）                          |
| `name`       | 否   | 文件名，缺省取 `file` 的文件名                        |
| `original`   | 否   | `.docx` 文件（原始字节，导出修订基线），缺省取 `file` |
| `similarity` | 否   | 相似度值（写入记录元数据）                            |
| `stats`      | 否   | JSON 字符串，更新记录元数据                           |

**响应 `200`**

```json
{ "id": "…", "side": "left", "name": "old.docx" }
```

**错误**：`400`（缺 `file`、非 DOCX）、`404`（记录不存在 / `side` 非法）、`413`（超上限）、`415`（非 multipart）。

---

## 文档转换

把旧版 `.doc`（OLE2）转成 `.docx`，供前端上传 `.doc` 时使用。转换依赖服务端安装的 LibreOffice headless。

### `POST /api/convert-docx`

**请求**：`multipart/form-data`

| 字段   | 必填 | 说明        |
| ------ | ---- | ----------- |
| `file` | 是   | `.doc` 文件 |

**响应 `200`**：body 为转换后的 `.docx` 字节流，`Content-Type` 为 `application/vnd.openxmlformats-officedocument.wordprocessingml.document`，文件名（`.doc` → `.docx`）在 `X-Doc-Name` 头（URL 编码）。

**错误**：`400`（缺 `file`、非 `.doc`）、`405`（非 POST）、`413`（超上限）、`415`（非 multipart）、`422`（转换失败或产物无效）、`503`（服务端未安装 LibreOffice）。

---

## 模板匹配转换

把外部系统（如 AI 比对服务）返回的 `template_match` 结果（合同 vs 模板）转换为前端可渲染的 `chunks[]` 结构。`template_match` 的差异点用「全局字符偏移」定位，本接口借助合同/模板 DOCX 的段落切分，把偏移换算成「段落 blockId + 段内 `{start,length}`」，并映射为 `modified` / `added` / `deleted` 三种 kind。

> 仅用于展示（双屏高亮、计数、导航、差异卡片）。`same_matches`（一致片段）、`missing` 锚点、`FILL`/`INSERT` 的精确 `edits` 在 `chunks[]` 中没有对应落点，转换时会降级或丢弃，不支持接受/拒绝闭环。

### `POST /api/template-match`

**请求**：`multipart/form-data`

| 字段            | 必填 | 说明                                                       |
| --------------- | ---- | ---------------------------------------------------------- |
| `contract`      | 是   | 合同 `.docx` 文件（`template_match` 的 `start/end` 相对其全文） |
| `template`      | 是   | 模板 `.docx` 文件（`template_match` 的 `template_start/end` 相对其全文） |
| `templateMatch` | 是   | JSON 字符串，外部返回的 `template_match` 结果              |

`templateMatch` 结构（`delta.template_match`）：

```jsonc
{
  "stats": { "same_ratio": 0.845, "version_mismatch": false /* … */ },
  "foci": [
    {
      "focus_id": "N001",
      "kind": "REPLACE", // FILL | REPLACE | INSERT | NEW | REMOVED
      "start": 0,        // 合同侧全局字符偏移（左闭）
      "end": 10,         // 合同侧全局字符偏移（右开）
      "text": "东主塔及Z3#过渡墩",
      "template_start": 0, // 模板侧全局字符偏移；NEW 时为 null
      "template_end": 4,   // 模板侧全局字符偏移；NEW 时为 null
      "template_text": "中交路建"
    }
  ],
  "missing": [ /* … */ ],
  "same_matches": [ /* … */ ]
}
```

**kind 映射**：

| `template_match.kind` | → `chunks[].kind` | 说明                                   |
| --------------------- | ----------------- | -------------------------------------- |
| `REPLACE`             | `modified`        | 替换模板原有文字                       |
| `FILL`                | `modified`        | 填空（降级，`edits` 为空）             |
| `INSERT`              | `modified`        | 句内新增（降级，`edits` 为空）         |
| `NEW`                 | `added`           | 整句新增，合同侧 `left` 为 `null`      |
| `REMOVED`             | `deleted`         | 句内删除，合同侧零宽、模板侧 `right` 为 `null` |

**响应 `200`**

```jsonc
{
  "generatedAt": "2026-12-07T09:00:00.000Z",
  "contract": { "fileName": "contract.docx", "paragraphs": 1230 },
  "template": { "fileName": "template.docx", "paragraphs": 1097 },
  "stats": { "modified": 168, "added": 303, "deleted": 22, "formatted": 0, "total": 493, "groups": 493 },
  "chunks": [
    {
      "id": "tm:N001",
      "kind": "modified", // modified | added | deleted
      "scope": "body", // body | header | footer | other
      "left": { "blockId": "/word/document.xml#0.0.12", "text": "…" }, // 新增时为 null
      "right": { "blockId": "/word/document.xml#0.0.12", "text": "…" }, // 删除时为 null
      "leftRanges": [{ "start": 0, "length": 10 }],
      "rightRanges": [{ "start": 0, "length": 4 }],
      "leftSensitive": [],
      "rightSensitive": [],
      "edits": [],
      "sensitiveOnly": false,
      "formatChanged": false,
      "formatSummary": ""
    }
  ]
}
```

`chunks[]` 结构与 `POST /api/tasks` 的结果一致，前端渲染层可直接消费。`stats` 的 `modified`/`added`/`deleted` 分别对应 `REPLACE`+`FILL`+`INSERT`、`NEW`、`REMOVED` 的数量。

**错误**：`400`（缺 `contract`/`template`、非 DOCX、缺或非法 `templateMatch` JSON）、`405`（非 POST）、`413`（超上限）、`415`（非 multipart）、`500`（合同/模板解析失败）。

### 调用示例

```bash
curl -X POST http://127.0.0.1:8080/api/template-match \
  -F contract=@contract.docx \
  -F template=@template.docx \
  -F 'templateMatch={"foci":[{"focus_id":"N001","kind":"REPLACE","start":0,"end":10,"text":"东主塔及Z3#过渡墩","template_start":0,"template_end":4,"template_text":"中交路建"}]}'
```

---

## 静态托管

- `GET /` 及前端路由：返回 `dist/index.html`（SPA 回退）。
- 静态资源：带哈希的产物返回长效缓存头；`.wasm` 以 `application/wasm` 返回。
- 缺失资源返回 `404`。

---

## 开发环境代理

开发时前端（Vite）与后端分开运行，Vite 通过 `/api` 代理把请求转发到后端：

```bash
npm run server   # 后端，默认 127.0.0.1:8080
npm run dev      # Vite，默认 127.0.0.1:5173，/api 代理到后端
```

代理目标可用 `API_TARGET` 覆盖（默认 `http://127.0.0.1:8080`）。
