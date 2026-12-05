# 合同差异性比对编辑器

浏览器端双屏 DOCX 合同比对工具：旧版与新版的条款级差异对照、敏感字段提示、差异导航、接受/保留闭环，以及无修订痕迹的干净 DOCX 导出。

## 功能

- **双屏对照**：左右各载入一个 `.docx`，滚动同步，差异高亮叠在编辑器内。
- **条款感知 diff**：按“第 X 条 / 章节 / 数字序号 / 括号项”切节配对，再在节内做段落对齐；条款重排后仍能按内容配对，款级编号正文（如“第4条第7款：…”）留在所属条款内比对。
- **表格内比对**：表格单元格段落按行/列/段坐标配对，短数值（如 `10 → 12`）也能识别为修改，并可接受右侧内容。
- **行内差异**：中文按字符、英文按词做 diff，红删绿增；被忽略规则过滤的差异不计数。
- **敏感字段**：百分比、期限、金额命中后强制标记并计数，即使所在段落其他改动被忽略也保留。
- **忽略规则**：可开关空白、全半角、日期、公司名（关键词可配置）。
- **比对范围**：默认只比对正文；勾选“比较页眉页脚”后按文档部件分别比对页眉、页脚，差异可导航、可在详情栏标注范围，但仅支持查看（自动接受需在 Word 中手动完成）。
- **格式变更检测**：比较段落样式、段落级格式（对齐、缩进、行距、段间距、编号）与直接 run 格式（加粗、斜体、下划线、删除线、字号、字体、颜色、高亮、上下标），以蓝色虚线标记，并在统计与详情栏中显示。
- **相似度**：工具栏展示两份文档的字符级相似度（`1 − 变更字符数 / 两侧总字符数`，保留一位小数），导出的差异报告同样包含该数值；仅格式差异与已抵消的移动段落不拉低比例。
- **导航与闭环**：上一处/下一处定位并滚动；接受右侧把文本/结构改动写入左文档并重新比对；保留左版跳过；支持**全部接受**（仅格式差异自动跳过）与**全部保留**。
- **点击联动与差异卡片**：在任一侧点击差异段落，另一侧自动滚动定位并聚焦高亮，两侧各自就地弹出差异卡片——卡片内按该侧文本标出改动片段（左红删、右绿增）与敏感字段；另一侧没有对应段落时提示“此侧没有对应段落”；点击无差异段落不出卡片，可点 × 关闭。
- **中英双语**：右上角一键切换中文/英文，界面文案、状态消息与格式差异说明随之切换并记忆在 `localStorage`。
- **移动端单屏**：窄屏（≤900px）下只显示一侧窗格，通过“旧版/新版”标签切换，滚动同步与差异导航保持可用。
- **修订与批注**：含修订的 DOCX 按**最终稿**（acceptedText）参与比对，窗格显示修订/批注数量；此类文档暂停格式检测（修订包装会移动 OOXML 结构路径）。
- **修订模式**：每个窗格可独立开启/关闭修订模式（默认开启）。开启后在该侧文档中的编辑会记录为 Word 修订标记（`w:ins`/`w:del`）；关闭后编辑直接写入。与“编辑模式”开关协同：编辑模式关闭时该侧只读，修订模式仅在编辑开启时生效。
- **接受/拒绝修订**：每个窗格提供修订导航（上一处/下一处、当前计数）与“接受当前修订 / 拒绝当前修订 / 接受全部修订 / 拒绝全部修订”。接受保留插入、丢弃删除；拒绝丢弃插入、保留删除。在 OOXML 层自研实现，不依赖商业 Pro 包。
- **干净导出**：导出前在 OOXML 层接受文本与格式修订（保留插入、丢弃删除、移除格式变更记录），批注原样保留；未触碰的部件保持原样（页眉、页脚、图片等）。
- **含修订导出**：除干净导出外，另提供“导出左文档(含修订)/导出右文档(含修订)”按钮，导出时保留全部修订标记与批注，供在 Word 中继续审阅。
- **刷新保留文档**：左右文档保存在比对记录里，存储于服务端记录目录（`DOCS_DIR`，默认 `./docs`）；创建记录 / 编辑写回后，刷新页面即从该记录自动恢复；开发时由 Vite 把 `/api` 代理到后端，容器部署时挂载 `./docs` 卷持久化。
- **支持 .doc**：除 `.docx` 外，也接受旧版 `.doc` 文件——上传时由服务端 LibreOffice 转成 `.docx` 再比对（需服务端安装 LibreOffice；未安装时提示手动另存为 `.docx`）。

## 技术栈

- 原生 JavaScript（ESM，无前端框架）+ Vite
- [`@docx-editor.dev/core`](https://www.docx-editor.dev/) v2：DOCX 解析、渲染、编辑、保存（直接调用 `createDocxEditor` / `attach`，不再使用官方 Vue 适配器）
- 自研 diff 引擎（`src/diff/`）：条款切分、节/段配对、词级 diff、忽略规则、接受/拒绝编排、字符级相似度
- 格式读取（`src/docx/format.js`）：通过 `@docx-editor.dev/core/store` 的
  `openHeadlessDocument` 解析 OOXML，按 `blockId` 结构路径读取段落与 run 直接格式
- 服务端（`server/`）：Node 原生 `http` 单进程托管 `dist/` 与比对接口，直接运行 JavaScript 源码
- Vitest 单元测试 + 基于 Playwright（`playwright-core`）的浏览器 E2E + 接口 E2E

> 说明：项目最初规划接入 `prosemirror-multi-editor-diff`，实测无法直接挂载到 docx-editor v2 的文档模型上，因此改为适配 docx-editor 原生 API，把 diff 与语义层全部自研。

## 环境要求

| 工具                  | 版本要求                         | 说明                                                                                       |
| --------------------- | -------------------------------- | ------------------------------------------------------------------------------------------ |
| Node.js               | 20.19+（推荐 22 LTS）            | Vite 8 的运行基线；构建脚本与 Dockerfile 均按 Node 22 构建；服务端直接运行 JavaScript 源码 |
| npm                   | 10+（随 Node 20/22 自带）        | 构建脚本使用 `npm ci` 严格按 lockfile 安装                                                 |
| @docx-editor.dev/core | 2.42.x                           | 直接使用 core 实例 API（`createDocxEditor` / `attach` / `destroy`）                        |
| Vite                  | 8.4.x                            | 构建配置依赖其 Rolldown `codeSplitting` 分组                                               |
| Chrome / Chromium     | 近两年稳定版                     | 仅 E2E 需要，可通过 `CHROME_PATH` 指定                                                     |
| Docker / Compose      | Docker 20.10+，Compose v2        | 可选，仅容器化部署需要                                                                     |
| Python                | 3.8+，含 `python-docx`、`Pillow` | 可选，仅重新生成 `samples/` 样例需要                                                       |

## 快速开始

要求 Node.js 20.19+（推荐 22），完整版本要求见上一节。

```bash
npm install
npm run dev
```

打开终端提示的地址（默认 `http://localhost:5173`），依次点击“打开旧版（左）”“打开新版（右）”载入 DOCX。

## 脚本

| 命令                               | 说明                                                                                                                      |
| ---------------------------------- | ------------------------------------------------------------------------------------------------------------------------- |
| `npm run dev`                      | 启动开发服务器                                                                                                            |
| `npm run build`                    | 生产构建 + 首屏体积预算检查                                                                                               |
| `npm run preview`                  | 用 Vite 预览 `dist/`                                                                                                      |
| `npm run server` / `npm run start` | 单进程托管 `dist/` 静态产物 + 比对接口（默认 `0.0.0.0:8080`）                                                             |
| `npm run check:bundle`             | 检查 `dist/` 首屏静态闭包预算（入口 + `modulepreload` 合计 ≤ 160 KiB / gzip ≤ 64 KiB，且 `docx-editor` 必须保持动态加载） |
| `npm test`                         | Vitest 单元测试                                                                                                           |
| `npm run e2e`                      | 浏览器 E2E（自动复用或启动 dev server）                                                                                   |
| `npm run e2e:large`                | 大文档压测 E2E（约 880 段落 + 表格）                                                                                      |
| `npm run e2e:huge`                 | 200 页级压测 E2E（约 5160 段落 + 表格）                                                                                   |
| `npm run e2e:api`                  | 比对接口端到端（自动启动并关闭临时服务）                                                                                  |

CI 配置在 `.github/workflows/ci.yml`：`npm ci` → 类型检查 → 单元测试 → 构建与体积预算 → 系统 Chrome E2E → 接口 E2E。

E2E 使用系统 Chrome。可通过环境变量指定：

- `CHROME_PATH`：Chrome/Chromium 可执行文件路径；未设置时尝试常见安装位置。
- `APP_URL`：已有环境地址；默认为 `http://127.0.0.1:5173/`，不可达时自动启动本地 Vite。

也可不经 npm 直接运行：`node e2e/run-e2e.mjs`、`node e2e/run-large-e2e.mjs`（需 Node.js 20.19+）。脚本会自动启动临时 dev server，并在结束后关闭（含失败场景）。

生产产物验证：`VITE_E2E=1 npm run build` 后 `npm run preview`，再以 `APP_URL=http://127.0.0.1:4173/` 运行 E2E。`__cd` 调试钩子仅在 DEV 或带 `VITE_E2E=1` 构建时开启，普通生产构建不暴露内部实例。

E2E 覆盖：双屏加载、统计口径、页眉页脚默认过滤与开关纳入、页眉差异阻止自动接受、批量接受跳过页眉页脚、移动段落抵消、表格短数值配对、格式差异、导航滚动、接受右侧、格式差异拒绝自动接受、差异报告导出、DOCX 导出；点击差异段落后的另一侧联动定位、两侧差异卡片内容与关闭、无差异段落不出卡片；修订场景按最终稿比对、修订/批注提示、修订单侧接受、导出清理 `w:ins`/`w:del` 并保留批注；窄屏单窗格与标签切换、状态保持、键盘导航与 `aria-live`、中英界面切换。压测脚本覆盖约 880 段落文档的加载、比对、导航与耗时预算。接口 E2E（`npm run e2e:api`）覆盖提交、轮询、结果结构、任务目录落盘、忽略规则与页眉页脚开关、修订口径、各类错误码、删除与静态托管。

## 构建与部署

### 使用脚本（Windows / Linux）

所有脚本均可从任意目录调用（内部会先切换到仓库根目录），失败时以非零退出码结束，可直接用于本地一键运行或 CI。Linux/macOS 首次使用先执行 `chmod +x scripts/*.sh`。

| 脚本                          | 作用                                                                     |
| ----------------------------- | ------------------------------------------------------------------------ |
| `build`                       | `npm ci` + `npm run build`（类型检查 + Vite 构建），输出 `dist/`         |
| `run`                         | 默认启动开发服务器（`127.0.0.1:5173`）                                   |
| `run preview`                 | 预览 `dist/` 构建产物（`127.0.0.1:4173`，需先执行 `build`）              |
| `run serve`                   | 启动单进程静态 + 比对接口服务（默认 `127.0.0.1:8080`，需先执行 `build`） |
| `docker-build`                | 构建生产镜像（默认 `contract-diff-editor:latest`）                       |
| `docker-run`                  | 以容器运行镜像（默认宿主端口 8080，任务目录挂载到 `./tasks`）            |
| `compose-up` / `compose-down` | 通过 Docker Compose v2 构建启动 / 停止移除                               |

#### 本地构建与运行

```bash
# Windows
scripts\build.bat
scripts\run.bat              # 开发服务器
scripts\run.bat preview      # 预览构建产物
scripts\run.bat serve        # 静态 + 比对接口服务

# Linux / macOS
./scripts/build.sh
./scripts/run.sh             # 等同 ./scripts/run.sh dev
./scripts/run.sh preview
./scripts/run.sh serve
```

- `build` 要求 Node.js 20.19+（推荐 22），使用 `npm ci` 严格按 lockfile 安装。
- `run` 在 `node_modules` 缺失时会自动执行 `npm ci`；`run.bat` / `run.sh` 支持 `dev`、`preview`、`serve` 三种参数，缺省为 `dev`。
- 环境变量：`APP_HOST`（默认 `127.0.0.1`）、`APP_PORT`（dev 默认 `5173`，preview 默认 `4173`，serve 默认 `8080`）；`serve` 额外支持 `TASKS_DIR`（任务目录，默认 `./tasks`）与 `MAX_UPLOAD_BYTES`（单次上传上限，默认 64 MiB）。
- 示例：`APP_PORT=8081 ./scripts/run.sh`；Windows 用 `set APP_PORT=8081 && scripts\run.bat`。

#### Docker

多阶段构建：Node 22 安装依赖并构建前端；运行时由同一个 Node 进程托管 `dist/` 与比对接口，内置 `/healthz` 健康检查。

```bash
scripts\docker-build.bat     # 或 ./scripts/docker-build.sh
scripts\docker-run.bat       # 或 ./scripts/docker-run.sh
# 浏览器访问 http://localhost:8080
```

- 环境变量：`IMAGE`（镜像名）、`APP_PORT`（宿主端口，默认 8080）、`CONTAINER_NAME`（容器名，默认 `contract-diff-editor`）。
- `docker-run` 会先检查镜像是否存在；同名容器已存在时会提示先 `docker rm -f <CONTAINER_NAME>`，不会覆盖运行中的容器。
- 任务目录挂载到宿主机 `./tasks`（容器内 `/app/tasks`），比对记录存储目录挂载到宿主机 `./docs`（容器内 `/app/docs`），删除容器不会丢任务与比对记录。
- 健康检查：`curl http://localhost:8080/healthz` 返回 `{"status":"ok"}`。

#### Docker Compose

```bash
scripts\compose-up.bat       # 或 ./scripts/compose-up.sh
scripts\compose-down.bat     # 或 ./scripts/compose-down.sh
```

- 需要 Docker Compose v2（`docker compose` 子命令）。
- 端口通过 `APP_PORT` 配置（默认 8080）：`APP_PORT=9090 ./scripts/compose-up.sh`；Windows 用 `set APP_PORT=9090 && scripts\compose-up.bat`。
- `compose-up` 会先重建镜像并以 `-d` 后台启动，`compose-down` 停止并移除容器与网络；任务目录以 `./tasks:/app/tasks`、比对记录存储目录以 `./docs:/app/docs` 绑定挂载。

## 比对接口（HTTP API）

面向外部系统的只读比对服务：提交两份 DOCX 得到任务号，轮询状态，就绪后取差异结果。前端仍使用浏览器内比对，不依赖该接口。

```bash
npm run build          # 产出 dist/
npm run server         # 默认 http://0.0.0.0:8080
```

环境变量：`APP_HOST`（默认 `0.0.0.0`）、`APP_PORT`（默认 `8080`）、`TASKS_DIR`（默认 `./tasks`）、`DOCS_DIR`（默认 `./docs`）、`DIST_DIR`（默认 `./dist`）、`MAX_UPLOAD_BYTES`（默认 67108864）。要求 Node ≥ 18（服务端直接运行 JavaScript 源码，无需构建）。

### 端点

| 方法与路径                          | 说明                                                                                                                                                                                                                             |
| ----------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `POST /api/tasks`                   | 提交任务，`multipart/form-data`：`left`、`right`（必填，`.docx` 文件），`rules`（可选 JSON 字符串），`includeHeadersFooters`（可选 `true`/`false`）。返回 `201`：`{ taskId, status: "queued", createdAt, statusUrl, resultUrl }` |
| `GET /api/tasks/:id`                | 任务状态：`{ taskId, status, createdAt, startedAt?, finishedAt?, error? }`，`status` 为 `queued` / `running` / `succeeded` / `failed`                                                                                            |
| `GET /api/tasks/:id/result`         | 差异结果（JSON）；任务未成功时返回 `409`                                                                                                                                                                                         |
| `DELETE /api/tasks/:id`             | 删除任务目录；排队或执行中返回 `409`，成功返回 `204`                                                                                                                                                                             |
| `POST /api/records`                 | 创建比对记录，`multipart/form-data`：`left`、`right`（必填，`.docx`）。返回 `201`：`{ id, … }`，落盘左右字节                                                                                                                     |
| `GET /api/records`                  | 比对记录列表（`RecordMeta[]`，含 `similarity`/`stats`，不含字节）                                                                                                                                                                |
| `GET /api/records/:id`              | 读取比对记录：`{ left: { name, bytes(base64) }, right: { name, bytes(base64) } }`                                                                                                                                                |
| `DELETE /api/records/:id`           | 删除比对记录，成功返回 `204`                                                                                                                                                                                                     |
| `POST /api/records/:id/sides/:side` | 比对页编辑保存时把该侧（`left`/`right`）写回记录自身，`multipart/form-data`：`file`（必填，`.docx`）、`name`、`original`、`similarity`、`stats`（可选 JSON）。返回 `200`：`{ id, side, name }`                                   |
| `POST /api/convert-docx`            | 把 `.doc` 转成 `.docx`，`multipart/form-data`：`file`（必填，`.doc`）。返回 `200` 字节流；需服务端 LibreOffice，未安装返回 `503`                                                                                                 |
| `GET /healthz`                      | 健康检查：`{ "status": "ok" }`                                                                                                                                                                                                   |

`rules` 字段与界面一致：`{ whitespace, fullwidth, dates, companyNames, companyKeywords[] }`，缺省取界面默认值（`whitespace`、`fullwidth` 为 `true`，其余为 `false`）。

错误响应统一为 `{ "error": "说明" }`：400（缺文件、非 DOCX、`rules` 非 JSON）、404（未知任务或接口）、405（方法不符）、409（结果未就绪 / 删除进行中的任务）、413（超过上传上限）、415（非 multipart）。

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

`similarity.ratio` 为字符级相似度：`1 − (左变更字符 + 右变更字符) / (左侧总字符 + 右侧总字符)`，钳制在 `[0,1]`。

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

接口没有鉴权，仅面向内网调用方；结果只读，不提供接受/保留与导出（这些依赖浏览器内的编辑器实例）。

## 样例文件

`samples/` 下提供了复杂回归样例：

- `complex-old.docx` / `complex-new.docx`：含表格、图片、页眉页脚、条款新增/删除、金额/期限变化，以及一段仅格式变化（加粗 + 字号）的文本。
- `revision-old.docx` / `revision-new.docx`：新版含 5 处修订标记（替换、前缀插入、删除、后缀插入）与 1 条批注，用于最终稿比对与干净导出回归。
- `large-old.docx` / `large-new.docx`：40 条款 × 20 段落 + 12 行表格（约 880 段落），用于大文档加载/比对压测。
- `huge-old.docx` / `huge-new.docx`：125 条款 × 40 段落 + 12 行表格（约 5160 段落、200 页级），用于大文档压测上限验证。
- `generate_complex_fixtures.py` / `generate_revision_fixtures.py` / `generate_large_fixtures.py`：重新生成样例的脚本（需要 Python 3、`python-docx`、`Pillow`）。

## 测试与回归现状

- 单元测试：105 项（条款切分、配对、行内 diff、忽略规则、批量/单条接受、格式签名扩展、引擎、修订识别与清理、修订接受/拒绝/枚举、相似度、无头段落读取、大文档性能、点击定位与卡片分段、i18n 词典与插值）。
- E2E：67 项检查（复杂样例 + 修订/批注样例 + 点击联动/差异卡片 + 窄屏/语言切换 + 编辑模式/同步滚动/修订模式开关 + 含修订导出），覆盖从加载、单条/批量操作到导出的主链路；大文档压测两档各 7 项（`npm run e2e:large` 约 3.8 秒、`npm run e2e:huge` 约 7 秒），差异统计与样例改动精确一致（`large` 81/4/5、`huge` 501/12/16）。
- 接口 E2E：29 项检查（`npm run e2e:api`），覆盖提交、轮询、结果结构、任务目录落盘、忽略规则与页眉页脚开关、修订口径、错误码、删除与静态托管；服务端统计与浏览器完全一致（complex 8/2/2/1、large 81/4/5、revision 4/0/0）。

## 目录结构

```
src/
  main.js              # 入口：引入样式并挂载应用外壳
  index.js             # 公共入口：导出 mountApp（无副作用、不引入样式）
  styles.css           # 应用样式，全部选择器作用域在 .app 下
  page.css             # 独立页面脚手架（html/body/#root），宿主可替换
  i18n.js              # 中英词典、插值与语言持久化；createI18n() 工厂 + 默认实例
  i18nMessage.js       # 状态消息描述符（切换语言时按新语言重渲染）
  app/
    app.js             # mountApp(root, options?)：装配各工厂、订阅状态、暴露调试钩子、返回 destroy()
    context.js         # AppContext：state/runtime/i18n/hooks/subscribe/notify 注入
    shell.js           # 顶栏/工具栏/详情栏/状态栏 DOM 与 render()
    pane.js            # 单侧窗格 DOM 与编辑器生命周期（动态 import 编辑器）
    editor.js          # createDocxEditor 封装：attach、就绪判定、销毁、语言切换
    actions.js         # 打开/导出/比对/导航/接受/保留/点击联动/修订模式与接受拒绝
    state.js           # createStore()：可变状态 + runtime 簿记 + subscribe/notify
    derive.js          # 纯派生：当前差异、标签、滚动锚点
    cards.js           # 差异卡片：定位、分段、渲染
    sync.js            # 滚动同步绑定与卡片跟随
    dom.js             # 最小 DOM 工具（h / setText / setClass / appendChild）
    hooks.js           # createHooks()：模块间回调，避免循环依赖
    events.js          # 嵌入 API 事件总线（on/off/emit）
    diffState.js       # 嵌入 API：diff 结果转普通对象（Map → 对象）
    recordApi.js       # 比对记录（上传/列表/加载/删除）客户端
    docApi.js          # 文档持久化存储客户端
  diff/
    clause.js          # 条款标题识别与分节
    pairing.js         # 节/段落对齐（含表格结构相似度）
    wordDiff.js        # 行内 diff、忽略规则、敏感字段
    engine.js          # computeDiff：分组、统计、移动段落抵消
    accept.js          # 接受右侧：文本替换与结构编辑
    highlight.js       # 编辑器高亮集合
    locate.js          # blockId → 差异序号（点击定位）
    segments.js        # 卡片文本分段：改动片段与敏感字段标记
    similarity.js      # 字符级相似度（computeSimilarity / formatSimilarity）
    normalize.js / sensitive.js
  docx/
    paraIds.js         # blockId → paraId，用于定位与结构编辑
    body.js            # 正文 blockId 判定（轻量，供首屏引用）
    formatCompare.js   # 格式签名与差异描述（纯逻辑，不含 OOXML 依赖）
    format.js          # 通过 openHeadlessDocument 读取段落格式
    paragraphs.js      # 无编辑器读取正文/页眉/页脚段落（最终稿口径），供服务端比对
    review.js          # 修订/批注统计、接受/拒绝修订、修订枚举、导出时清理修订（按需加载）
    automation.js      # 结构编辑自动化（按需加载）
server/
  main.js              # 单进程 http 服务：/api 路由 + dist/ 静态托管
  diff.js              # 无头比对作业与结果结构
  tasks.js             # 任务目录读写与串行队列
  docs.js              # 文档持久化存储（刷新后保留各侧文档）
  convert.js           # .doc → .docx 转换（LibreOffice headless）
  multipart.js         # multipart/form-data 解析
  static.js            # 静态资源与 SPA 回退
e2e/run-e2e.mjs        # Playwright E2E（复杂样例 + 修订场景）
e2e/run-large-e2e.mjs  # 大文档压测 E2E
e2e/run-api-e2e.mjs    # 比对接口端到端
samples/               # 复杂合同、修订/批注、大文档样例与生成脚本
scripts/               # Windows / Linux 构建、运行、Docker 脚本
Dockerfile             # 多阶段构建：Node 构建 + Node 运行时托管静态与接口
docker-compose.yml     # 单服务 Compose 部署（任务与文档目录绑定挂载）
```

## 嵌入到宿主前端项目

应用不依赖任何前端框架，样式全部作用域在 `.app` 下，状态与 i18n 都是工厂函数，因此同一页面可以挂载多个实例。

```js
import './styles.css';
import { mountApp } from './app/app.js';

const app = mountApp(document.getElementById('contract-diff'), {
  lang: 'zh', // 可选：指定初始语言，缺省读取已持久化的语言
  persistLang: false, // 可选：宿主自行管理语言时不写 localStorage
});

// capabilities（可选）：锁定详情页的交互能力。每项缺省 true（全部可用）。
// editable:false 编辑器只读；saving:false 禁保存/自动保存；
// resolve:false 禁接受/保留/修订批改；recompute:false 禁「重新比对」。
// const app = mountApp(root, { capabilities: { editable: false, saving: false } });

// 卸载：销毁两侧编辑器、监听与定时器，并移除 DOM
app.destroy();
```

- 容器需要有确定高度（`.app` 使用 `height: 100%`），否则双屏区域不会撑开。
- `src/page.css` 只是独立页面的 `html/body/#root` 脚手架，宿主可忽略或用宿主自己的全局样式替代。
- 运行时依赖只有 `@docx-editor.dev/core`、`diff`、`string-similarity-js`；编辑器核心仍在首次载入文档时动态加载。

## 在其他项目中引用本项目源码

本项目未发布到 npm，其他项目以源码方式引用。公共入口是 `src/index.js`：只导出 `mountApp`，无副作用、不引入样式，依赖图里也不含 `*.test.js`。

### 三种引用方式

| 方式                  | 做法                                                                                     | 适用                   |
| --------------------- | ---------------------------------------------------------------------------------------- | ---------------------- |
| git submodule（推荐） | `git submodule add <repo-url> vendor/contract-diff`                                      | 需要跟随上游修复       |
| 拷贝 `src/`           | 拷到宿主 `src/vendor/contract-diff/`，可删掉 `*.test.js`                                 | 一次性集成、还要改代码 |
| 源码路径引用          | 仓库并列放置，宿主直接 `import { mountApp } from '../contract-diff-editor/src/index.js'` | 两个仓库同机开发       |

宿主自行安装运行时依赖（版本与本项目对齐）：

```bash
npm i @docx-editor.dev/core@^2.42.1 diff@^9.0.0 string-similarity-js@^2.1.4
```

宿主用法（路径按实际引用方式替换）：

```js
import '@contract-diff/styles.css';
import { mountApp } from '@contract-diff/index.js';

const app = mountApp(document.getElementById('contract-diff'), { persistLang: false });
// 卸载：app.destroy();
```

### 宿主必须满足的条件

| 项                | 要求                                                                                                                                                               |
| ----------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| 打包器            | 需编译 JS 源码，支持 `.css` 导入、动态 `import()` 与 package `exports` 子路径（core 用到 `/store`、`/editor`、`/automation`、`/styles/editor.css`）；Vite 开箱可用 |
| `import.meta.env` | `src/app/app.js` 读取 `import.meta.env.DEV` 与 `VITE_E2E`；非 Vite 宿主需用 DefinePlugin 之类注入 `import.meta.env`，否则该行运行时报错                            |
| 容器              | 挂载容器要有确定高度                                                                                                                                               |
| 样式              | 宿主显式引入 `src/styles.css`（全部作用域在 `.app` 下），`src/page.css` 可选                                                                                       |
| 测试文件          | `*.test.js` 依赖 vitest 与 `samples/`，宿主不要编译它们（入口依赖图不含测试）                                                                                      |
| 体积              | 编辑器核心约 5.9 MB 仍在首次载入文档时动态加载，宿主需保留代码分割                                                                                                 |

## 实现边界与已知限制

- 仅支持 `.docx`；不支持 `.doc`、PDF、协同编辑、AI 语义比对，也不调用外部比对 API（本项目自带的比对接口见上文）。
- 默认只比对正文（`/word/document.xml`）中的段落，包括表格单元格；勾选“比较页眉页脚”后可把页眉、页脚纳入比对，但**页眉/页脚差异不支持自动接受**（单条与批量接受都会阻止/跳过，需在 Word 中手动调整）；脚注、文本框始终不参与比对。
- 段落移动以“删除 + 新增文本相同则抵消”的方式处理，不会显示“移动”标记；若移动同时改了格式，则仍会作为独立差异出现。
- 格式检测基于段落样式、段落级直接格式与 run 直接格式；样式继承、主题字体/主题色解析、制表位、边框底纹等仍未纳入，也不是像素级格式比对。
- 仅格式差异会在详情栏提示，但**不支持自动接受**（单条与批量接受都会跳过），需在 Word 中手动调整。
- 接受新增/删除等结构改动后，会保存左文档并重新解析以重建格式索引（先剥离修订包装），因此批量接受后仅格式差异仍可检测；重建失败时本次会话暂停格式检测，重载左文档可恢复。文本级接受不触发重建。
- 忽略日期规则会隐藏日期变化（按规则设计）。
- 修订文档以最终稿文本比对，**不展示左右两侧的修订痕迹**；批注仅在窗格计数，不参与比对。
- 修订计数按 OOXML 修订标记去重统计，可能与 Word 状态栏的“修订数”略有差异。
- 接受/拒绝修订在 OOXML 层自研实现（不依赖商业 Pro 包），处理后会**重新加载该侧文档**，未保存的编辑会丢失；修订导航的“当前修订”基于保存时的字节枚举，反映文档当前状态。
- 修订模式（`suggesting`）下编辑会生成 `w:ins`/`w:del` 修订标记；段落标记、表格行/单元格等**结构性修订**在全部接受/拒绝时只移除标记（不会合并段落或删除行），提示会给出数量，需在 Word 中确认。
- 导出清理覆盖正文、页眉页脚、脚注尾注与批注中的文本/格式修订；段落标记、表格行/单元格等**结构性修订只移除标记**（不会合并段落或删除行），导出提示会给出数量，需在 Word 中确认。
- 大文档对齐先按条款切节、节内做 DP（上限 40000 单元），超出后退化为贪婪对齐，仅在缺少条款标题的超长节出现；`large`（约 880 段落）加载 + 比对约 3.8 秒、`huge`（约 5160 段落）约 7 秒（开发模式实测，预算分别为 120 秒 / 240 秒），差异统计与样例改动精确一致。
- 条款标题识别只认「第X条/章/节 + 标题」；标题号后紧跟子项编号（如「第4条第7款」「第4条（一）」「第4条 1、」）或含句子标点、超长的段落按正文处理并归入所属条款节内比对。
- 表格单元格按「部件 + 行/列/段坐标」配对，忽略会随前文增删而偏移的表索引，因此短数值仍能识别为修改；同一文档中坐标相同的两张表可能因此相互配对（由相邻段落的顺序约束降低误配）。
- 首屏只加载应用外壳、diff 引擎与 i18n（约 127 KB JS，gzip 约 48 KB）；`docx-editor` 核心（约 5.9 MB，gzip 约 1.8 MB）与编辑器样式在首次载入文档时才异步载入。该核心因内部模块初始化顺序要求保持单 chunk，不能进一步拆分。
- 切换语言会触发重新比对；状态提示保存在消息描述符中，切换后按新语言重新渲染，不回退为初始提示。
- 窄屏下一次只显示一侧窗格；差异导航与接受/保留操作作用于当前可见窗格。
- 差异卡片按段落位置就近停靠（优先段落下方，空间不足时放到上方），随滚动与窗口尺寸实时跟随；点 × 或点击无差异段落不会误触发。点击判定取指针下的段落，因此拖选文本也会触发联动。
- 比对接口是只读的：结果只给差异与相似度，不提供接受/保留、导出或修订清理（这些依赖浏览器内的编辑器实例）；任务串行执行、不自动清理、无鉴权，仅面向内网调用方。服务端与浏览器共用同一套 diff 引擎与忽略规则，统计口径一致；含修订的文档同样按最终稿比对并暂停格式检测。
