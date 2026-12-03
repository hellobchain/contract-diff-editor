# 合同差异性比对编辑器

浏览器端双屏 DOCX 合同比对工具：旧版与新版的条款级差异对照、敏感字段提示、差异导航、接受/保留闭环，以及无修订痕迹的干净 DOCX 导出。

## 功能

- **双屏对照**：左右各载入一个 `.docx`，滚动同步，差异高亮叠在编辑器内。
- **条款感知 diff**：按“第 X 条 / 章节 / 数字序号 / 括号项”切节配对，再在节内做段落对齐；条款重排后仍能按内容配对。
- **表格内比对**：表格单元格段落按 OOXML 结构路径配对，短数值（如 `10 → 12`）也能识别为修改，并可接受右侧内容。
- **行内差异**：中文按字符、英文按词做 diff，红删绿增；被忽略规则过滤的差异不计数。
- **敏感字段**：百分比、期限、金额命中后强制标记并计数，即使所在段落其他改动被忽略也保留。
- **忽略规则**：可开关空白、全半角、日期、公司名（关键词可配置）。
- **格式变更检测**：比较段落样式、段落级格式（对齐、缩进、行距、段间距、编号）与直接 run 格式（加粗、斜体、下划线、删除线、字号、字体、颜色、高亮、上下标），以蓝色虚线标记，并在统计与详情栏中显示。
- **导航与闭环**：上一处/下一处定位并滚动；接受右侧把文本/结构改动写入左文档并重新比对；保留左版跳过；支持**全部接受**（仅格式差异自动跳过）与**全部保留**。
- **中英双语**：右上角一键切换中文/英文，界面文案、状态消息与格式差异说明随之切换并记忆在 `localStorage`。
- **移动端单屏**：窄屏（≤900px）下只显示一侧窗格，通过“旧版/新版”标签切换，滚动同步与差异导航保持可用。
- **修订与批注**：含修订的 DOCX 按**最终稿**（acceptedText）参与比对，窗格显示修订/批注数量；此类文档暂停格式检测（修订包装会移动 OOXML 结构路径）。
- **干净导出**：导出前在 OOXML 层接受文本与格式修订（保留插入、丢弃删除、移除格式变更记录），批注原样保留；未触碰的部件保持原样（页眉、页脚、图片等）。

## 技术栈

- Vue 3（Composition API + `<script setup>`）+ TypeScript + Vite
- [`@docx-editor.dev/vue` / `@docx-editor.dev/core`](https://www.docx-editor.dev/) v2：DOCX 解析、渲染、编辑、保存
- 类型检查使用 `vue-tsc`；因 `vue-tsc` 尚未支持 TypeScript 7，本分支固定 TypeScript 5.9
- 自研 diff 引擎（`src/diff/`）：条款切分、节/段配对、词级 diff、忽略规则、接受/拒绝编排
- 格式读取（`src/docx/format.ts`）：通过 `@docx-editor.dev/core/store` 的
  `openHeadlessDocument` 解析 OOXML，按 `blockId` 结构路径读取段落与 run 直接格式
- Vitest 单元测试 + 基于 Playwright（`playwright-core`）的浏览器 E2E

> 说明：项目最初规划接入 `prosemirror-multi-editor-diff`，实测无法直接挂载到 docx-editor v2 的文档模型上，因此改为适配 docx-editor 原生 API，把 diff 与语义层全部自研。

## 快速开始

要求 Node.js 20.19+（推荐 22）。

```bash
npm install
npm run dev
```

打开终端提示的地址（默认 `http://localhost:5173`），依次点击“打开旧版（左）”“打开新版（右）”载入 DOCX。

## 脚本

| 命令 | 说明 |
| --- | --- |
| `npm run dev` | 启动开发服务器 |
| `npm run build` | 类型检查 + 生产构建 |
| `npm run typecheck` | 仅 TypeScript 类型检查 |
| `npm test` | Vitest 单元测试 |
| `npm run e2e` | 浏览器 E2E（自动复用或启动 dev server） |
| `npm run e2e:large` | 大文档压测 E2E（约 880 段落 + 表格） |

E2E 使用系统 Chrome。可通过环境变量指定：

- `CHROME_PATH`：Chrome/Chromium 可执行文件路径；未设置时尝试常见安装位置。
- `APP_URL`：已有环境地址；默认为 `http://127.0.0.1:5173/`，不可达时自动启动本地 Vite。

也可不经 npm 直接运行：`node e2e/run-e2e.mjs`、`node e2e/run-large-e2e.mjs`（需 Node.js 20.19+）。脚本会自动启动临时 dev server，并在结束后关闭（含失败场景）。

生产产物验证：`VITE_E2E=1 npm run build` 后 `npm run preview`，再以 `APP_URL=http://127.0.0.1:4173/` 运行 E2E。`__cd` 调试钩子仅在 DEV 或带 `VITE_E2E=1` 构建时开启，普通生产构建不暴露内部实例。

E2E 覆盖：双屏加载、统计口径、页眉页脚过滤、移动段落抵消、表格短数值配对、格式差异、导航滚动、接受右侧、格式差异拒绝自动接受、DOCX 导出；修订场景按最终稿比对、修订/批注提示、修订单侧接受、导出清理 `w:ins`/`w:del` 并保留批注；窄屏单窗格与标签切换、中英界面切换。压测脚本覆盖约 880 段落文档的加载、比对、导航与耗时预算。

## 构建与部署

### 使用脚本（Windows / Linux）

所有脚本均可从任意目录调用（内部会先切换到仓库根目录），失败时以非零退出码结束，可直接用于本地一键运行或 CI。Linux/macOS 首次使用先执行 `chmod +x scripts/*.sh`。

| 脚本 | 作用 |
| --- | --- |
| `build` | `npm ci` + `npm run build`（类型检查 + Vite 构建），输出 `dist/` |
| `run` | 默认启动开发服务器（`127.0.0.1:5173`） |
| `run preview` | 预览 `dist/` 构建产物（`127.0.0.1:4173`，需先执行 `build`） |
| `docker-build` | 构建生产镜像（默认 `contract-diff-editor:latest`） |
| `docker-run` | 以容器运行镜像（默认宿主端口 8080） |
| `compose-up` / `compose-down` | 通过 Docker Compose v2 构建启动 / 停止移除 |

#### 本地构建与运行

```bash
# Windows
scripts\build.bat
scripts\run.bat              # 开发服务器
scripts\run.bat preview      # 预览构建产物

# Linux / macOS
./scripts/build.sh
./scripts/run.sh             # 等同 ./scripts/run.sh dev
./scripts/run.sh preview
```

- `build` 要求 Node.js 20.19+（推荐 22），使用 `npm ci` 严格按 lockfile 安装。
- `run` 在 `node_modules` 缺失时会自动执行 `npm ci`；`run.bat` 支持 `dev` 与 `preview` 两种参数，缺省为 `dev`。
- 环境变量：`APP_HOST`（默认 `127.0.0.1`）、`APP_PORT`（dev 默认 `5173`，preview 默认 `4173`）。
- 示例：`APP_PORT=8081 ./scripts/run.sh`；Windows 用 `set APP_PORT=8081 && scripts\run.bat`。

#### Docker

多阶段构建：Node 22 安装依赖并构建，nginx 托管静态产物，内置 `/healthz` 健康检查。

```bash
scripts\docker-build.bat     # 或 ./scripts/docker-build.sh
scripts\docker-run.bat       # 或 ./scripts/docker-run.sh
# 浏览器访问 http://localhost:8080
```

- 环境变量：`IMAGE`（镜像名）、`APP_PORT`（宿主端口，默认 8080）、`CONTAINER_NAME`（容器名，默认 `contract-diff-editor`）。
- `docker-run` 会先检查镜像是否存在；同名容器已存在时会提示先 `docker rm -f <CONTAINER_NAME>`，不会覆盖运行中的容器。
- 健康检查：`curl http://localhost:8080/healthz` 返回 `ok`。

#### Docker Compose

```bash
scripts\compose-up.bat       # 或 ./scripts/compose-up.sh
scripts\compose-down.bat     # 或 ./scripts/compose-down.sh
```

- 需要 Docker Compose v2（`docker compose` 子命令）。
- 端口通过 `APP_PORT` 配置（默认 8080）：`APP_PORT=9090 ./scripts/compose-up.sh`；Windows 用 `set APP_PORT=9090 && scripts\compose-up.bat`。
- `compose-up` 会先重建镜像并以 `-d` 后台启动，`compose-down` 停止并移除容器与网络。

## 样例文件

`samples/` 下提供了复杂回归样例：

- `complex-old.docx` / `complex-new.docx`：含表格、图片、页眉页脚、条款新增/删除、金额/期限变化，以及一段仅格式变化（加粗 + 字号）的文本。
- `revision-old.docx` / `revision-new.docx`：新版含 5 处修订标记（替换、前缀插入、删除、后缀插入）与 1 条批注，用于最终稿比对与干净导出回归。
- `large-old.docx` / `large-new.docx`：40 条款 × 20 段落 + 12 行表格（约 880 段落），用于大文档加载/比对压测。
- `generate_complex_fixtures.py` / `generate_revision_fixtures.py` / `generate_large_fixtures.py`：重新生成样例的脚本（需要 Python 3、`python-docx`、`Pillow`）。

## 测试与回归现状

- 单元测试：65 项（条款切分、配对、行内 diff、忽略规则、批量/单条接受、格式签名扩展、引擎、修订识别与清理、大文档性能、i18n 词典与插值）。
- E2E：33 项检查（复杂样例 + 修订/批注样例 + 窄屏/语言切换），覆盖从加载、单条/批量操作到导出的主链路；另有 7 项大文档压测检查（本机约 4 秒完成加载与比对）。

## 目录结构

```
src/
  main.ts              # Vue 应用入口
  App.vue              # 双屏编排、导航、接受/保留、导出（懒加载编辑器）
  i18n.ts              # 中英词典、插值与语言持久化
  i18nVue.ts           # useLang：订阅语言切换
  components/
    PaneEditor.vue     # 懒加载的编辑器窗格（含导入编辑器样式）
    EditorBridge.vue   # useDocxEditor → instance 事件桥
  diff/
    clause.ts          # 条款标题识别与分节
    pairing.ts         # 节/段落对齐（含表格结构相似度）
    wordDiff.ts        # 行内 diff、忽略规则、敏感字段
    engine.ts          # computeDiff：分组、统计、移动段落抵消
    accept.ts          # 接受右侧：文本替换与结构编辑
    highlight.ts       # 编辑器高亮集合
    normalize.ts / sensitive.ts / types.ts
  docx/
    paraIds.ts         # blockId → paraId，用于定位与结构编辑
    body.ts            # 正文 blockId 判定（轻量，供首屏引用）
    formatCompare.ts   # 格式签名与差异描述（纯逻辑，不含 OOXML 依赖）
    format.ts          # 通过 openHeadlessDocument 读取段落格式
    review.ts          # 修订/批注统计、导出时接受修订（按需加载）
    automation.ts      # 结构编辑自动化（按需加载）
e2e/run-e2e.mjs        # Playwright E2E（复杂样例 + 修订场景）
e2e/run-large-e2e.mjs  # 大文档压测 E2E
samples/               # 复杂合同、修订/批注、大文档样例与生成脚本
scripts/               # Windows / Linux 构建、运行、Docker 脚本
Dockerfile             # 多阶段构建：Node 构建 + nginx 托管
docker-compose.yml     # 单服务 Compose 部署
deploy/nginx.conf      # SPA 回退、gzip、静态资源长缓存
```

## 实现边界与已知限制

- 仅支持 `.docx`；不支持 `.doc`、PDF、协同编辑、AI 语义比对或外部比对 API。
- 只比对正文（`/word/document.xml`）中的段落，包括表格单元格；**页眉、页脚、脚注、文本框不参与比对**。
- 段落移动以“删除 + 新增文本相同则抵消”的方式处理，不会显示“移动”标记；若移动同时改了格式，则仍会作为独立差异出现。
- 格式检测基于段落样式、段落级直接格式与 run 直接格式；样式继承、主题字体/主题色解析、制表位、边框底纹等仍未纳入，也不是像素级格式比对。
- 仅格式差异会在详情栏提示，但**不支持自动接受**（单条与批量接受都会跳过），需在 Word 中手动调整。
- 批量接受先写文本再统一处理新增/删除；若包含结构改动，左侧格式索引会失效，仅格式差异在本次会话中不再检测（重载左文档可恢复）。
- 接受新增/删除等结构改动后，左侧格式索引会失效并被清空；重新载入左文档可恢复格式检测。文本级接受不影响格式索引。
- 忽略日期规则会隐藏日期变化（按规则设计）。
- 修订文档以最终稿文本比对，**不展示左右两侧的修订痕迹**；批注仅在窗格计数，不参与比对。
- 修订计数按 OOXML 修订标记去重统计，可能与 Word 状态栏的“修订数”略有差异。
- 导出清理覆盖正文、页眉页脚、脚注尾注与批注中的文本/格式修订；段落标记、表格行/单元格等**结构性修订只移除标记**（不会合并段落或删除行），导出提示会给出数量，需在 Word 中确认。
- 大文档性能依赖对齐 DP 的 40000 单元上限，超出后退化为贪婪对齐；约 880 段落样例加载 + 比对约 4 秒，更大文档尚未验证。
- 首屏只加载 Vue 运行时、diff 引擎与 i18n（约 127 KB JS，gzip 约 48 KB）；`docx-editor` 核心（约 5.9 MB，gzip 约 1.8 MB）与编辑器样式在首屏渲染后才异步载入，因此打开页面会先看到编辑器占位提示。该核心因内部模块初始化顺序要求保持单 chunk，不能进一步拆分。
- 切换语言会触发重新比对并重置状态栏提示；文档内容与已执行的操作不受影响。
- 窄屏下一次只显示一侧窗格；差异导航与接受/保留操作作用于当前可见窗格。
