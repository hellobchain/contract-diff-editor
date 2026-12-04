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
- **导航与闭环**：上一处/下一处定位并滚动；接受右侧把文本/结构改动写入左文档并重新比对；保留左版跳过；支持**全部接受**（仅格式差异自动跳过）与**全部保留**。
- **点击联动与差异卡片**：在任一侧点击差异段落，另一侧自动滚动定位并聚焦高亮，两侧各自就地弹出差异卡片——卡片内按该侧文本标出改动片段（左红删、右绿增）与敏感字段；另一侧没有对应段落时提示“此侧没有对应段落”；点击无差异段落不出卡片，可点 × 关闭。
- **中英双语**：右上角一键切换中文/英文，界面文案、状态消息与格式差异说明随之切换并记忆在 `localStorage`。
- **移动端单屏**：窄屏（≤900px）下只显示一侧窗格，通过“旧版/新版”标签切换，滚动同步与差异导航保持可用。
- **修订与批注**：含修订的 DOCX 按**最终稿**（acceptedText）参与比对，窗格显示修订/批注数量；此类文档暂停格式检测（修订包装会移动 OOXML 结构路径）。
- **干净导出**：导出前在 OOXML 层接受文本与格式修订（保留插入、丢弃删除、移除格式变更记录），批注原样保留；未触碰的部件保持原样（页眉、页脚、图片等）。

## 技术栈

- 原生 TypeScript（无前端框架）+ Vite
- [`@docx-editor.dev/core`](https://www.docx-editor.dev/) v2：DOCX 解析、渲染、编辑、保存（直接调用 `createDocxEditor` / `attach`，不再使用官方 Vue 适配器）
- 类型检查使用 `tsc --noEmit`
- 自研 diff 引擎（`src/diff/`）：条款切分、节/段配对、词级 diff、忽略规则、接受/拒绝编排
- 格式读取（`src/docx/format.ts`）：通过 `@docx-editor.dev/core/store` 的
  `openHeadlessDocument` 解析 OOXML，按 `blockId` 结构路径读取段落与 run 直接格式
- Vitest 单元测试 + 基于 Playwright（`playwright-core`）的浏览器 E2E

> 说明：项目最初规划接入 `prosemirror-multi-editor-diff`，实测无法直接挂载到 docx-editor v2 的文档模型上，因此改为适配 docx-editor 原生 API，把 diff 与语义层全部自研。

## 环境要求

| 工具 | 版本要求 | 说明 |
| --- | --- | --- |
| Node.js | 20.19+（推荐 22 LTS） | Vite 8 的运行基线；构建脚本与 Dockerfile 均按 Node 22 构建 |
| npm | 10+（随 Node 20/22 自带） | 构建脚本使用 `npm ci` 严格按 lockfile 安装 |
| TypeScript | ~5.9.3（已固定） | `tsc --noEmit` 负责类型检查 |
| @docx-editor.dev/core | 2.42.x | 直接使用 core 实例 API（`createDocxEditor` / `attach` / `destroy`） |
| Vite | 8.4.x | 构建配置依赖其 Rolldown `codeSplitting` 分组 |
| Chrome / Chromium | 近两年稳定版 | 仅 E2E 需要，可通过 `CHROME_PATH` 指定 |
| Docker / Compose | Docker 20.10+，Compose v2 | 可选，仅容器化部署需要 |
| Python | 3.8+，含 `python-docx`、`Pillow` | 可选，仅重新生成 `samples/` 样例需要 |

## 快速开始

要求 Node.js 20.19+（推荐 22），完整版本要求见上一节。

```bash
npm install
npm run dev
```

打开终端提示的地址（默认 `http://localhost:5173`），依次点击“打开旧版（左）”“打开新版（右）”载入 DOCX。

## 脚本

| 命令 | 说明 |
| --- | --- |
| `npm run dev` | 启动开发服务器 |
| `npm run build` | 类型检查 + 生产构建 + 首屏体积预算检查 |
| `npm run typecheck` | 仅 TypeScript 类型检查 |
| `npm run check:bundle` | 检查 `dist/` 首屏静态闭包预算（入口 + `modulepreload` 合计 ≤ 160 KiB / gzip ≤ 64 KiB，且 `docx-editor` 必须保持动态加载） |
| `npm test` | Vitest 单元测试 |
| `npm run e2e` | 浏览器 E2E（自动复用或启动 dev server） |
| `npm run e2e:large` | 大文档压测 E2E（约 880 段落 + 表格） |
| `npm run e2e:huge` | 200 页级压测 E2E（约 5160 段落 + 表格） |

CI 配置在 `.github/workflows/ci.yml`：`npm ci` → 类型检查 → 单元测试 → 构建与体积预算 → 系统 Chrome E2E。

E2E 使用系统 Chrome。可通过环境变量指定：

- `CHROME_PATH`：Chrome/Chromium 可执行文件路径；未设置时尝试常见安装位置。
- `APP_URL`：已有环境地址；默认为 `http://127.0.0.1:5173/`，不可达时自动启动本地 Vite。

也可不经 npm 直接运行：`node e2e/run-e2e.mjs`、`node e2e/run-large-e2e.mjs`（需 Node.js 20.19+）。脚本会自动启动临时 dev server，并在结束后关闭（含失败场景）。

生产产物验证：`VITE_E2E=1 npm run build` 后 `npm run preview`，再以 `APP_URL=http://127.0.0.1:4173/` 运行 E2E。`__cd` 调试钩子仅在 DEV 或带 `VITE_E2E=1` 构建时开启，普通生产构建不暴露内部实例。

E2E 覆盖：双屏加载、统计口径、页眉页脚默认过滤与开关纳入、页眉差异阻止自动接受、批量接受跳过页眉页脚、移动段落抵消、表格短数值配对、格式差异、导航滚动、接受右侧、格式差异拒绝自动接受、差异报告导出、DOCX 导出；点击差异段落后的另一侧联动定位、两侧差异卡片内容与关闭、无差异段落不出卡片；修订场景按最终稿比对、修订/批注提示、修订单侧接受、导出清理 `w:ins`/`w:del` 并保留批注；窄屏单窗格与标签切换、状态保持、键盘导航与 `aria-live`、中英界面切换。压测脚本覆盖约 880 段落文档的加载、比对、导航与耗时预算。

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
- `huge-old.docx` / `huge-new.docx`：125 条款 × 40 段落 + 12 行表格（约 5160 段落、200 页级），用于大文档压测上限验证。
- `generate_complex_fixtures.py` / `generate_revision_fixtures.py` / `generate_large_fixtures.py`：重新生成样例的脚本（需要 Python 3、`python-docx`、`Pillow`）。

## 测试与回归现状

- 单元测试：87 项（条款切分、配对、行内 diff、忽略规则、批量/单条接受、格式签名扩展、引擎、修订识别与清理、大文档性能、点击定位与卡片分段、i18n 词典与插值）。
- E2E：54 项检查（复杂样例 + 修订/批注样例 + 点击联动/差异卡片 + 窄屏/语言切换），覆盖从加载、单条/批量操作到导出的主链路；大文档压测两档各 7 项（`npm run e2e:large` 约 3.8 秒、`npm run e2e:huge` 约 7 秒），差异统计与样例改动精确一致（`large` 81/4/5、`huge` 501/12/16）。

## 目录结构

```
src/
  main.ts              # 入口：引入样式并挂载应用外壳
  index.ts             # 公共入口：导出 mountApp 与类型（无副作用、不引入样式）
  styles.css           # 应用样式，全部选择器作用域在 .app 下
  page.css             # 独立页面脚手架（html/body/#root），宿主可替换
  i18n.ts              # 中英词典、插值与语言持久化；createI18n() 工厂 + 默认实例
  i18nMessage.ts       # 状态消息描述符（切换语言时按新语言重渲染）
  app/
    app.ts             # mountApp(root, options?)：装配各工厂、订阅状态、暴露调试钩子、返回 destroy()
    context.ts         # AppContext：state/runtime/i18n/hooks/subscribe/notify 注入
    shell.ts           # 顶栏/工具栏/详情栏/状态栏 DOM 与 render()
    pane.ts            # 单侧窗格 DOM 与编辑器生命周期（动态 import 编辑器）
    editor.ts          # createDocxEditor 封装：attach、就绪判定、销毁、语言切换
    actions.ts         # 打开/导出/比对/导航/接受/保留/点击联动
    state.ts           # createStore()：可变状态 + runtime 簿记 + subscribe/notify
    derive.ts          # 纯派生：当前差异、标签、滚动锚点
    cards.ts           # 差异卡片：定位、分段、渲染
    sync.ts            # 滚动同步绑定与卡片跟随
    dom.ts             # 最小 DOM 工具（h / setText / setClass / replaceChildren）
    hooks.ts           # createHooks()：模块间回调，避免循环依赖
  diff/
    clause.ts          # 条款标题识别与分节
    pairing.ts         # 节/段落对齐（含表格结构相似度）
    wordDiff.ts        # 行内 diff、忽略规则、敏感字段
    engine.ts          # computeDiff：分组、统计、移动段落抵消
    accept.ts          # 接受右侧：文本替换与结构编辑
    highlight.ts       # 编辑器高亮集合
    locate.ts          # blockId → 差异序号（点击定位）
    segments.ts        # 卡片文本分段：改动片段与敏感字段标记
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

## 嵌入到宿主前端项目

应用不依赖任何前端框架，样式全部作用域在 `.app` 下，状态与 i18n 都是工厂函数，因此同一页面可以挂载多个实例。

```ts
import './styles.css';
import { mountApp } from './app/app';

const app = mountApp(document.getElementById('contract-diff')!, {
  lang: 'zh', // 可选：指定初始语言，缺省读取已持久化的语言
  persistLang: false, // 可选：宿主自行管理语言时不写 localStorage
});

// 卸载：销毁两侧编辑器、监听与定时器，并移除 DOM
app.destroy();
```

- 容器需要有确定高度（`.app` 使用 `height: 100%`），否则双屏区域不会撑开。
- `src/page.css` 只是独立页面的 `html/body/#root` 脚手架，宿主可忽略或用宿主自己的全局样式替代。
- 运行时依赖只有 `@docx-editor.dev/core`、`diff`、`string-similarity-js`；编辑器核心仍在首次载入文档时动态加载。

## 在其他项目中引用本项目源码

本项目未发布到 npm，其他项目以源码方式引用。公共入口是 `src/index.ts`：只导出 `mountApp` 与类型（`AppOptions` / `AppInstance` / `Lang`），无副作用、不引入样式，依赖图里也不含 `*.test.ts`。

### 三种引用方式

| 方式 | 做法 | 适用 |
| --- | --- | --- |
| git submodule（推荐） | `git submodule add <repo-url> vendor/contract-diff` | 需要跟随上游修复 |
| 拷贝 `src/` | 拷到宿主 `src/vendor/contract-diff/`，可删掉 `*.test.ts` | 一次性集成、还要改代码 |
| tsconfig paths | 仓库并列放置，宿主 `tsconfig.json` 加 `"paths": { "@contract-diff/*": ["../contract-diff-editor/src/*"] }` | 两个仓库同机开发 |

宿主自行安装运行时依赖（版本与本项目对齐）：

```bash
npm i @docx-editor.dev/core@^2.42.1 diff@^9.0.0 string-similarity-js@^2.1.4
```

宿主用法（路径按实际引用方式替换）：

```ts
import '@contract-diff/styles.css';
import { mountApp } from '@contract-diff/index';

const app = mountApp(document.getElementById('contract-diff')!, { persistLang: false });
// 卸载：app.destroy();
```

### 宿主必须满足的条件

| 项 | 要求 |
| --- | --- |
| 打包器 | 需编译 TS 源码，支持 `.css` 导入、动态 `import()` 与 package `exports` 子路径（core 用到 `/store`、`/editor`、`/automation`、`/styles/editor.css`）；Vite 开箱可用 |
| `import.meta.env` | `src/app/app.ts` 读取 `import.meta.env.DEV` 与 `VITE_E2E`；非 Vite 宿主需用 DefinePlugin 之类注入 `import.meta.env`，否则该行运行时报错 |
| 类型 | 源码按 `strict` 编写；`src/vite-env.d.ts` 引用 `vite/client`，随源码一起引用即可 |
| 容器 | 挂载容器要有确定高度 |
| 样式 | 宿主显式引入 `src/styles.css`（全部作用域在 `.app` 下），`src/page.css` 可选 |
| 测试文件 | `*.test.ts` 依赖 vitest 与 `samples/`，宿主不要编译它们（入口依赖图不含测试） |
| 体积 | 编辑器核心约 5.9 MB 仍在首次载入文档时动态加载，宿主需保留代码分割 |

## 实现边界与已知限制

- 仅支持 `.docx`；不支持 `.doc`、PDF、协同编辑、AI 语义比对或外部比对 API。
- 默认只比对正文（`/word/document.xml`）中的段落，包括表格单元格；勾选“比较页眉页脚”后可把页眉、页脚纳入比对，但**页眉/页脚差异不支持自动接受**（单条与批量接受都会阻止/跳过，需在 Word 中手动调整）；脚注、文本框始终不参与比对。
- 段落移动以“删除 + 新增文本相同则抵消”的方式处理，不会显示“移动”标记；若移动同时改了格式，则仍会作为独立差异出现。
- 格式检测基于段落样式、段落级直接格式与 run 直接格式；样式继承、主题字体/主题色解析、制表位、边框底纹等仍未纳入，也不是像素级格式比对。
- 仅格式差异会在详情栏提示，但**不支持自动接受**（单条与批量接受都会跳过），需在 Word 中手动调整。
- 接受新增/删除等结构改动后，会保存左文档并重新解析以重建格式索引（先剥离修订包装），因此批量接受后仅格式差异仍可检测；重建失败时本次会话暂停格式检测，重载左文档可恢复。文本级接受不触发重建。
- 忽略日期规则会隐藏日期变化（按规则设计）。
- 修订文档以最终稿文本比对，**不展示左右两侧的修订痕迹**；批注仅在窗格计数，不参与比对。
- 修订计数按 OOXML 修订标记去重统计，可能与 Word 状态栏的“修订数”略有差异。
- 导出清理覆盖正文、页眉页脚、脚注尾注与批注中的文本/格式修订；段落标记、表格行/单元格等**结构性修订只移除标记**（不会合并段落或删除行），导出提示会给出数量，需在 Word 中确认。
- 大文档对齐先按条款切节、节内做 DP（上限 40000 单元），超出后退化为贪婪对齐，仅在缺少条款标题的超长节出现；`large`（约 880 段落）加载 + 比对约 3.8 秒、`huge`（约 5160 段落）约 7 秒（开发模式实测，预算分别为 120 秒 / 240 秒），差异统计与样例改动精确一致。
- 条款标题识别只认「第X条/章/节 + 标题」；标题号后紧跟子项编号（如「第4条第7款」「第4条（一）」「第4条 1、」）或含句子标点、超长的段落按正文处理并归入所属条款节内比对。
- 表格单元格按「部件 + 行/列/段坐标」配对，忽略会随前文增删而偏移的表索引，因此短数值仍能识别为修改；同一文档中坐标相同的两张表可能因此相互配对（由相邻段落的顺序约束降低误配）。
- 首屏只加载应用外壳、diff 引擎与 i18n（约 127 KB JS，gzip 约 48 KB）；`docx-editor` 核心（约 5.9 MB，gzip 约 1.8 MB）与编辑器样式在首次载入文档时才异步载入。该核心因内部模块初始化顺序要求保持单 chunk，不能进一步拆分。
- 切换语言会触发重新比对；状态提示保存在消息描述符中，切换后按新语言重新渲染，不回退为初始提示。
- 窄屏下一次只显示一侧窗格；差异导航与接受/保留操作作用于当前可见窗格。
- 差异卡片按段落位置就近停靠（优先段落下方，空间不足时放到上方），随滚动与窗口尺寸实时跟随；点 × 或点击无差异段落不会误触发。点击判定取指针下的段落，因此拖选文本也会触发联动。
