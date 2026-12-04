# 合同差异性比对编辑器 · 方案 A 完整实施规划

## 一、方案 A 定义与核心判断

**方案 A**：用直接操作 OOXML 的浏览器端编辑器库承载双屏文档的渲染与编辑，差异逻辑和合同语义层由应用自研。文档不经过“转 HTML 再转回”的中间格式，编辑结果直接写回 .docx。

**核心结论**：方案 A 的落地载体是 `@docx-editor.dev/react`（或 Vue 适配器）+ `@emergence-engineering/prosemirror-multi-editor-diff`。前者负责 DOCX 的保真解析、渲染和编辑，后者负责双屏节点配对、词级 diff、Spacer 占位对齐和滚动同步。`docx-editor` 底层是 ProseMirror，这意味着 multi-editor-diff 插件可以直接叠加在其文档模型上，这是方案 A 成立的技术前提。

**关键约束**：`docx-editor` 的**修订追踪（Track Changes）和批注功能需要 EigenPal Pro License**。基础编辑器（加载、渲染、编辑、保存 DOCX）是开源可用的，但“在双屏内接受/拒绝修订”属于 Pro 包能力。第一版需要明确：是采购 Pro License，还是用自研的差异接受逻辑绕过 Pro 包。

**第一版边界**：只处理 .docx，不做 .doc，不做 PDF，不做协同编辑，不做 AI 语义比对。


## 二、技术栈

| 层 | 选型 | 角色 | 许可/状态 |
|---|---|---|---|
| DOCX 编辑器 | `@docx-editor.dev/react` + `@docx-editor.dev/core` | 浏览器内解析、渲染、编辑、保存 DOCX，保留未触碰的 OOXML 部件 | 开源核心 + Pro 扩展 |
| 双屏 diff 插件 | `@emergence-engineering/prosemirror-multi-editor-diff` | 节点配对、词级 diff 高亮、Spacer 占位对齐、滚动同步 | MIT |
| 前端框架 | React 18+ | `docx-editor` 的 React 适配器直接可用 | 成熟 |
| 构建 | Vite | 开发与打包 | 成熟 |
| 合同语义层 | 自研（TypeScript） | 条款 ID 匹配、敏感字段规则、差异导航、接受/拒绝操作编排 | 需开发 |
| 测试 | Vitest + Playwright | 单元测试 + 真实合同回归 | 成熟 |
| 图片处理 | 依赖 `docx-editor` 的 OOXML 保真 | PNG/JPEG/GIF/SVG 渲染；TIFF/EMF/WMF 占位符但字节保留 | 需实测验证 |

**关键选型依据**：

`docx-editor` 的核心承诺是“DOCX 进、DOCX 出，保留未触碰内容和不受支持的 OOXML”。它对图片的处理策略是：可渲染格式正常显示，冷门格式显示占位符但**原始字节在保存时逐字节写回**。这解决了你之前最关心的两个问题：格式不丢、图片不丢。

`prosemirror-multi-editor-diff` 的工作机制是：扫描两个编辑器中可 diff 的节点类型（默认 heading 和 paragraph），提取文本内容后做序列对齐配对，配对节点之后插入 Spacer widget decoration 动态补偿高度差，滚动同步通过 `stateHolder.scrollChanged` 实现。这些正是合同双屏对比最核心的交互基础。


## 三、系统架构

```
┌─────────────────────────────────────────────────────────┐
│                       UI 层                              │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐  │
│  │ 左屏          │  │ 导航栏        │  │ 右屏          │  │
│  │ docx-editor   │  │ 差异计数      │  │ docx-editor   │  │
│  │ (旧版 DOCX)   │  │ 上/下跳转     │  │ (新版 DOCX)   │  │
│  └──────────────┘  └──────────────┘  └──────────────┘  │
│  接受/拒绝按钮 · 忽略规则开关 · 导出报告                    │
└─────────────────────────────────────────────────────────┘
                           │
┌─────────────────────────────────────────────────────────┐
│                合同语义层（自研）                         │
│  · 条款 ID 匹配（优先 clauseId，兜底位置配对）            │
│  · 敏感字段强制高亮（金额/百分比/期限，不可忽略）          │
│  · 接受/拒绝命令编排 + 滚动位置锚定                       │
│  · 忽略规则开关（空白/格式可忽略，金额不可忽略）           │
└─────────────────────────────────────────────────────────┘
                           │
┌─────────────────────────────────────────────────────────┐
│         prosemirror-multi-editor-diff 插件                │
│  · 节点配对（序列对齐 + 字符串相似度）                    │
│  · 词级 diff 高亮（红删绿增）                             │
│  · Spacer 占位对齐（ResizeObserver 动态计算）             │
│  · 滚动同步（scrollChanged）                              │
└─────────────────────────────────────────────────────────┘
                           │
┌─────────────────────────────────────────────────────────┐
│              docx-editor 核心引擎                         │
│  · OOXML 解析 → ProseMirror 文档模型 → 渲染               │
│  · 编辑操作 → OOXML 序列化 → .docx 导出                   │
│  · 未触碰 OOXML 部件逐字节保留                            │
│  · 图片：可渲染格式正常显示，冷门格式占位符+字节保留        │
└─────────────────────────────────────────────────────────┘
```

**与之前规划的关键差异**：不再需要 `word-extract` 做“提取→中间模型”的转换。`docx-editor` 本身就是 OOXML 的原生编辑器，ProseMirror 文档模型是它的内部表示，而不是一个经过有损转换的中间层。


## 四、核心模块设计

### 4.1 条款 ID 匹配层（自研）

`docx-editor` 的 ProseMirror 文档模型暴露了段落和标题节点。合同语义层需要在加载 DOCX 后，遍历文档结构，为“第X条”或标题层级节点生成 `clauseId`，存入节点的自定义属性或旁路索引。

对比时：
1. 两侧文档先按 `clauseId` 配对。匹配上的条款，无论位置如何变化，都并排显示。
2. `clauseId` 匹配不上的节点，交给 `prosemirror-multi-editor-diff` 的默认序列对齐逻辑兜底。
3. 标题缺失时，用首句内容指纹（hash）生成兜底 ID。

**实现约束**：`docx-editor` 的 schema 是否允许添加自定义节点属性，需要验证。如果不允许，条款 ID 需要维护在一个旁路 Map 中（节点位置 → clauseId），但节点位置在编辑后会变化，维护成本更高。这是阶段一需要确认的技术点。

### 4.2 敏感字段强制高亮（自研）

在 multi-editor-diff 的词级 diff 结果之上，叠加一层正则过滤：

| 字段 | 正则 | 可被忽略规则覆盖 |
|---|---|---|
| 金额 | `\d[\d,]*\.?\d*` | ❌ |
| 百分比 | `\d+(\.\d+)?%` | ❌ |
| 期限 | `\d+\s*(天|日|月|年)` | ❌ |
| 日期 | 多种格式 | ✅ |
| 公司名 | 用户配置 | ✅ |

当用户勾选“忽略全半角”时，金额 `100,000` 和 `100000` 的差异**仍然高亮**。

### 4.3 接受/拒绝闭环

这是方案 A 里需要明确的分叉点：

**如果采购 EigenPal Pro License**：使用 `docx-editor` 内置的修订追踪和 `useReview().accept(item)` / `reject(item)`。优势是修订标记与 Word 原生兼容，接受后文档状态正确。劣势是产生许可费用。

**如果不采购 Pro License（自研方案）**：接受/拒绝操作不走 Word 原生修订标记，而是：
1. 用户点击差异块的“接受右侧”。
2. 从右侧 ProseMirror 文档中提取对应 clauseId 范围的节点内容。
3. 通过 ProseMirror transaction 替换左侧文档中对应范围的内容。
4. 触发 multi-editor-diff 重新配对。
5. 滚动回原 clauseId 位置。

自研方案的导出结果**没有 Word 原生修订痕迹**，是一份“已合并差异的干净文档”。如果用户需要保留修订痕迹给第三方审阅，需要 Pro License 或改用 Docxodus 生成 redline。

**建议**：第一版用自研方案验证核心流程，Pro License 作为商业化后的可选升级。

### 4.4 差异高亮分层

沿用之前的视觉方案：块级浅色背景（新增/删除/修改），行内深色字符高亮，格式变更用蓝色细线。`prosemirror-multi-editor-diff` 默认对配对节点做词级 diff，新增绿、删除红。合同语义层在此基础上叠加敏感字段的强制加粗或下划线。


## 五、分阶段落地节奏

### 阶段一：技术验证与底座搭建（2-3 周）

**目标**：确认 `docx-editor` 的格式保真和图片保留承诺在真实合同上成立，双屏编辑器可运行。

| 任务 | 验收标准 |
|---|---|
| 用 5-8 份真实合同跑 `docx-editor` 往返测试（加载→不编辑→保存） | 用 Word 打开导出文件，格式、图片、表格与原文一致；记录冷门格式丢失情况 |
| 验证 `docx-editor` 的 ProseMirror schema 是否支持自定义节点属性 | 确认 clauseId 的存储方案 |
| 集成 `prosemirror-multi-editor-diff` 到两个 `docx-editor` 实例 | 双屏并排显示，滚动同步生效，diff 高亮可见 |
| 确认 `docx-editor` 开源核心与 Pro 包的边界 | 明确哪些能力需要许可，哪些可自研替代 |

**风险控制**：如果往返测试发现格式丢失严重（尤其是你关心的图片和表格），方案 A 需要重新评估。这是整个规划的前置门禁。

### 阶段二：合同语义层（2-3 周）

**目标**：条款移动后仍能正确配对，敏感字段不可忽略。

| 任务 | 产出 |
|---|---|
| clauseId 生成与匹配逻辑 | 条款顺序调整后双屏仍并排显示 |
| 敏感字段正则组 + 忽略规则开关 | 金额/期限差异强制高亮 |
| 差异导航（上一处/下一处、计数、连续改动合并） | 导航栏可用 |
| 补充含条款移动、表格嵌套的合同回归样本 | 回归测试通过 |

### 阶段三：操作闭环与导出（2 周）

**目标**：差异可接受/拒绝，可导出可用文件。

| 任务 | 产出 |
|---|---|
| 接受左版/接受右版命令（自研 transaction 方案） | 差异块可操作，主文档更新 |
| 接受后滚动位置锚定（clauseId 而非像素） | 操作后不丢失位置 |
| 导出合并后的 .docx（无修订痕迹） | 文件可在 Word 中正常打开，格式保留 |
| 可选：接入 EigenPal Pro 的修订追踪 | 如需原生修订痕迹，采购并集成 |


## 六、风险与应对

| 风险 | 影响 | 应对 |
|---|---|---|
| `docx-editor` 往返测试格式丢失 | 方案 A 根基不成立 | 阶段一即做 5-8 份真实合同验证；失败则回退评估 Docxodus 的只读审阅+redline 路线 |
| Pro License 费用与自研成本权衡 | 商业决策 | 第一版自研接受/拒绝，验证核心价值后再决定是否采购 |
| 冷门图片格式（TIFF/EMF/WMF）显示占位符 | 用户看不到图片内容 | 文件本身不丢；UI 明确标注“此格式不支持预览，原图已保留” |
| `docx-editor` 的 ProseMirror schema 不允许自定义属性 | clauseId 需走旁路 Map | 阶段一确认；旁路方案增加维护复杂度但可行 |
| multi-editor-diff 对表格内文本的 diff 粒度 | 表格差异高亮不精确 | 该插件默认处理 heading 和 paragraph；表格单元格可能需要扩展 diffableNodeTypes 或单独处理 |
| 长合同（200页+）性能 | 全量 diff 卡顿 | 惰性比对：首屏只处理可视区附近节点；或按章节分段 |


## 七、明确不做的事

- 第一版不碰 PDF、.doc（旧版 Word 格式）
- 不做协同编辑
- 不做 AI 语义比对
- 不做三向对比
- 不调用外部文档对比 API
- 不承诺“HTML 报告带 Word 原生修订痕迹”（如果走自研接受/拒绝路线）


## 八、与之前方案的对比总结

| 维度 | 方案 A（本规划） | 路线 B（已否定） | 双 WPS 变体 |
|---|---|---|---|
| 格式保真 | 依赖 `docx-editor` 的 OOXML 原生编辑，需实测验证 | 有损转换，已否定 | WPS 原生保证 |
| 图片保留 | 冷门格式占位符+字节保留 | 转换层可能丢失 | WPS 原生保证 |
| 差异层实现 | ProseMirror 插件直接叠加，文档模型可访问 | 中间模型上可做但格式不可信 | iframe 黑盒外硬拼，难度高 |
| 接受/拒绝 | 自研 transaction 或 Pro License | 可做但格式不可信 | 需在 WPS 外部拼凑，API 边界不确定 |
| 成本 | 开源核心 + 可选 Pro License | 低 | WPS 365 席位费 |

**一句话**：方案 A 用 `docx-editor` 换格式保真，用 `prosemirror-multi-editor-diff` 换双屏交互底座，用自研合同语义层补合同专属能力。阶段一的往返测试是整个方案的前置门禁——如果格式保真不达标，后续所有设计都建立在不可靠的基础上。


## 九、当前进度与后续优化

### 9.1 已完成（截至 2026-12）

| 批次 | 内容 | 状态 |
|---|---|---|
| P0 | 修订/批注按最终稿比对、导出清理 `w:ins`/`w:del`、大文档压测 | 已提交 `bf5289d` |
| P1 | 批量接受/全部保留、格式检测扩展（颜色/高亮/上下标/段落级格式） | 已提交 `084c699` |
| P2 | 首屏懒加载拆分、中英双语、移动端单屏、E2E 与文档更新 | 已提交 `186d6a4` |
| V3 增强 | 移动端滚动保持/骨架屏、状态提示 i18n 连贯、键盘与 `aria-live`、差异报告导出（HTML）、页眉页脚可选比对、结构接受后格式索引重建、首屏体积预算与 CI、200 页级样例与对齐质量修复 | 已实施（待提交） |
| 点击联动 | 点击任一侧差异段落 → 另一侧滚动定位并聚焦高亮，两侧各自就地弹出差异卡片（改动片段、敏感字段、无对应段落提示） | 已实施（待提交） |

当前指标：首屏静态闭包约 124 KiB（gzip 约 47 KiB，入口 + `modulepreload`），`docx-editor`（约 5.9 MB）保持动态加载并由预算脚本守护；87 项单元测试、54 项 E2E 全部通过；大文档压测两档均与样例改动精确一致（`large` 879 段 81/4/5，约 3.8 秒；`huge` 5164 段 501/12/16，约 7 秒，均为 dev 实测）。CI 覆盖类型检查、单元测试、构建预算与系统 Chrome E2E。

### 9.2 未完成与后续优化

#### A. 交付收尾（高优先级）

| 事项 | 内容 | 验收标准 |
|---|---|---|
| 提交 P2 | 提交 i18n、懒加载、移动端、E2E 与 README 变更 | 工作区干净，提交说明覆盖三项能力 |
| 生产产物 E2E | `scripts\run.bat preview` 启动 4173，`APP_URL` 指向该地址跑 E2E | 33 项通过，无 chunk 404，异步 CSS 正常加载 |
| 真机移动端冒烟 | iOS Safari / Android Chrome 走加载、导航、接受、标签切换 | 触摸滚动正常，无布局溢出，软键盘不遮挡操作区 |

#### B. 交互与展示完善（中优先级）

| 事项 | 内容 | 验收标准 |
|---|---|---|
| 差异展示增强 | 移动段落标注“移动”；可选展示左右修订痕迹；批注内容可查看并参与导航 | 对应场景有 E2E 覆盖 |

#### C. 比对能力增强（中优先级）

| 事项 | 内容 | 验收标准 |
|---|---|---|
| 格式检测扩展 | 样式继承、主题字体/主题色、制表位、边框底纹；仅格式差异支持自动接受（写回 run 格式） | 仅格式样例可在工具内闭环，无需回 Word 手动调整 |
| 结构修订完整接受 | 段落标记修订的真正合并、表格行/列删除；当前仅移除标记不合并 | 导出结果与 Word“接受所有修订”一致 |
| 脚注/文本框纳入比对 | 在页眉页脚开关之后，把脚注、尾注与文本框纳入可选比对；需要按部件扩展 blockId 分类与导航 | 开关开启后计数与导航正确 |

#### D. 性能与工程化（低-中优先级）

| 事项 | 内容 | 验收标准 |
|---|---|---|
| 比对异步化 | diff 移入 Web Worker 或按章节分段惰性比对；超长无标题节（DP 单元超 40000）用带状 DP 替代贪婪对齐 | 大文档比对期间主线程不卡顿，删除/新增段落不引发级联误配 |
| 运行时监控 | 生产构建接入前端错误上报（Sentry 或自有端点），覆盖编辑器加载、比对、导出失败 | 线上异常可在监控端检索定位 |

### 9.3 暂不计划（沿用第一版边界）

PDF / `.doc`、协同编辑、AI 语义比对、三向对比、外部比对 API；Pro License 仅在明确需要 Word 原生修订痕迹时再评估。

## 十、Vue 3 迁移（dev-vue3 分支）

**状态**：代码迁移完成并通过全部验证，待在 `dev-vue3` 分支上评审后合并回 `master`。

| 项目 | 决策与结果 |
|---|---|
| 适配器 | 官方 `@docx-editor.dev/vue@2.42.1`（`DocxEditor.Root/Viewport/Content` + `useDocxEditor`），与 core 版本对齐 |
| 入口 | `main.ts` 创建 Vue 应用；`App.vue` 用 Composition API 复刻原 React 逻辑（状态、导航、接受/保留、导出、i18n、移动端） |
| 编辑器窗格 | `PaneEditor.vue` 动态 `import()` 保持懒加载；`EditorBridge.vue` 仅上抛非空实例（卸载不置空，由 `openFile` 显式重置，避免钥匙切换时的竞态） |
| 类型检查 | `vue-tsc` 不支持 TypeScript 7，分支固定 TypeScript 5.9；`npm run build/typecheck` 改用 `vue-tsc --noEmit` |
| 首屏 | 初始 JS 约 127 KB（gzip 约 48 KB），`docx-editor` 约 5.9 MB 仍为异步 chunk |
| 验证 | vue-tsc 通过；65 项单测通过；开发模式 E2E 33/33、大文档 7/7；`VITE_E2E=1` 生产构建 + preview 下 E2E 33/33 |
| 已知差异 | 调试钩子 `__cd` 仅在 DEV 或 `VITE_E2E=1` 构建开启；React 依赖与 `@docx-editor.dev/react` 已移除 |

**回滚方式**：`master` 分支保持 React 实现不变；`dev-vue3` 验证不通过时直接切换回 `master` 即可。
## 十一、去框架化（dev-js 分支）

**状态**：从 `dev-vue3` 派生，已移除 Vue 与官方 Vue 适配器，改用原生 TypeScript 直接驱动 DOM 与 `@docx-editor.dev/core`；`tsc --noEmit`、87 项单测、E2E 54 项、大文档两档 7/7 全部通过。已在 `dev-js` 提交（`8497c1b`），未推送。

| 项目 | 决策与结果 |
|---|---|
| 依赖 | 移除 `vue`、`@vitejs/plugin-vue`、`@docx-editor.dev/vue`、`vue-tsc`；只保留 `@docx-editor.dev/core` |
| 状态管理 | `src/app/state.ts`：`state`（渲染用可变状态）+ `runtime`（不参与渲染的簿记）+ `subscribe/notify`；每次变更显式 `notify()` 触发重渲染 |
| 渲染 | `src/app/shell.ts`、`pane.ts`、`cards.ts` 各自持有 DOM 节点，`render()` 只在值变化时写 DOM（`setText`/`setClass`/`setDisabled`/`replaceChildren`），文本一律走 `textContent` |
| 编辑器挂载 | `src/app/editor.ts` 封装 `createDocxEditor({ document, mode:'edit', zoomMode:'auto', locale, author })` + `attach()`；就绪判定沿用适配器做法（`snapshot().isOpening` 为假立即就绪，否则等一次 `change`）；换文档时 `detach()` + `destroy()` 后重建 |
| 视口 DOM | core 通过 `.docx-editor__scroll-container` 查找滚动容器，因此窗格自行渲染滚动容器（`docx-editor docx-editor-one-surface docx-editor-one-surface__viewport docx-editor__scroll-container`）与挂载点（`.docx-content-mount > .docx-paginated-surface`） |
| 懒加载 | `pane.ts` 内 `import('./editor')` 保持 core 与编辑器样式在异步 chunk，`scripts/check-bundle-budget.mjs` 的预算约束不变 |
| 模块解耦 | `src/app/hooks.ts` 保存跨模块回调（编辑器就绪/变更/窗格布局/载入文档），避免 `actions` ↔ `pane` 循环依赖 |
| 类型检查 | `npm run typecheck` / `build` 改为 `tsc --noEmit`；`vite.config.ts` 去掉 `vue()` 插件与 `vue-vendor` 分组 |
| 验证 | `tsc --noEmit` 通过；87 项单测通过；开发模式 E2E 54/54、大文档 7/7、200 页级 7/7，无控制台错误 |
| 部署 | 脚本、Dockerfile、nginx 配置与框架无关，无需改动；`.dockerignore` 移除 `scripts`（既有缺陷：`npm run build` 需要 `scripts/check-bundle-budget.mjs`，此前镜像构建会在这一步失败）；CI 触发分支加入 `dev-js` |
| 已知差异 | 官方适配器自带的弹窗挂载点（超链接/书签/修订标记等）、Ctrl+± 缩放快捷键、剪贴板拒绝提示与拖拽插图未接入，需要时再自行注册；`package-lock.json` 已离线同步（`npm install --package-lock-only --offline`），`node_modules` 中残留的 Vue 包需在有网络环境执行 `npm install`/`npm ci` 后清理 |

**回滚方式**：`dev-vue3` 分支保留完整的 Vue 实现，验证不通过时切回 `dev-vue3` 即可。

## 十二、可嵌入化改造（dev-js 分支）

**状态**：为把应用嵌入宿主前端页面，样式作用域化、状态与 i18n 改为工厂函数、清理无用依赖；`tsc --noEmit`、87 项单测、E2E 54/54、大文档两档 7/7 全部通过。未提交、未推送。

| 项目 | 决策与结果 |
|---|---|
| 样式作用域 | `src/styles.css` 全部选择器收敛到 `.app` 下（`html/body/#root`、`body` 页面级规则拆到 `src/page.css`），`skeleton-shimmer` 改名为 `cd-skeleton-shimmer` 避免与宿主撞名，`.app` 高度由 `100vh` 改为 `100%`（由容器决定） |
| 多实例 | `createI18n(options)`、`createStore(lang)`、`createHooks()`、`createScrollSync(ctx)`、`createActions(ctx, sync)`、`createPaneHost(ctx)`、`createCards(ctx)`、`createShell(ctx, handlers)` 全部改为工厂；`src/app/context.ts` 的 `AppContext` 统一注入 `state`/`runtime`/`i18n`/`hooks`/`subscribe`/`notify`，模块不再引用单例 |
| 挂载 API | `mountApp(root, { lang?, persistLang? })` 返回 `{ destroy() }`；`destroy()` 依次退订语言与渲染、销毁两侧编辑器、释放 actions/cards/sync 定时器与监听并移除 DOM |
| 公共入口 | 新增 `src/index.ts`，只导出 `mountApp` 与 `AppOptions`/`AppInstance`/`Lang`，无副作用、不引入样式、依赖图不含测试；`main.ts` 改为从该入口导入，其他项目按 submodule / 拷贝 `src/` / tsconfig paths 三种方式引用，README 记录宿主约束（打包器、`import.meta.env`、容器高度、样式、依赖版本） |
| 语言持久化 | `persistLang: false` 时不写 `localStorage`（宿主自行管理语言） |
| 依赖清理 | `package.json` 移除 `pdf-lib`、`yjs`（core 的可选 peer，源码与 core 产物均无引用）；lockfile 离线同步后两者仅以 `optional`/`peer` 形式保留在 `@docx-editor.dev/core` 的 peer 记录中 |
| 验证 | `tsc --noEmit` 通过；87 项单测通过；开发模式 E2E 54/54、大文档 7/7、200 页级 7/7，无控制台错误 |

**宿主接入要求**：容器需有确定高度并引入 `src/styles.css`（或 `src/page.css` + `src/styles.css`）；单页可同时挂载多个实例，`destroy()` 后可重新挂载。

## 十三、相似度与服务端比对接口（dev-js 分支）

**状态**：工具栏新增字符级相似度；新增单进程 Node 服务托管 `dist/` 与比对接口（提交任务 → 轮询结果）。`tsc --noEmit`、98 项单测、浏览器 E2E 54/54、大文档两档 7/7、接口 E2E 29/29 全部通过。未提交、未推送。

| 项目 | 决策与结果 |
|---|---|
| 相似度口径 | 字符级：`ratio = 1 − (左侧变更字符 + 右侧变更字符) / (左侧总字符 + 右侧总字符)`，钳制到 `[0,1]`，两侧都为空时为 1；只统计保留下来（未被忽略规则过滤）的变更区间，因此仅格式差异与已抵消的移动段落不拉低比例 |
| 相似度落点 | `src/diff/similarity.ts`（`computeSimilarity` / `formatSimilarity`）；`state.similarity` 参与工具栏 chip 与差异报告摘要 |
| 服务形态 | 单进程：Node 原生 `http` 同时托管 `dist/` 静态产物（SPA 回退、哈希资源长缓存）与 `/api`；不使用 nginx |
| 直接运行 TS | `server/ts-resolve.mjs` 通过 `module.register` 注册解析钩子，为无扩展名的相对导入补 `.ts`，因此服务端复用 `src/` 源码而无需构建；要求 Node ≥ 22.18 |
| 无头读取段落 | `src/docx/paragraphs.ts` 用 `openHeadlessDocument` 读取正文/页眉/页脚段落，blockId 与 `format.ts` 对齐；修订容器按最终稿处理（保留 `ins`/`moveTo`，丢弃 `del`/`moveFrom` 与 `delText`），与浏览器 `acceptedText` 口径一致 |
| 修订策略对齐 | 任一侧含修订时 `formatDetectionPaused=true`，跳过格式比对（修订包装会移动格式 blockId 的结构路径），与浏览器一致 |
| 任务存储 | `TASKS_DIR`（默认 `./tasks`）下每个任务一个目录：`request.json`、`left.docx`、`right.docx`、`status.json`、`result.json`；写入走临时文件 + rename |
| 队列 | 串行 FIFO，一次只跑一个任务；启动时把遗留的 `queued`/`running` 任务标记为 `failed`（服务重启导致中断） |
| 接口 | `POST /api/tasks`（multipart：`left`、`right`、可选 `rules` JSON、可选 `includeHeadersFooters`）、`GET /api/tasks/:id`、`GET /api/tasks/:id/result`、`DELETE /api/tasks/:id`、`GET /healthz` |
| 结果结构 | `taskId`/`generatedAt`/`rules`/`includeHeadersFooters`/`formatDetectionPaused`、`left`/`right`（文件名、参与比对段落数、修订数、批注数）、`similarity`、`stats`、`chunks[]`（`id`/`kind`/`scope`/`left`/`right`/`leftRanges`/`rightRanges`/`leftSensitive`/`rightSensitive`/`edits`/`sensitiveOnly`/`formatChanged`/`formatSummary`） |
| 错误码 | 400（缺文件/非 DOCX/rules 非 JSON）、404（未知任务或接口）、405（方法不符）、409（结果未就绪、删除排队或执行中的任务）、413（超过 `MAX_UPLOAD_BYTES`，默认 64 MiB）、415（非 multipart） |
| 安全 | 任务号必须是 UUID 才解析目录，路径穿越（`..`、编码 `%2F`）一律 404；无鉴权，仅面向内网调用方 |
| 部署 | Dockerfile 运行时改为 `node:22-bookworm-slim`（拷贝 `src/`、`server/`、`dist/` 与生产依赖），`deploy/nginx.conf` 随之移除；Compose 与 `docker-run` 挂载 `./tasks:/app/tasks`；`scripts/run.sh` 与 `scripts/run.bat` 新增 `serve` 模式 |
| 验证 | `tsc --noEmit` 通过；98 项单测；浏览器 E2E 54/54、大文档 7/7、200 页级 7/7；接口 E2E 29/29，且服务端统计与浏览器完全一致（complex 8/2/2/1、large 81/4/5、revision 4/0/0 且格式 0） |

**接口边界**：结果只读，不提供接受/保留与导出（这些依赖浏览器内编辑器实例）；前端保持浏览器内比对，不调用该接口。
