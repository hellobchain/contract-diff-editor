# `contract-diff-editor` 深度集成改造清单

> 面向对象：`D:\code\other`（contract-diff-editor）的维护者
> 目的：使该"合同差异比对编辑器"能被宿主工程在**范本审查**模块中深度集成
> 当前形态：纯 ESM JS（`type: module` / Vite / vitest），无框架，对外仅暴露 `mountApp(root, options)`

---

## 一、核心症结

现役 `mountApp(root, options)`（`src/app/app.js`）把整个比对应用挂进一个 `div`，`options` 仅有 `lang / persistLang / recordId`，**没有对外读写能力**。宿主要在其上叠加"风险点定位 + 点击双屏联动 + 修订痕迹 + 范本审查"，必须让编辑器从「自包含黑盒应用」演进为「可嵌入、可驱动、可查询」的组件。

**约定总原则：**

- 宿主负责「业务与规则」：范本风险清单、审查结果、风险点 → blockId 的映射。
- 编辑器负责「文档与差异」：双屏渲染、diff 计算、修订痕迹、滚动同步、段落级定位。
- 双方通过**明确的 API + 事件**通信，编辑器**不感知**任何合同风险概念。

---

## 二、改造清单（按优先级）

---

### P0-1（必须）暴露 diff 结果查询接口（读）

**为什么**：宿主做"风险点定位"，前提是知道"当前哪些段落是增/删/改、左右 blockId 映射"。这些如今是 `ctx.state` 闭包变量，外部不可达。

**改哪里**：`src/app/app.js` — `mountApp` 的返回值。

**目标 API：**

```js
const editor = mountApp(root, options);

// 新增：查询当前 diff 状态（宿主轮询或响应重建后使用）
editor.getDiffState();
/**
 * 返回
 * {
 *   chunks: Chunk[],            // 与 diff/engine 输出一致：kind ∈ modified|added|deleted
 *   groups: Group[],
 *   leftToRight: { [leftBlockId]: rightBlockId },
 *   rightToLeft: { [rightBlockId]: leftBlockId },
 *   stats: { modified, added, deleted, formatted, total, groups }
 * }
 */

// 新增：订阅编辑器关键事件
editor.on(event, fn);
```

**验收**：宿主能可靠拿到「某段落 blockId 在左/右是否属于 diff 块、其差异类型」，并且 `leftToRight` / `rightToLeft` 双向映射与 diff/engine 中 `computeDiff` 的返回一致。

---

### P0-2（必须）暴露外部驱动的定位命令（写）

**为什么**：宿主要点"某个风险点 → 双屏同时滚动并高亮到对应条款段落"。编辑器现有 `scrollSync` 仅做**滚动联动**，没有「跳到指定 blockId」的命令。

**改哪里**：`src/diff/scrollSync.js`（滚动定位）、`src/app/pane.js` / `src/app/editor.js`（找 DOM、加高亮）。
`src/diff/locate.js` 现仅有 `findChunkIndexByBlockId`（在 chunks 中索引），需在 DOM 层补「定位 + 高亮」。

**目标 API：**

```js
// 新增：定位 + 双屏高亮到某段落
editor.locateByBlockId(blockId, { side = 'left' })
/**
 * 行为
 *  - 通过 leftToRight/rightToLeft 解析对侧 blockId
 *  - 左右滚动容器 scrollTo 到目标段落
 *  - 目标段落叠加暂态高亮 class（如 .cd-locate-flash，约 1.2s 后移除）
 *  - 同时 emit('locate', { leftBlockId, rightBlockId, side })
 */
```

**验收**：宿主传入任意一侧 blockId，双屏同步定位且高亮可见；目标段落无 diff 也能正常定位（滚动到该段即可）。

---

### P0-3（必须）容器无侵入挂载

**为什么**：`mountApp` 现用 `root.replaceChildren(shell.root)` 接管整个容器，会清空宿主挂载点内的其它内容。范本审查页面中挂载点通常处于 Element UI 组件树内部，不应破坏容器。

**改哪里**：`src/app/app.js` — 挂载逻辑。

**目标行为：**

- 挂载时创建**独立子节点**追加到 root，不 `replaceChildren` 清空 root。
- 提供 `editor.mount(root)` 显式挂载，区别于 `mountApp`（保留向后兼容，`mountApp` 内部仍调用 `editor.mount`）。
- 提供 `editor.destroy()` 完整清理（已有，需保证能多次调用/重复挂载不泄漏）。

**验收**：同一挂载点可被多次销毁→重建；挂载点内编辑器之外的 DOM 与事件不受影响。

---

### P1-4（强烈建议）事件总线（宿主 ↔ 编辑器双向）

**为什么**：取代"宿主轮询"，让宿主按需响应。宿主"风险点联动"需订阅 diff 完成、就绪、点击、滚动等事件。

**改哪里**：`src/app/app.js`（定义 `emit`）、各模块在关键时机调用。

**关键事件（建议命名）**

| 事件          | 时机               | 载荷                                  |
| ------------- | ------------------ | ------------------------------------- |
| `ready`       | 左右编辑器均可编辑 | `{ left, right }`                     |
| `diff`        | diff 重算完成      | `getDiffState()` 返回结构             |
| `click-block` | 用户点某段         | `{ leftBlockId, rightBlockId, side }` |
| `scroll-stop` | 滚动停止（节流后） | 对侧需同步定位时的参考                |
| `locate`      | 收到定位命令后     | `{ leftBlockId, rightBlockId, side }` |
| `destroy`     | 即将销毁           | —                                     |

**API 形状**：

```js
editor.on('diff', handler);
editor.off('diff', handler); // 可选
editor.emit('locate', data); // 供宿主反向触发，或宿主直接调 editor.locateByBlockId
```

**验收**：宿主订阅 `diff`/`ready` 后，无需轮询即可获取最新状态并触发联动；事件 handler 在 `destroy` 后不再触发。

---

### P1-5（强烈建议）样式命名空间 + 主题 CSS 变量

**为什么**：`styles.css` 注释称 scoped 到 `.app`，但需确认**无裸 `body / div / table` 等全局选择器**，且主题色不与宿主 Element UI 的 SCSS 变量冲突。

**改哪里**：`src/styles.css`、`src/page.css`。

**验收标准：**

- 编辑器根容器使用唯一前缀类（如 `.cd-app`），内部所有选择器均在该前缀下（或 scoped）。
- 颜色/字号/间距抽为 CSS 变量（`--cd-*`），由宿主可覆盖。
- 在宿主 Element UI 页面中挂载后，Modal/Table/Dialog 等宿主样式不被编辑器污染，反之亦然。

---

### P2-6（视需求，宿主覆盖层优先）支持风险标记注入

**为什么**：若宿主选择"让编辑器原生渲染风险徽标"（diff 高亮之外叠加风险级别角标），需要编辑器接受风险注记。若风险标记由宿主**自绘覆盖层**实现（推荐，保持编辑器与业务解耦），本项可跳过。

**改哪里**：`src/app/app.js` 与 `src/app/pane.js` / 段渲染。

**目标 API（仅当选做原生渲染时）：**

```js
editor.setRiskAnnotations({
  [blockId]: [{ level: 'high' | 'medium' | 'low', title: string }],
});
```

**不是必须**：默认建议宿主用自绘覆盖层，编辑器只负责 diff + 定位，风险由宿主在编辑器之上叠加。

---

## 三、宿主侧职责划分（供参照，不属本次改造）

| 能力                                | 归属                                                   |
| ----------------------------------- | ------------------------------------------------------ |
| 双屏 diff 渲染                      | 编辑器                                                 |
| 修订痕迹（track changes）生成/展示  | 编辑器                                                 |
| 滚动联动                            | 编辑器                                                 |
| 通用"跳转定位段"                    | 编辑器（P0-2）                                         |
| 范本风险清单 / 审查规则命中的段落   | 宿主（复用现有审查规则，如 reviewV2 `checklist_hits`） |
| 「风险点 blockId → 双屏定位」映射桥 | 宿主                                                   |
| 风险角标/清单浮层渲染               | 宿主（覆盖层优先）                                     |

---

## 四、验收总检（提交前自查）

- [ ] `getDiffState()` 返回块、分组、双向 blockId 映射、统计，且与 `computeDiff` 一致
- [ ] `locateByBlockId()` 双屏同步滚动 + 暂态高亮
- [ ] 挂载点可重复挂载/销毁，不泄漏、不清空容器外部内容
- [ ] `on/emit` 事件覆盖 `ready / diff / click-block`，`destroy` 后不触发
- [ ] 样式全部收敛到唯一前缀 + CSS 变量，与宿主无冲突
- [ ] 不破坏现有 `index.html` 独立运行（`npm run dev` / `npm run build` 正常）
- [ ] 向后兼容：`mountApp` 调用方式不变，新增均为可选能力

---

_由 AI 生成：基于对 `D:\code\other` 源码（mountApp、diff/engine、diff/locate、diff/scrollSync、app/pane 等）的实际核查。_
