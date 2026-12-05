# TypeScript → 纯 JavaScript 迁移计划

## Context（背景）

当前项目 `d:\code\other`（合同差异比对 Web 应用，Vite + @docx-editor.dev/core）是 TypeScript 项目，共 62 个 `.ts` 文件（含 22 个测试文件）+ 1 个 `.d.ts`。用户希望**完全移除 TypeScript**，将全部代码迁移为纯 JavaScript。

用户已确认三项决策：

1. **迁移范围**：全部 `.ts` 文件（含测试文件）
2. **类型策略**：完全移除 TS（删除类型注解、移除 `tsc`/`typecheck` 脚本和 `typescript` 依赖）
3. **服务端**：一并迁移为 `.js`（删除 `ts-resolve.mjs`/`ts-hooks.mjs`，简化启动命令）

**关键事实**：

- 项目 TS 用法很轻：无 enum、无装饰器、无 `satisfies`、无复杂泛型。主要是类型注解、简单 interface、`as`/`!` 断言、`as const`。
- 所有相对导入都是**无扩展名**的（187 处），需追加 `.js`。
- `node:` 内置模块（37 处）和 CSS 导入（`./page.css`、`./styles.css`）**不能**追加 `.js`。
- `src/diff/types.ts` 是纯类型文件（60 行全是 interface/type），迁移后变空，应删除。
- `ReturnType`/`Parameters` 是**运行时标识符**（13 处），删除类型标注后必须替换为具体值，否则 ReferenceError。

## 迁移策略

采用**混合策略**：写一个一次性 Node 脚本处理"可安全机械化的部分"（扩展名、`import type`、`as const`、`as` 断言、泛型调用），人工处理"需要判断的部分"（类型标注、`ReturnType`/`Parameters` 替换）。脚本放 `scripts/` 下，迁移完成后删除。

## 阶段 1：配置与构建链路（先改，让 JS 能跑）

### 1.1 package.json

- `build`：`tsc --noEmit && vite build && ...` → `vite build && ...`
- `server`/`start`：`node --import ./server/ts-resolve.mjs server/main.ts` → `node server/main.js`
- 删除 `typecheck` 脚本
- devDependencies 删除 `typescript`、`@types/node`
- 运行 `npm install` 更新 lock

### 1.2 vite.config.ts → vite.config.js

- 重命名，内容不变（Vite 自动检测 `.js` 配置）

### 1.3 vitest.config.ts → vitest.config.js

- 重命名
- include glob：`['src/**/*.test.ts', 'server/**/*.test.ts']` → `['src/**/*.test.js', 'server/**/*.test.js']`

### 1.4 index.html

- `<script type="module" src="/src/main.ts">` → `src="/src/main.js"`

### 1.5 删除文件

- `tsconfig.json`、`src/vite-env.d.ts`、`server/ts-resolve.mjs`、`server/ts-hooks.mjs`

### 1.6 e2e 脚本更新

- `e2e/shared.mjs:47`：`['--import', './server/ts-resolve.mjs', 'server/main.ts']` → `['server/main.js']`
- `e2e/run-api-e2e.mjs:25`：同上

## 阶段 2：机械改写脚本（scripts/migrate-to-js.mjs，一次性）

对 `src/**/*.ts`、`server/**/*.ts` 逐文件做 5 类安全变换：

1. **追加 `.js`** 到无扩展名相对导入（`from './foo'`、`import './x'`、`export ... from './y'`）。排除：`node:` 内置、`.css`/`.json`/`.mjs`/`.cjs` 结尾、已带扩展名。
2. **删除 `import type`/`export type`**：整行删除；混合导入 `import { a, type B }` → `import { a }`；多行 `import type {` 块删除。
3. **删除 `as const`**：`} as const;` → `};`、`['left','right'] as const` → `['left','right']`、`{ type: 'right' as const }` → `{ type: 'right' }`。运行时无影响。
4. **删除 `as` 断言**：`as Type`、`as unknown as Type`、`as ReturnType<...>`、`as Parameters<...>` → 删除 ` as ...` 部分。运行时无影响。
5. **删除值调用上的泛型**：`new Array<number>(m)` → `new Array(m)`、`new Set<string>(...)`、`Array.from<X>(...)` → 删除 `<...>`。

脚本**不处理**（留给阶段 3）：`: Type` 标注、`!` 断言、`interface`/`type` 声明块、非断言位置的 `ReturnType`/`Parameters`、`keyof typeof`/`Record<...>` 等类型表达式。

## 阶段 3：人工处理类型标注与风险点

### 3.1 `ReturnType`/`Parameters` 替换（必须，否则 ReferenceError）

| 文件                         | 位置                                                                            | 替换                                     |
| ---------------------------- | ------------------------------------------------------------------------------- | ---------------------------------------- |
| `src/app/app.ts:99`          | `const paneViews: Record<Side, ReturnType<typeof panes.create>> = {`            | 去掉类型标注，保留 `const paneViews = {` |
| `src/app/derive.ts:35`       | `): ReturnType<typeof storyKindOf> {`                                           | 去掉返回类型标注                         |
| `src/docx/paragraphs.ts:110` | `let opened: ReturnType<typeof openHeadlessDocument>;`                          | `let opened;`                            |
| `src/app/save.test.ts:50`    | `let actions: ReturnType<typeof createActions>;`                                | `let actions;`                           |
| `server/records.test.ts:25`  | `function input(overrides: Partial<Parameters<RecordStore['create']>[0]> = {})` | `function input(overrides = {})`         |

（`convert.test.ts` 的 `as ReturnType<typeof execFile>` 由阶段 2 脚本处理）

### 3.2 `!` 非空断言（约 10 处）

- 删除 `!`，运行时无影响。

### 3.3 `interface`/`type` 声明块

- 删除所有 `export interface X {...}`、`export type X = ...`、`interface X {...}` 块。
- `src/diff/types.ts` 迁移后变空 → **删除文件**（所有 `from './types'` 导入都是 `import type`，阶段 2 已删）。
- `src/index.ts` 的 `export type { AppInstance, AppOptions }`、`export type { Lang }` 删除（保留 `export { mountApp }`）。
- `src/i18n.ts` 的 `export type Lang`、`I18nKey`、`Translate` 删除；`LANGS`（值）保留。

### 3.4 `: Type` 类型标注

- 函数参数、返回值、变量、对象属性、解构上的类型标注全部删除。

### 3.5 `keyof typeof`、`Record<...>` 等类型表达式

- `i18n.ts:227` `export type I18nKey = keyof typeof zh;` → 删除整行
- `i18n.ts:229` `const en: Record<I18nKey, string> = {` → `const en = {`
- `i18n.ts:455` `Record<Lang, Record<I18nKey, string>>` → 删除类型标注

### 3.6 类型守卫

- grep 确认 `typeof x === 'string'` 这类**运行时**判断（合法 JS，保留）。
- TS 的 `is` 类型谓词（`x is Type`）删除 `is Type` 部分但保留函数体。

## 阶段 4：重命名与清理

- 所有 `src/**/*.ts`、`server/**/*.ts` → `.js`；所有 `*.test.ts` → `*.test.js`
- 删除 `src/diff/types.ts`（迁移后为空）
- 删除 `scripts/migrate-to-js.mjs`
- 确认无残留：`git ls-files '*.ts'` 为空；grep 无 `import type`/`export type`/`interface `/`as const`/`ReturnType`/`Parameters` 残留

## 阶段 5：验证

1. `npm test` — vitest 发现 `src/**/*.test.js`、`server/**/*.test.js`，重点验证 `convert.test.js`、`records.test.js`、`save.test.js`
2. `npm run build` — `vite build` 成功（已移除 `tsc --noEmit`），bundle budget 通过
3. `npm run server` — `node server/main.js` 直接启动成功
4. `npm run e2e` + `npm run e2e:api` — spawn 命令更新后能拉起后端
5. `npm run dev` — Vite 从 `/src/main.js` 入口正常加载
6. `git status` 确认无意外改动

## 风险点

1. `ReturnType`/`Parameters` 是运行时标识符，必须替换为具体值，否则 ReferenceError（唯一会导致运行时崩溃的点）。
2. `src/diff/types.ts` 迁移后为空，需删除并清理导入。
3. CSS 导入（`.css` 结尾）和 `node:` 内置模块不能追加 `.js`，脚本必须排除。
4. `@types/node` 移除后若 vite/vitest 报类型错误需回退保留。
5. `import.meta.dirname`（server/main.ts:11）依赖 Node 22+，迁移后仍可用。
