# 支持 .doc 格式：服务端 LibreOffice 转换

## Context

合同差异比对编辑器当前只支持 `.docx`（OOXML/ZIP）。`.doc` 是 OLE2 二进制格式，`@docx-editor.dev/core` 无法直接打开。用户希望支持 `.doc` 上传。

已确认方案：**服务端用 LibreOffice headless 把 `.doc` 转成 `.docx`，上传时转换**。转换后全程按 `.docx` 处理，比对/修订/导出/持久化全部复用现有逻辑。

## 核心设计

新增转换接口 `POST /api/convert`：接收 `.doc` 字节 → LibreOffice 转 `.docx` → 返回 `.docx` 字节。前端上传 `.doc` 时先调此接口，拿到 `.docx` 后走现有 `openFile` 流程。

## 改动清单

### 1. `server/convert.ts`（新建）

- 导出 `convertDocToDocx(input: Buffer, fileName: string): Promise<Buffer>`
- 用 `node:child_process` 的 `execFile`（promisify）调用：
  `soffice --headless --norestore --convert-to docx --outdir <tmpDir> <input.doc>`
- 临时目录：`mkdtempSync(path.join(tmpdir(), 'convert-'))`，写入 `.doc` → 转换 → 读回 `.docx` → `finally` 清理
- 转换产物校验 ZIP 头 `PK`（复用 `assertDocx` 逻辑）
- LibreOffice 可用性：启动时 `execFile('soffice', ['--version'])` 探测一次并缓存；不可用抛 `HttpError(503, '服务端未安装 LibreOffice，无法转换 .doc')`
- 转换失败（非零退出码/超时）抛 `HttpError(422, '文档转换失败')`

### 2. `server/main.ts`

- `handleApi` 新增 `resource === 'convert'` 分支，仅 POST
- multipart 取 `file` part，调用 `convertDocToDocx`
- 返回 `application/vnd.openxmlformats-officedocument.wordprocessingml.document` 字节 + `X-Doc-Name`（`.doc` → `.docx`）
- 复用 `readBody`（`MAX_UPLOAD_BYTES` 限制）与 `assertDocx`

### 3. `src/app/docApi.ts`

- 新增 `convert(file: File): Promise<ArrayBuffer>`：FormData POST `/api/convert`，非 2xx 时 throw（带服务端 error 信息），成功返回 arrayBuffer

### 4. `src/app/actions.ts`（`openFile`，约 L351-400）

- 校验改为接受 `.docx` 和 `.doc`
- `.doc` 时先 `docApi.convert(file)` 拿 `.docx` 字节，失败则提示 `msg.convertFailed` 并 return
- 转换成功后 `bytes` 已是 docx，后续 `inspectReview`/`loadDocument`/`docApi.save` 全部复用

### 5. `src/app/shell.ts`（L62/L72）

- `accept: '.docx,.doc'`

### 6. `src/i18n.ts`

- 新增 `msg.convertFailed`（zh: `文档转换失败：{error}`，en: `Failed to convert document: {error}`）
- 更新 `msg.onlyDocx` 文案为"仅支持 .docx / .doc 文件"

### 7. `Dockerfile`

- runtime 阶段安装 LibreOffice：`apt-get install -y --no-install-recommends libreoffice-writer`
- 设 `ENV HOME=/tmp` 或 `--env:UserInstallation` 避免 soffice 首次运行权限问题

### 8. 文档

- `API.md`：补充 `POST /api/convert` 接口
- `README.md`：功能说明补充 .doc 支持

## 优雅降级

服务端未装 LibreOffice 时 `/api/convert` 返回 503，前端 `docApi.convert` 捕获后提示 `msg.convertFailed`（含"服务端未安装 LibreOffice"），并提示用户手动将 `.doc` 另存为 `.docx`。纯前端 dev 模式（无后端）fetch 失败同样走此分支。

## 测试

- `server/convert.test.ts`（新建）：用 `vi.mock('node:child_process')` mock `execFile`，验证参数调用、产物读回、失败抛错、临时目录清理
- 接口 E2E：`e2e/run-api-e2e.mjs` 增加 convert 路由检查（mock 转换函数或跳过真实转换）
- 前端：typecheck + 单测 + 浏览器 E2E（现有 69 项应全部保持通过）

## 验证

1. `npx tsc --noEmit` 通过
2. `npx vitest run` 通过（含新增 convert 测试）
3. `npm run e2e:api` 通过（含 convert 接口检查）
4. `npm run e2e` 浏览器 E2E 69 项通过
5. `npm run build` 通过
