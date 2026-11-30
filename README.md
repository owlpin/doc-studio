# Doc Studio

基于 [eve](https://eve.dev) harness 的办公文档桌面客户端。支持 Excel（xlsx / xlsm / xls / csv）：分析问答、清洗改写、合并拆分、图表、报告；以及 Word（docx，旧版 .doc 导入时自动转换）：阅读总结、润色改写、翻译、结构与格式调整、从零撰写。架构按格式分层。

![Doc Studio 演示：问各区域销售额并出图，再一句话清洗数据生成新版本](docs/demo.gif)

*真实录制（等待模型的部分已加速）：Agent 先分析表格结构，发现区域名带空格后先去空格再统计出图；清洗时去重并统一数字格式，生成新版本，原文件不变。用 `npm run demo` 重新录制。*

## 下载

到 [Releases](https://github.com/owlpin/doc-studio/releases) 下载 macOS 版：Apple 芯片用 `Doc Studio-<版本>-mac-arm64.dmg`，Intel 芯片用 `Doc Studio-<版本>-mac-x64.dmg`。安装包不带任何 API Key，也不需要自己填写。首次打开后按 `⌘,` 打开设置，点「在浏览器中登录」登录或注册云鸮小助账号，按积分计费（在 [Owlpin 控制台](https://gateway.owlpin.cn/billing) 用兑换码充值）；也可以登录 WorkBuddy / 千问办公订阅。

安装包没有经过 Apple 公证，第一次打开时系统会提示"无法验证开发者"。可以在 Finder 里右键 → 打开，或者执行：

```sh
xattr -dr com.apple.quarantine "/Applications/Doc Studio.app"
```

Windows（64 位 Windows 10 及以上）：下载 `Doc Studio-Setup-<版本>-x64.exe`。正在申请由 SignPath Foundation 免费签名（见[代码签名政策](docs/CODE_SIGNING.md)），目前的版本还没有签名，SmartScreen 提示时点"更多信息" → "仍要运行"。装好后按 `Ctrl+,` 打开设置，登录云鸮小助账号即可使用。

## 架构

```
Electron 主进程 ── IPC ──▶ 渲染层 (React + shadcn/ui + Tailwind v4)
  │  导入/预览/另存为            useEveAgent() ──同源 /eve/v1──┐
  │  设置 (safeStorage)                                        │
  └─ fork ─▶ eve 服务 (.output) ◀── app:// 协议代理 + token ──┘
              默认 harness：模型循环 · 压缩 · 工具执行 · 审批
              tools/ skills/ hooks/ ──▶ 工作区 (userData/workspace)
```

| 目录 | 内容 |
|---|---|
| `agent/` | eve agent：`instructions.md`、`agent.ts`（模型、压缩阈值）、`channels/eve.ts`（token 鉴权） |
| `agent/tools/` | `doc_list`、`excel_inspect`、`excel_read_range`、`excel_query`、`excel_transform`、`excel_write`、`excel_chart`、`report_generate`；`word_inspect`、`word_read`、`word_search`、`word_edit`、`word_format`、`word_create`、`word_save_version`；`web_search` 用模型提供商自带的搜索（仅 Anthropic / OpenAI / Gemini 官方接口可用）；`bash`/`read_file`/`web_fetch` 等默认工具已禁用 |
| `agent/skills/` | `excel-analysis`、`data-cleaning`、`report-writing`、`word-editing`、`word-writing` |
| `agent/hooks/audit.ts` | 生成文档的工具调用写入 `<workspace>/audit.jsonl` |
| `agent/lib/` | `document-store`（工作区与版本血缘）、`formats/registry`（扩展名 → 格式）、`formats/excel/`（SheetJS 读、ExcelJS 写、表格模型、查询/变换引擎、图表）、`formats/word/`（docx ↔ 块模型、局部写回）、`drafts/`（草稿：表格与 Word 各自的引擎和服务） |
| `electron/` | 主进程、eve 进程管理、IPC、设置、preload；`build.mjs` 用 esbuild 打包 |
| `app/` | 渲染层：文档面板、聊天（工具卡片、审批）、按格式分发的预览（Glide Data Grid / Word 版式与修改审阅 / Markdown + ECharts） |
| `tests/` | vitest：库与工具的单元/集成测试（不需要模型） |
| `evals/` | eve evals：真实模型端到端行为测试（需要在设置中登录账号或订阅） |

### 关键设计
- **文件不进模型上下文**：用户导入的文件复制到工作区，按 `docId` 引用；界面通过 `clientContext` 告诉 agent 当前打开的文档。
- **原件只读**：所有修改生成新版本文档（`source.parentIds` 记录血缘），界面以树形展示。删除行较多（≥100 行或 ≥30%）的变换需要用户在界面审批。
- **确定性计算**：统计全部经 `excel_query`（筛选/分组/聚合/排序 DSL），模型不心算。
- **云鸮小助账号（默认）**：走 Owlpin Gateway（`gateway.owlpin.cn`，仓库 `cn-owlpin-gateway`，独立账号体系，按积分计费）。设置里点「在浏览器中登录」，在网关的网页上用邮箱验证码登录或注册并授权 Doc Studio（OAuth 2.1 授权码 + PKCE，scope `model account`，回调到本机 `127.0.0.1`），换到 access token（1 小时）+ refresh token（60 天滑动）。请求发往 `/v1/chat/completions`（OpenAI 兼容，`Authorization: Bearer <access>`），模型 Key 只在网关，客户端不接触。
  - **模型** 发 `auto`：网关后台勾选的默认模型（管理员随时可换，客户端不用发版），界面只显示「Auto」，按 128K 上下文压缩。
  - **刷新只在主进程**（`electron/owlpin-account.ts` 的 `refreshIfNeeded`，同一时间只跑一个）：网关每次刷新都换新的 refresh token，旧的再用会被当成重放、吊销整个会话。启动时、每 5 分钟、睡眠唤醒时检查，剩不到 15 分钟就刷新；网关拒绝（`invalid_grant`）就退出登录，断网则保留。eve 进程不刷新：收到 401 时等主进程把新 token 写进 `subscriptions.json` 再重试一次（`agent/lib/owlpin.ts` 的 `owlpinFetch`）。退出登录时调 `/oauth/revoke`。
  - **积分**：卡片上显示剩余积分（`GET /v1/account`）；充值、用量明细在网关控制台（`/billing`、`/usage`），兑换码在 catfk 店铺买。积分不足时网关回 402 `insufficient_quota`，聊天框里给出「去充值」「购买兑换码」。网关的报错是英文，常见的在 `ChatPanel.tsx` 的 `GATEWAY_MESSAGES` 里换成中文。
  - 旧版本存的 payload JWT 登录记录会被当成未登录，升级后需要重新登录一次。
  - 代码：`agent/lib/owlpin.ts`（模型 / 401 重试）、`electron/owlpin-account.ts`（登录 / 刷新 / 退出 / 余额）、`app/components/settings/ModelPage.tsx`（`OwlpinCard`）。
- **模型也可来自订阅**：在设置中用浏览器登录 **WorkBuddy**（copilot.tencent.com）或 **千问办公**（QwenWork，qwenwork.cn）账号，选择模型即可，不内置任何模型或 Key。登录、token 续期、请求签名和协议转换由 magpie 社区的 MIT 插件完成（`@magpie-community/opencode-workbuddy-auth`、`@magpie-community/opencode-qoder-auth`，宿主见 `agent/lib/subscriptions/`）。登录信息写入 `~/Library/Application Support/Doc Studio/subscriptions.json`（0600），agent 通过 `defineDynamic` 在每次模型调用前读取，即时生效、无需重启。这属于非官方客户端接入，账号存在被厂商限制的风险。
- **Word 局部写回**：docx 解析为段落/表格「块」（id 如 `b12`），保留原始段落与 run 属性；改写按字符对齐映射回原 run，未改动的文字保留格式。图片、脚注、域等以 `⟦图1⟧` 之类的占位符交给模型，必须原样保留。保存时未改动的块原样搬回，页眉页脚、图片、批注等其他部件逐字节保留。
- **旧版 .doc**：导入时转换为 .docx 存入工作区（`formats/word/legacy.ts`），按可用程序依次尝试：LibreOffice → Word / WPS（Windows，COM）→ macOS 自带的 `textutil`（先转 HTML 再由 `formats/word/html.ts` 生成 .docx，保留表格；标题样式、图片、底纹会丢失）。按文件头识别真实格式：改了扩展名的 .docx 直接导入，非 Word 文件给出错误。转换方式记在 `meta.source.convertedFrom`，导入后提示用户。
- **扩展新格式**：在 `formats/registry.ts` 注册扩展名，新增 `agent/lib/formats/<format>/`、`<format>_*` 工具、`app/components/preview/` 下的预览组件；壳、harness、工作区不变。

## 使用

需要 Node ≥ 24（Electron 45 内置 Node 24.22）。

```sh
npm install
npm run dev        # Vite + eve dev + Electron；在应用左下角「设置」里登录云鸮小助账号（Owlpin Gateway，按积分计费），或 WorkBuddy / 千问办公
npm test           # vitest（不需要模型）
npm run typecheck
npm run build      # eve build + vite build + 打包 electron 主进程
npm start          # 生产模式启动
npm run smoke      # 无界面端到端检查：app:// 代理 + token 鉴权 + 流式事件
npm run eval       # eve evals（使用设置中登录的订阅）
npm run dist:dir   # 打包未签名的 .app 到 release/（npm run dist 生成 dmg/zip，需配置签名）
npm run dist:mac   # 公开发布用：macOS arm64 + x64 两个 dmg/zip，ad-hoc 签名
npm run dist:win   # 本地测试用：Windows x64 安装包（未签名，不要用来发布）
```

Windows 正式版由 GitHub Actions 构建并经 SignPath 签名：推送 `v*` 标签或手动运行 [Release (Windows, signed)](.github/workflows/release-windows.yml)，批准 SignPath 上的两次签名请求，再下载产物 `windows-release`（签名后的安装包和重新计算过哈希的 `latest.yml`）放进 `release/`，用 `npm run release:upload` 上传。签名版本只接受同样经 SignPath 签名的更新，所以从第一个签名版本起，Windows 发布都要走这条流程。

调试辅助：
- `DOC_STUDIO_WORKSPACE=<dir>`：指定工作区目录（默认 `~/Library/Application Support/Doc Studio/workspace`）；`DOC_STUDIO_SUBSCRIPTIONS=<file>`：指定订阅登录文件；`DOC_STUDIO_OWLPIN_API=<url>`：Owlpin Gateway 地址（默认 `https://gateway.owlpin.cn`，本地联调用 `http://localhost:3100`，网关后台要勾一个默认模型）。
- `DOC_STUDIO_HASH='#doc=<docId>'`：启动时打开某个文档；配合 `DOC_STUDIO_SMOKE_SHOT=<png>` 在冒烟测试中截图。
- `DOC_STUDIO_EXPORT_PDF=<docId>:<out.pdf>`：把 Word 文档或报告导出为 PDF 后退出（检查打印视图 `#print=<docId>` 与 `printToPDF`）。
- `DOC_STUDIO_CHART_IMAGES=0`：Word 报告不插入图表图片（改为数据表）；`DOC_STUDIO_CHART_FONT=<字体文件>`：指定渲染图表图片用的中文字体。
- `npx esbuild scripts/seed-workspace.ts --bundle --platform=node --format=esm --packages=external --outfile=dist/scripts/seed-workspace.mjs && node dist/scripts/seed-workspace.mjs <dir>/ws`：用真实工具生成示例工作区。

### 实现备注
- 生产模式不直接调用 `eve start`：它会 spawn `process.execPath`，在 Electron utility process 中那是 Electron Helper 而非 node。改为直接 fork `.output/server/index.mjs`，环境变量与 `eve start` 一致。打包后 eve 的工作目录（`.eve` 状态）在 `userData/eve-runtime`。
- Glide Data Grid 的 peer 只声明到 React 18，`package.json` 的 `overrides` 让它使用 React 19。
- `npx shadcn add` 生成的组件 `cn` import 可能是 `"cn"`，需改为 `@/lib/utils`。

## 许可证

[MIT](LICENSE)

Windows 版的代码签名：Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by [SignPath Foundation](https://signpath.org)。详见[代码签名政策](docs/CODE_SIGNING.md)。
