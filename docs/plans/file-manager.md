# 左侧改为文件管理：实施计划

## 目标

左侧不再是“导入文档 + 折叠的版本”，而是电脑上一个真实文件夹的目录树（类似 VS Code / Obsidian 打开文件夹）。

- 一个文件就是一个文档，只有一条修改历史；不再有「版本」概念。
- AI 改文件直接写回这个文件；AI 生成的新文件作为真实文件写进文件夹，左侧立刻出现。
- 在应用里重命名、删除、新建文件夹，都是真的改磁盘；在 Finder / 资源管理器里改，左侧也跟着变。

## 核心思路：真实文件为准，docId 索引保留

AI 工具、草稿服务、历史、对比全都按 `docId` 工作，这一层不推倒：

- `workspace/docs/<id>/` 继续保存「快照 + 历史备份 + meta」，作为应用的隐藏索引，不进用户的文件夹。
- 每个可见文档都通过 `link.json` 绑定到文件夹里的一个真实文件（复用 `electron/linked-files.ts` 已有的跟随改名、拉取外部修改、写回原文件）。
- 文件夹里的文件**第一次被打开或被 AI 用到时**才分配 docId（懒索引），只是浏览目录树不建索引。

这样改动集中在：存储层的“建文档”入口、目录树 IPC、侧栏 UI、对话归属，以及几个会产生副本的 AI 工具。

## 需要先定的决策

1. **工作文件夹**：首次启动选一个，默认 `~/Documents/Doc Studio`；设置里可以更换。先只支持一个根文件夹。
2. **文件夹外面的文件**（拖进来、「打开文件…」）：
   - 建议：原地打开、原地写回（沿用 linked-files），在目录树下方单独显示为「其他位置」分组；AI 基于它生成的新文件写进工作文件夹。
   - 备选：复制进工作文件夹再打开（只有一棵树，但会多出一份副本，和“写回原文件”冲突）。
3. **生成文件放哪**：放在来源文件旁边（来源在「其他位置」时放工作文件夹根目录），重名时自动加「（2）」。

## 分步实施

每一步单独提交，提交后应用都能正常使用。

### 第 1 步：工作文件夹与懒索引（存储层）

- `electron/settings.ts`：新增 `workspaceFolder` 设置；首次启动没有时，弹出选择（默认值见上）。
- `agent/lib/document-store.ts`：
  - 新增 `openFile(path)`：已绑定（路径或 inode 相同，复用 `findLinked`）就返回原 docId，否则建索引并绑定。`importFile(..., { link: true })` 改为调用它。
  - `create()` 增加 `dir` 参数：先把真实文件写进 `dir`（名字去重），再建索引并绑定。所有生成文件、新建空白文档都走这里，不再有“没有原文件的文档”。
  - `rootId` 保留读取（迁移用），新文档不再依赖它。`saveVersion` 留到第 4 步和整条链路一起删。
- 设置 → 关于：「文件夹」一行，可以打开、更换；没设置时默认 `~/Documents/Doc Studio`。
- 测试：`tests/files-folder.test.ts`。

**已完成。** 实现上和原计划的差别：

- 文件夹路径存在 `<workspace>/folder.json`，eve 进程和 Electron 共用同一个 workspace，所以 AI 那边改完设置不用重启就能读到。
- 递归监听整个文件夹和目录树一起放到第 2 步做。第 1 步继续让 linked-files 按“绑定文件所在目录”监听，AI 新建的文档写完 meta 后用 `track` 把它的目录加进监听。
- 首次启动不弹窗选文件夹，直接用默认值；弹窗放到第 3 步和新侧栏一起做。
- 侧栏里的删除仍然只删应用内的记录，文件夹里的真实文件保留（第 2 步改成移到废纸篓）。示例文件仍只导入应用内（第 6 步处理）。

### 第 2 步：目录树 IPC

`electron/ipc.ts` + `bridge-types.ts` + `preload.ts`：

| 通道 | 作用 |
|---|---|
| `fs:tree` | 扫描工作文件夹：只列支持的类型（docx、xlsx、xls、xlsm、csv、md、pdf、图片），跳过隐藏文件、`~$` 锁文件和 `node_modules` 之类的大目录；条目数设上限 |
| `fs:changed`（事件） | 文件夹变动后 debounce 推送，渲染端重新拉树 |
| `fs:open` | 路径 → docId（调用 `openFile`） |
| `fs:rename` / `fs:mkdir` / `fs:move` | 真实改磁盘，并同步对应 docId 的 `link.json` |
| `fs:trash` | `shell.trashItem`，同时删除索引和备份 |
| `workspace:choose` | 更换工作文件夹 |

`docs:remove` 改为“移到废纸篓”；`docs:importDialog` 改为「打开文件…」，走决策 2 的方式。

**已完成。** 逻辑在 `electron/files-folder.ts`（不依赖 Electron，测试见 `tests/files-tree.test.ts`）。和原计划的差别：

- 「更换文件夹」沿用第 1 步的 `folder:choose`，换完重新开始监听；另加 `fs:reveal`（在 Finder 中显示）。
- `docs:remove`：文档绑定的文件在文件夹里时，文件移到废纸篓；在「其他位置」的只从应用里移除，不动用户的文件。
- 打开 `.doc` 时在它旁边转成一份 `.docx` 并打开；再打开同一个 `.doc` 会复用这份 `.docx`。
- 目录树只列 xlsx、xlsm、xls、csv、docx、doc、md。PDF 和图片仍只能在对话里引用。

### 第 3 步：侧栏改成目录树

- 新建 `app/components/files/FileTree.tsx`，替换 `DocumentPanel.tsx` 的分组列表：文件夹可展开（展开状态存 localStorage），文件行保留图标、未读/进行中圆点（`activity` 改为按 docId）。
- 右键菜单：重命名、在 Finder 中显示、移到废纸篓、新建文件夹；拖动文件到文件夹 = 移动。
- 顶部「+」新建空白文档时，建在当前选中的文件夹里。
- 删除折叠逻辑、「N 个版本」徽标、「与上一版本对比」按钮（对比改由历史面板负责）。
- `app/lib/mentions.ts` 的 `@` 选择器改为按文件夹路径分组，不再按 `rootId`。

**已完成。** 和原计划的差别：

- 没有新建 `FileTree.tsx`，直接重写了 `DocumentPanel.tsx`（App 里的接口名不变）。
- `@` 选择器改成平铺：当前打开的文档在最前，其余按创建时间从新到旧。
- 后台对话的标记仍按 `rootId` 查（通过 `activityKey`），第 5 步改为按文件。
- 首次启动没有弹窗选文件夹：欢迎导览里说明左侧就是「文稿 / Doc Studio」，可以在根目录右键或设置里「更换文件夹…」。
- 示例文件改为复制进文件夹再打开。
- 文件夹里还没打开过的文件也会出现在目录树里，第一次点开时才建立索引。

### 第 4 步：去掉「版本」，副本改为原地修改

- 删除 `agent/tools/excel_save_version.ts`、`word_save_version.ts`、`SaveVersionDialog.tsx`、预览「⋯」里的「存为版本」、菜单项 `⌥⌘S`、`drafts:saveVersion` / `nextVersionName` 整条链路（drafts-worker、drafts-client、ipc、preload）。
- `excel_chart` 的 `saveToWorkbook`、`report_generate` 的 `appendToDocId`：不再生成「（含图表）/（含报告）」副本，改为在原工作簿末尾追加工作表，走 `overwrite` 记一条历史（可撤销）。
- `report_generate`、`excel_write`（含拆分成多个文件）、`word_create`：用 `create({ dir })` 写到来源文件旁边。
- `doc_list` 改为列出“这段对话涉及的文件”，不再按版本列。
- 文案：`agent/instructions.md`（删掉存为版本、版本相关描述，说明生成的文件会出现在文件夹里）、`ToolCard.tsx`、`Tour.tsx`。

**已完成。** 和原计划的差别：

- `report_generate`、`excel_write`、`word_create` 不用改：第 1 步的 `create()` 已经把新文件写到来源文件旁边。
- `overwriteIfNoDraft` 从 Electron worker 移到 `agent/lib/drafts/save-in-place.ts`，AI 工具和 worker 共用。
- 文件类型变化（.csv / .xls 加了工作表后存成 .xlsx）不再解除绑定：在原文件旁边写一份新类型的文件并绑定过去，原文件保持不变。
- `doc_list` 改为“相关文件”：本文档、它的来源，以及由它生成的文件。

### 第 5 步：对话归属改为按文件

- 分组键从 `rootId` 改为 `docId`（`App.tsx`、`saved-session.ts`、`background-sessions.ts`、`ChatPanel.tsx`）。
- 生成文件的 meta 记录 `createdInSession`；第一次打开它时接着那段对话（复用现有的 `carryRef` / `bindGroup`），之后它就有自己的对话分组。
- localStorage 迁移：`sessions.v2` 里以 `rootId` 为键的分组，直接作为根文档 docId 的分组（根文档的 id 就是 rootId）。

**已完成。** 和原计划的差别：

- 没有在 meta 里加 `createdInSession`。AI 生成的文件会被自动打开，沿用原有的 `carryRef` / `bindGroup` 就能接上生成它的对话；拆分出的多个文件不会自动打开，直接用 `bindGroup` 绑定到当前对话。
- 迁移（`migrateGroupsPerDoc`，只跑一次）：原件保留自己的分组；其余衍生文档如果还没有自己的对话，就接着原件当前的那段对话，和改动前打开时看到的一致。
- 从列表移除文档时，只删掉这个文档的对话分组。

### 第 6 步：存量数据迁移（一次性，启动时执行）

- 已绑定原文件的文档：原文件在工作文件夹里，直接出现在树里；在外面的，进「其他位置」。
- 没有原文件的文档（AI 生成的、存为版本的、空白新建的、示例文件）：导出到工作文件夹下的 `从旧版迁移/` 子文件夹并绑定，重名自动编号。
- 备份（`backupOf`）、历史不动。
- 写入 `migrated: 1` 标记，防止重复执行；迁移前先把 `workspace/docs` 整体复制一份备份。

**已完成。** 逻辑在 `electron/migrate-to-folder.ts`（测试见 `tests/migrate-to-folder.test.ts`），启动时在监听文件之前执行。和原计划的差别：

- 备份只复制每个文档的 `meta.json` / `link.json`（放在 `workspace/migration-backup/`），不整体复制 `docs`：迁移不改动、不删除任何快照和历史，只是新写出文件、新增绑定，而整体复制可能有几个 GB。
- 标记文件是 `workspace/migrated.json`，里面记了迁移数量和失败项。
- 历史备份不迁移，仍只在应用里，跟着它所属的文档。
- 用一份旧格式的 workspace 实际启动验证过：只存在应用里的文档进了「从旧版迁移」，关联外部文件的文档显示在「其他位置」。

## 验证

- 每一步跑 `npm run typecheck` 和相关的 `vitest` 用例。
- 手动走查：选文件夹 → 打开 xlsx → 让 AI 修改（文件在 Finder 里同步变化）→ 生成报告（文件夹里出现 .docx）→ 加图表页（原文件里多出一张工作表，历史可撤销）→ 在 Finder 里改名或删除，左侧跟着变 → 重启后对话还在。
- 用一份有旧数据的 workspace 测一次迁移。

## 风险

- 递归 `fs.watch` 在大目录下事件很多：要做 debounce，并限制扫描深度和条目数。
- 用户在 Excel 里打开文件时 Windows 会锁文件：沿用 linked-files 的 `unpushed` 重试。
- AI 生成的文件直接出现在用户文件夹里，生成失败要清理掉半写的文件（先写临时名再改名）。

## 第 7 步：打开文件夹、多窗口

**已完成。** 采用 VS Code 的方式：每个窗口显示一个文件夹。

- 「文件 → 打开文件夹…」（⌥⌘O）、侧栏「+」菜单、根目录右键菜单都能打开文件夹；把文件夹拖进窗口也一样。文件夹会在新窗口里打开，已经开着的就切到那个窗口。
- 根目录右键「在这个窗口中换成其他文件夹…」和设置里的「更换…」：当前窗口换成另一个文件夹。
- `folder.json` 记录：`path`（最近获得焦点的窗口对应的文件夹）、`folders`（打开过的所有文件夹）、`open`（退出时开着的窗口，下次启动重新打开）。
- 主进程用 `electron/window-folders.ts` 记录每个窗口对应的文件夹。侧栏的文件操作都按发起请求的窗口找到对应文件夹，并校验路径在这个文件夹里。每个文件夹一个 `FilesFolder`，没有窗口显示它时就停止监听。
- 窗口从 URL 参数 `?folder=` 知道自己的文件夹，“上次打开的文档”按文件夹分开记。
- AI 生成的文件：来源在任一已打开过的文件夹里，就放在来源旁边；没有来源时，放进最近获得焦点的窗口对应的文件夹。
- 「其他位置」只列不在任何已打开文件夹里的文档。别的文件夹里的文档只在它自己的窗口显示。
- 没有对应文档时的通用对话仍是所有窗口共用一段。

## 第 8 步：去掉「其他位置」，单个文件在它所在的文件夹里打开

**已完成。**

- 用「打开文件…」或拖入单个文件时，按 `folderForFile`（`electron/window-folders.ts`）决定在哪个窗口打开：
  - 文件在当前窗口的文件夹里，就在当前窗口打开。
  - 在另一个已开窗口的文件夹里，切到那个窗口并选中它。
  - 都不在，就在新窗口打开它所在的文件夹并选中它（通过 URL 的 `#doc=`，已开的窗口则用 `docs:reveal` 事件通知）。
- 「其他位置」改名为「找不到的文件」，只列原文件被移走、被删掉，或从来没有对应文件的文档。
- 以前从文件夹外面导入、并且文件还在的文档不再列在侧栏里。打开它所在的文件夹，或再次打开这个文件就能看到，历史和对话都还在。在对话里用 @ 也仍然能引用它们。
