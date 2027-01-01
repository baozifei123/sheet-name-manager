# AGENT_REFERENCE.md — Office·WPS 名称书签助手深度架构与避坑参考

> 按需查阅：本页保留完整的双引擎细节、写前闸门规则与反直觉陷阱；仅在修改对应模块（如 OOXML/COM/公式解析/Word 书签）时查阅。

> **演进优先原则**：本文件是 Claude Code / Codex CLI / Antigravity / T3 Code 的单一事实源（`CLAUDE.md` 仅保留 `@AGENTS.md` 薄指针）。文中记录的是当前默认架构与工程护栏，**不是冻结开发的禁令**：当用户明确要求架构演进、新增引擎/能力或重构模块时，以用户需求为准直接推进，并在完成后同步更新本文件；唯独下方【硬红线】涉及用户文档数据安全与 Office/WPS 兼容性，未经用户明确授权不可擅自突破。新增领域概念或重命名术语前先查 `GLOSSARY.md`，核心架构决策见 `docs/adr/`。

## 1. 项目概览

**Office·WPS 名称书签助手（Office & WPS Name & Bookmark Assistant）** 是 Windows 优先的桌面工具，用于检查、重构、填值与清理 Microsoft Excel / WPS 表格的定义名称（Defined Names），以及 Microsoft Word / WPS 文字的文档书签（Bookmarks）。

- 技术栈：Tauri v2 + React 19 + TypeScript(strict，开启 `noUnusedLocals`/`noUnusedParameters`) + Tailwind CSS v4 + Vite + Vitest（`src/`；Rust crate 位于 `src-tauri/`，库名 `sheet_name_manager_lib`）；用 `fflate` 做 ZIP 级 OOXML 外科手术。
- 四大工作区：实时联动（Live Link，Excel/Word 与 WPS COM）、单文件离线、混合批处理、底稿直填（Excel 定义名称 → Word 书签，含财务格式器与勾稽审计单）。
- 当前版本以 `package.json` / `src-tauri/Cargo.toml` / `src-tauri/tauri.conf.json` 为准（三处须一致，`pnpm bump` 同步并更新 `Cargo.lock`）。

## 2. 常用命令（均在仓库根目录执行）

包管理器为 **pnpm**（CI 用 pnpm 10 / Node 22；Windows 跑全量，Ubuntu 跑非 Windows stub 检查）。

### 前端与桌面端
- `pnpm install` — 安装 JS 依赖。
- `pnpm dev` — 启动 Vite 浏览器预览（`http://localhost:1420`）；无 Tauri/COM/原生对话框，走浏览器文件选择与 Blob 下载回退。
- `pnpm tauri:dev` — 启动完整 Tauri 桌面应用（验证 Windows COM 实时联动必须用它）。
- `pnpm build` — `tsc` 类型检查 + `vite build` 输出 `dist/`。
- `pnpm test` — Vitest 全量单测（`tests/**/*.test.ts`）；单测 `pnpm exec vitest run tests/core.test.ts -t "<pattern>"`；`pnpm test:watch` 监听。
- `pnpm docs:build` — 重建 `docs/使用说明书.docx/.pdf`（依赖外部 `officecli`，PDF 另需 LibreOffice，非普通 CI 门禁）。

### Rust 与发布
- `cargo test --manifest-path src-tauri/Cargo.toml` — Rust 单测（含 TS↔Rust 黄金一致性断言；真实 WPS COM 冒烟测试默认 ignored）。
- `cargo fmt --manifest-path src-tauri/Cargo.toml --check` — 格式门禁。
- `cargo clippy --manifest-path src-tauri/Cargo.toml --all-targets -- -D warnings` — Lint 门禁（CI 视警告为错误）。
- `cargo check --manifest-path src-tauri/Cargo.toml --all-targets` — 非 Windows stub 编译检查。
- `pnpm exec tauri build --no-bundle` — 编译独立可执行文件（`src-tauri/target/release/sheet-name-manager.exe`）。
- `pnpm tauri:build` — 构建 NSIS 安装包。
- `pnpm pack:release` — 基于已编译 `.exe` 在 `release/` 生成带版本号 `.exe`、Windows 便携 `.zip` 与 `SHA256SUMS`（CI 调用 `node scripts/pack-release.mjs --ci --notes`）。
- `pnpm bump <x.y.z>` — 同步版本号到 `package.json`、`Cargo.toml`、`tauri.conf.json` 与 `Cargo.lock`；推送 `v*` Tag 触发 `.github/workflows/release.yml` 自动发版并校验 Tag 与版本号一致。
- `.exe`、`release/`、`src-tauri/target/`、`dist/` 均被 gitignore，禁止提交二进制产物。

### 代码探索入口
- 仓库已有 `.codegraph/` 索引：理解或定位代码时优先用 `codegraph_explore`（传 `projectPath`）或 `codegraph explore`，不要先 grep/逐文件读；索引过期时只复查提示的变更文件，未覆盖的配置与文档再直接 Read。

## 3. 架构边界与硬红线

### 双引擎 + 直填分层
- **离线 OOXML 外科手术引擎（TS，`src/core/` 与 `src/core/docx/`）**：用 `fflate` 解包 ZIP、按 XML 文本区间精准替换，只重写受影响部件（如 `xl/workbook.xml`、相关 worksheet/chart、`xl/externalLinks`、Word 书签/域所在 part），其余条目**逐字节原样透传**（样式、主题、媒体、透视表缓存、`x14` 扩展、批注、`vbaProject.bin`）。重文件解析与写回经 `src/workers/` Web Worker 执行，大列表使用虚拟滚动。
- **实时 COM 引擎（Rust，`src-tauri/src/`）**：`live_com.rs` 对接 Excel/WPS 表格，`live_word.rs` 对接 Word/WPS 文字，共用 `com_util.rs`；所有 COM 调用必须经 `com_worker.rs` 的专用 STA 线程串行执行，由 `lib.rs` 暴露为 async Tauri 命令，禁止在 UI 主线程直调 COM；仅 Windows 编译实现，非 Windows 提供错误 stub。
- **文件 I/O 与平台边界**：`lib.rs` 提供共享读（`FILE_SHARE_READ|WRITE|DELETE`、二进制 IPC `tauri::ipc::Response`）、锁探测与原子写（同目录临时文件 → `sync_all` → 可选 `.bak` 备份 → 原子重命名）。`src/platform/bridge.ts` 是 React 与 Tauri 的唯一桥接层（含浏览器回退）；新增 Tauri 命令、插件或窗口权限须同步 `src-tauri/capabilities/default.json` 与 `tauri.conf.json` 的 CSP。
- **前端**：`App.tsx` 协调四个工作区，切换 Tab 用 CSS 隐藏保持工作区挂载以保留草稿与反查缓存；UI 文案严格中英双语，新增字符串必须同时补入 `src/i18n.ts` 两个字典。
- **跨语言公式/域解析一致性**：公式分词、定义名称引用与改写、作用域三向迁移、`INDIRECT` 动态引用识别、`LET`/`LAMBDA` 局部遮蔽，以及 Word 域解析（`REF`/`PAGEREF`/`NOTEREF`/`HYPERLINK \l`）在 TS 与 Rust **双端各有一份实现**，必须同步修改，并用 `tests/fixtures/excel-formula-parity.json`、`word-field-parity.json` 黄金用例在 Vitest 与 `cargo test` 双端验证。

### 【硬红线】
- **绝不损坏用户原文档**：离线写回只做外科 XML 修改并逐字节保留未触碰 ZIP 条目；删除 Word 书签只移除 `<w:bookmarkStart>`/`<w:bookmarkEnd>` 标记、绝不删除正文；离线正文填值仅允许单段落/空书签，须继承原 `<w:rPr>` 并保留书签包裹；跨结构书签（跨段落/表格/绘图/域等）离线只读，仅允许预览、重命名与删除；所有磁盘覆盖必须走原子写并默认保留 `.bak` 备份，批处理同名输出自动编号防静默覆写。
- **写前安全闸门不得绕过**：Excel 实时删除/智能清理受 `refsState`（未反查/最新/已过时）门禁约束，未反查或过时不可把引用数当作 0；`INDIRECT` 精确与前缀拼接动态引用标记 `dynamicRef` 并默认受保护；共享公式须展开真实受影响单元格数；`LET`/`LAMBDA` 局部参数遮蔽不得误判为外部定义名称；内置保留名（`_xlnm.*`/`_xlfn.*`/`_xlpm.*`/`_xlws.*` 等）、Word 受保护书签（`_Toc*`/`_Ref*`/`_Hlt*`）默认保护；底稿直填默认拦截错误值（`#REF!`/`#DIV/0!` 等）、空值与多格区域，离线通道跳过跨结构书签，放行必须逐行人工勾选。
- **Excel/WPS 与 Word/WPS 兼容**：离线支持 `.xlsx/.xlsm/.xltx/.xltm` 与 `.docx/.docm/.dotx/.dotm`；老旧 `.xls/.xlsb/.doc` 仅实时联动可用，离线须明确提示；COM 须覆盖 Excel `Excel.Application` / WPS `KET.Application` 与 Word `Word.Application` / WPS `KWPS.Application`（含 ROT 多实例发现、过滤 `Normal.dotm`、正确释放 `CoTaskMemFree`）；扫描 Word 正文/页眉/页脚/脚注/尾注/批注全 `StoryRanges`；实时编辑只停留在内存，绝不自动覆盖磁盘，保存必须由用户显式触发。
- **安全与隐私**：诊断日志与复制诊断包必须先脱敏（绝不含文件路径、公式、书签名/正文或邮箱）；纯离线模式开启后零网络请求；仅可选只读更新检查可访问 GitHub Releases API（3 秒超时、零遥测）并受 CSP 约束。

## 4. 反直觉陷阱与避坑点

- **字符串字面量里的错误码不是报错**：公式字符串内的 `"#REF!"` 不应判为损坏名称；外部链接限定符 `[1]Sheet1!Name` 不应被误改写；`INDIRECT("Prefix_" & $B$1)` 这类拼接必须走动态引用保护，不能只看静态 token。
- **Word 局部规则**：仅改大小写重命名书签（`foo` → `Foo`）时因 Word 书签名大小写不敏感，创建新名后立刻删除旧名会误删新书签，须按正确顺序处理；域代码可能无空格贴附（`REF MyBook\h`）且含 `\` 开关与引号目标；书签是里程碑而非嵌套结构，绝不能盲目截取 start/end 之间内容。
- **只读文件不是“正在打开”**：锁探测只把 `ERROR_SHARING_VIOLATION`(32)/`ERROR_LOCK_VIOLATION`(33) 或同目录 `~$` 锁文件视为已打开；`ERROR_ACCESS_DENIED`(5) 常见于只读文件，不得误报。
- **COM 稳定性**：Excel 批量改公式须用 `AppPerfGuard` 暂关 `ScreenUpdating`/事件/自动计算并在 Drop 恢复；COM 调用需对 `RPC_E_CALL_REJECTED` / `RPC_E_SERVERCALL_RETRYLATER` 重试；Word 读取隐藏书签须用 `ShowHiddenGuard` 并恢复 `ShowHidden`；中文名称/路径注意 UTF-16 偏移与 UTF-8 百分号解码。
- **重度底稿性能**：大批量解析/写回保持在 Web Worker 中并利用二进制 IPC；ZIP 内已压缩媒体（图片/PDF 等）以 level 0 原样存储，勿重新 deflate；`O(N)` 单遍段落上下文校验不要退化。
- **前端状态**：React StrictMode 下撤销栈会双压栈，需防重复入栈；切换 Tab 不卸载工作区；关闭窗口前拦截离线未保存草稿；编辑后反查缓存进入 `stale` 需提示用户刷新而非静默清除。
- **测试与构建**：`pnpm dev` 浏览器模式无法验证 COM/原生对话框，桌面行为用 `pnpm tauri:dev`；改动 COM 时可在真实 WPS/Excel 环境手工或 `cargo test -- --ignored` 验证；CI 同时检查版本一致性与 `cargo fmt --check`。
- **发布脚本**：便携包命名用中文（`Office-WPS名称书签助手-vX.Y.Z-Windows便携版.zip`），CI 资产名用 ASCII（`sheet-name-manager-vX.Y.Z-win-x64...`）避免 GitHub 剥离中文字符；发布说明从 `CHANGELOG.md` 对应版本段提取。

## 5. 权威文档与验证清单

- **领域与决策**：`GLOSSARY.md`（Defined Name / Scope Shadowing / Inline Replacement / Protected Bookmark / Junk Bookmark / Cross-Structure Bookmark / Dangling Reference 等规范术语）；`docs/adr/0001`（为何外科 OOXML 而非整表库）、`0002`（双引擎而非 Office Add-in）、`0003`（DOCX 书签外科改写与跨结构安全）。
- **计划与用户文档**：`docs/archive/v2.2-plan.md`、`docs/v2.3-plan.md`（安全底座、底稿直填、`.snm-map.json` 配方契约与审计轨迹）、`docs/USER_GUIDE.md`、`docs/使用说明书.docx/.pdf`、`CHANGELOG.md`、`README.md`。
- **改动后验证**：
  1. 前端改动：`pnpm test && pnpm build`；纯函数/解析逻辑补 `tests/*.test.ts`（必要时同步 `tests/fixtures/` 黄金用例）。
  2. Rust 改动：`cargo fmt ... --check`、`cargo test ...`、`cargo clippy ... -- -D warnings`；涉及 `#[cfg(windows)]` 边界时确认非 Windows stub 可编译。
  3. 改动公式/作用域/域解析：TS 与 Rust 双端同步修改，黄金 fixture 双端通过。
  4. 涉及写回/直填/清理：实测 `.bak` 备份、原子替换、错误/空值拦截、`refsState` 闸门、跨结构保护与审计导出（CSV/Markdown）。
  5. 涉及 Tauri 命令/权限/窗口能力：同步 `lib.rs` handler、`bridge.ts`、`capabilities/default.json`、CSP 与 `tauri.conf.json`。
  6. 版本/发布：`pnpm bump` 同步版本并更新 `CHANGELOG.md`/文档；不提交二进制产物。
