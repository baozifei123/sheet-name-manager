# Changelog

本文件记录用户可感知的功能变化。版本号遵循 [Semantic Versioning](https://semver.org/lang/zh-CN/)。
格式参考 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)。

## [Unreleased]

## [2.3.1] - 2026-12-27

### Changed

- **桌面端视觉与双主题精修**：
  - 统一精简顶栏与中性分段模式切换，主青色按钮唯一聚焦当前工作区主操作，窄窗（`1120×720`）下导航与表头零换行、零裁切。
  - 重构底稿直填（`CrossFillWorkspace`）管线栏与 7 列弹性布局、批处理（`BatchWorkspace`）吸底主 CTA 与规则分组卡，以及全部弹窗（`BatchRenameModal`、`BookmarkEditModal`、`DocSmartCleanModal`、`SmartCleanModal`、`NameEditModal`、`ImportModal`）的固定头尾结构与字数/校验反馈。
  - 修复暗色模式下引用反查高亮对比度与亮色代码块视觉割裂，补齐四大工作区统一底部状态栏与长文本截断悬浮提示。
- **发布打包脚本增强**：`scripts/pack-release.mjs` 自动识别全局 Cargo `target-dir` 并在本地构建含 NSIS 安装包时自动归档至 `release/` 及校验文件。

### Fixed

- **COM 实时写入边界加固**：收紧 Excel/Word COM 写回边界并确保底稿直填作用域精确匹配。

## [2.3.0] - 2026-12-13

### Added

- **底稿直填工作台（Excel 定义名称 → Word 书签一键联动）**：
  - 支持 **实时双窗口**（通过 Rust STA COM `live_read_name_values` 读取 Excel/WPS `.Text` / `.Value2` 与公式计算值，经 `word_batch_fill_bookmarks` 批量保留书签包裹写回 Word/WPS 并刷新全文域）与 **离线双文件**（Web Worker 读取 `.xlsx/.xlsm` 单单元格/常量缓存值并无损导出 `_filled.docx`）双通道。
  - 内置财务格式器：原样文本、元/万元/亿元单位换算、千分位、会计括号负数、四舍五入防浮点误差、百分比与 1900/1904 序列日期格式化。
  - 写前安全拦截与审计轨迹：默认拦截 `#REF!`/`#DIV/0!` 等错误值、空值、多格区域与离线跨结构书签；提供虚拟滚动「旧值 → 新值」差异表、`.snm-map.json` 配方保存/复用（兼容未来 CLI/Agent），以及一键导出 CSV/Markdown 填值勾稽审计单。
- **财务底稿安全底座（TS ↔ Rust 双端同步）**：
  - `INDIRECT` 动态引用保护：识别精确字符串（`INDIRECT("TotalRevenue")`）与前缀拼接（`INDIRECT("Rev_" & $B$1)` / `CONCAT`），标记「疑似动态引用」标签并默认在智能清理与批处理中受保护。
  - 共享公式真实影响面展开：解析 `<f t="shared" ref="D2:D5000">`，在引用详情与高危删除弹窗中明确展示真实受影响单元格数。
  - `LET` / `LAMBDA` 局部参数遮蔽：双端词法器同步支持 `LET`/`LAMBDA`（含 `_xlfn.` 前缀与嵌套）局部作用域栈，防止把局部变量误判为外部定义名称；补齐 10 组双端黄金防漂移测试。
- **Live 模式清单导出**：Excel 与 Word 实时联动工作区均新增「导出 CSV」与「导出 JSON」按钮。

## [2.2.0] - 2026-12-11

### Added

- **重度财务底稿性能通道（20–50MB / 3,000+ 名称与书签）**：
  - Rust 端引入专用 STA COM 工作线程（`com_worker.rs`），全部 21 个实时联动命令与文件读写/扫描命令异步化，大表反查与改写期间界面零假死。
  - 前端离线 OOXML 解析与写回移入 Web Worker（`ooxml.worker.ts`），媒体文件（图片/PDF 等）以 `level: 0` 无损透传打包；`docxParser.ts` 段落上下文校验优化为单遍 `O(N)`。
  - 5 个工作区主表格与智能清理/批改/导入预览列表全面接入 `@tanstack/react-virtual` 虚拟滚动与列头排序。
- **实时反查安全闸门与 Word Live 智能清理**：
  - Excel 实时联动增加 `refsState`（未反查 / 最新 / 已过时）状态机：未反查或过时触发删除/智能清理时主动提醒先反查并支持内联还原，编辑后保留缓存并弹出过时刷新横幅。
  - Word / WPS 实时联动接入完整可配置规则的《文档书签智能清理与预览》弹窗（与离线模式共用 `DocSmartCleanModal`）。
- **离线写回安全与体验升级**：
  - 二进制 IPC 直传（`read_file_shared_bytes` / `write_file_atomic`），写回采用临时文件原子落盘，覆盖原文件时默认自动保留 `.bak` 备份（保存弹窗可勾选开关）；批处理同名文件自动编号防静默覆写。
  - 切 Tab 保持工作区挂载不丢草稿与反查缓存；关闭窗口前拦截离线未保存草稿；支持持久化语言、置顶状态、窗口尺寸/位置、智能清理规则与最近打开文件。
  - 全键盘快捷键（`Ctrl+F`、`Ctrl+S`、`Ctrl+Z/Y`、`F5`、`Delete`、`↑/↓`、`Esc`）、可选中文本与一键复制按钮、透视表数据源提醒横幅与正则语法红框提示。
- **排障可观测、可选只读更新提醒与纯离线模式**：
  - 全局 `ErrorBoundary` 崩溃兜底与 `diagnostics.ts` 脱敏错误环形日志，一键复制脱敏诊断包（绝不含文件路径、公式或书签正文）。
  - 启动后静默只读请求 GitHub Releases API（3 秒超时、零遥测），并在「使用说明 → 安全与快捷键」提供「纯离线模式」开关（开启时零网络请求）。
- **跨语言防漂移测试与工程加固**：
  - 新增 `tests/fixtures/excel-formula-parity.json` 与 `word-field-parity.json` 双端共享黄金用例，同步校验 TypeScript 与 Rust 词法/域解析器。
  - 统一 `scripts/pack-release.mjs` 与 `.github/workflows/release.yml` 打包逻辑；CI 补齐 `cargo fmt --check` 与 `ubuntu-latest` 非 Windows stub 编译检查；收紧 `tauri.conf.json` CSP 策略。

### Fixed

- **Excel 离线与实时引擎**：修复属性内含 `>` 的 XML 标签截断、Excel 超级表（`xl/tables/table*.xml`）公式遗漏扫描/改写、孤立外链清理顺序、链式内联删除拓扑展开、作用域变更与同名遮蔽公式改写、`[1]Sheet1!Name` 外部链接误改、3D 工作表跨区与空格交集运算。
- **Word 离线与实时引擎**：修复仅改大小写重命名书签导致书签被误删的严重 Bug、补齐页眉/页脚/脚注/尾注/批注全 `StoryRanges` 扫描与超链接去重、修复空书签插入位置校验与 `$` 替换串转义损坏、支持无空格贴附域开关（`REF MyBook\h`）。
- **I/O 与前端修复**：修复只读文件被误报为“正在打开”、批处理取消输出目录仍标为已清理、Web 文件选择器取消 Promise 泄漏、React StrictMode 下撤销栈双压栈以及 Word/Batch 文案串用问题。

## [2.1.2] - 2026-11-27

### Fixed

- 修复 GitHub Actions Release 流水线中 PowerShell 双引号内嵌套中文弯引号导致打包步骤解析失败的问题（`v2.1.0`/`v2.1.1` 线上构建曾在此处中断）。

### Changed

- 正式以 **「Office·WPS 名称书签助手」**（Office & WPS Name & Bookmark Assistant）发布，完整包含 `v2.1.0` 内置使用说明/《使用说明书》PDF/DOCX 以及 `v2.1.1` 全仓更名与便携包命名升级（`Office-WPS名称书签助手-v2.1.2-Windows便携版.zip`）。

## [2.1.1] - 2026-11-27

### Changed

- **产品更名为「Office·WPS 名称书签助手」（Office & WPS Name & Bookmark Assistant）**：
  - 统一更新应用窗口标题、中英文界面主副标题、批量清理 Markdown 报告抬头及《使用说明书》（MD / DOCX / PDF），让 Microsoft Office 与 WPS 用户一眼看懂工具定位。
  - 便携分发文件名同步更新为 `Office-WPS名称书签助手-v2.1.1.exe` 与 `Office-WPS名称书签助手-v2.1.1-Windows便携版.zip`（底层包标识与 GitHub Release ASCII 资产名保持兼容不变）。

## [2.1.0] - 2026-11-27

### Added

- **软件内置「使用说明」快速上手弹窗**：顶栏右上角一键打开 3 分钟图文速查（三大模式选择、表格/文档高频场景、快捷键与安全底线，支持中英双语）。
- **面向普通办公用户的完整《使用说明书》**（一源三端：`docs/USER_GUIDE.md`、`docs/使用说明书.docx`、`docs/使用说明书.pdf`），覆盖 Windows SmartScreen 首次放行指引、场景分步教程与诊断标签速查表。
- **规范化版本命名与一键便携包打包（`pnpm pack:release`）**：
  - 本地与分发 `.exe` 统一带版本号命名：`Office名称与书签管理器-v2.1.0.exe`；
  - 一键产出适合微信/钉钉转发的 `Office名称与书签管理器-v2.1.0-Windows便携版.zip`（内含带版本号 `.exe` + `使用说明书.pdf` + `双击打不开点这里看说明.txt` + `SHA256SUMS.txt`）。
- GitHub Actions Release 流水线同步自动上传便携 ZIP 包。

## [2.0.0] - 2026-11-27

### Added

- **Word / WPS 文字书签管理全功能上线（二合一升级为「Office 名称与书签管理器」）**：
  - **离线无损 DOCX 引擎（`.docx` / `.docm` / `.dotx` / `.dotm`）**：ZIP 级外科手术改写，原字节保留样式、排版、图片、批注与 VBA 宏；支持正文、页眉页脚、脚注/尾注全部件扫描。
  - **隐藏书签精准分层**：默认保护目录与交叉引用内置书签（`_Toc*` / `_Ref*` / `_Hlt*`），精准识别并清理复制粘贴垃圾书签（`_Hlk*` / `_GoBack` / `OLE_LINK*`）、空书签与未引用书签。
  - **全量引用反查与悬空断链检测**：按状态机解析多段拆分复杂域（`REF` / `PAGEREF` / `NOTEREF` / `HYPERLINK \l`）、简单域与原生内部超链接；识别指向不存在书签的悬空断链；重命名同步更新所有引用并写入 `<w:updateFields w:val="true"/>`。
  - **书签正文预览与 CSV/JSON 批量填值**：支持编辑单段落/空书签正文并继承原 `<w:rPr>` 字体样式且保持书签包裹；跨段落/表格/嵌套结构自动保护为离线只读正文，防止破坏排版。
  - **Word / WPS 文字实时联动（Windows COM）**：附着正在打开的 Word / WPS 文档（支持 ROT 多进程且自动过滤 `Normal.dotm` 系统模板），支持一键滚动定位选中书签、点击引用跳转、在当前选区打书签、实时填值与重命名同步更新域。
  - **混合批处理工作台**：一次拖入或扫描文件夹，同时体检清理 `.xlsx/.xlsm` 表格与 `.docx/.docm` 文档。
- 领域文档升级：`GLOSSARY.md` 与 `docs/adr/0003-docx-bookmark-surgical-rewrite-and-cross-structure-safety.md`。

### Verified

- TypeScript 核心引擎测试 16/16 通过（表格 11 项 + 文档书签 5 项）。
- Rust COM 单元测试 4/4 + `clippy -D warnings` 通过。
- 真实 WPS Office 12.1 表格 + 文字双端 COM 实机联调全部通过。

## [1.4.0] - 2026-11-27

### Added

- **公式内联还原并安全删除（Inline Replacement）**：删除仍被引用的名称时，可自动把公式中的名称还原为真实单元格区域或加括号的表达式，再安全删除名称，零 `#NAME?` 报错。离线模式与实时联动模式均支持。
- **从当前选区新建名称**：实时联动中点击「从当前选区新建」，自动读取 WPS / Excel 中正在框选的单元格区域并预填引用位置。
- **启动自动感知**：桌面端启动时若检测到已打开的 Excel / WPS 工作簿，自动进入「实时联动」模式。
- **智能清理配置与预览弹窗**：可自由勾选清理类别与保护开关，删除前实时预览完整待删清单。
- **诊断根因卡片**：右侧检查器显示具体报错 Token、解析后的外部链接真实路径、以及同名冲突所在的其他工作表。
- **撤销 / 重做（`Ctrl+Z` / `Ctrl+Y`）** 与一键全部取消隐藏。
- **领域词汇表与架构决策记录**：`GLOSSARY.md`、`docs/adr/0001`、`docs/adr/0002`。
- **版本管理体系**：`pnpm bump` 一键三文件同步、GitHub Actions CI 与 Tag 自动发布、本 CHANGELOG。

### Changed

- 实时引用扫描与公式同步改写升级为 Win32 `SAFEARRAY` 批量矩阵读取，大工作表性能提升约百倍。
- 外部引用反查补齐现代 Excel / WPS 生态：`x14` 扩展数据验证与条件格式、迷你图（`xm:f`）、扩展图表（`chartEx*.xml`）、表单控件（`fmlaRange` / `fmlaLink`）、形状文本框（`textlink`）、查询表（`queryTable`）。
- 作用域切换支持完整三向迁移（工作簿 → 工作表、工作表 → 工作簿、工作表 A → 工作表 B），自动增删表名限定符，避免公式失效。

### Fixed

- 修复编辑量较大时 `x14` 嵌套 `<xm:f>` 被错误转义的问题。
- 修复字符串字面量中的 `"#REF!"` 被误判为报错名称的问题。
- 修复 CSV / JSON 导出使用旧名称清单而非编辑后名称的问题。
- 将 `_xlfn.*`、`_xlpm.*`、`_xlws.*`（WPS / Excel 引擎内部兼容名称，如 `_xlfn.SINGLE`）纳入内置保留名保护，避免一键清理误伤。

### Verified

- TypeScript 核心引擎单测 11/11 通过。
- Rust COM 单元测试 3/3 通过。
- 真实 WPS Office 12.1 端到端实机联调通过（附着检测、隐藏名读取、实时反查、选区读取、重命名、跨作用域迁移、内联删除）。

## [1.3.0] - 2026-11-26

### Added

- 「实时联动」模式：直连已打开的 Excel / WPS（含多进程 ROT 发现），支持一键定位跳转、实时增删改、显隐切换、安全重名与批量重命名。
- 顶栏「窗口置顶（Pin）」悬浮开关。
- 离线模式自动绕过 Windows 文件锁，并在文件正被打开时给出醒目提示与一键切换入口。

### Verified

- Vitest 10/10、Rust 3/3、前端与桌面 release 编译零错误。

## [1.2.0] - 2026-11-26

### Added

- 实时引用反查（单元格公式 / 数据验证 / 定义名称），点击任意引用可直接在表格中选中对应单元格。
- 工作簿级 ↔ 工作表级作用域自由切换。
- 批量重命名（前缀 / 后缀 / 查找替换 / 正则）、CSE 数组公式保护、`AppPerfGuard` 刷屏与重算恢复。

## [1.1.0] - 2026-11-26

### Added

- 「实时联动」（Live Link）模式首版：附着已运行的 Excel / WPS，查看含隐藏名称在内的全部定义名称。
- 窗口置顶、离线绕锁读取。

## [1.0.0] - 2026-11-26

### Added

- 首个可用版本：ZIP 级无损外科手术改写（保留样式、图表、透视表与 VBA 宏）。
- 五类健康体检与内置保留名保护。
- 彻底根除孤立 `externalLinks` 注册并重排剩余 `[n]` 索引。
- L1 + L2 引用反查与安全重命名。
- 单文件管理 + 多文件批量清理双工作台，中英双语。
