# 表格名称管理器 / Sheet Name Manager

[![CI](https://github.com/baozifei123/sheet-name-manager/actions/workflows/ci.yml/badge.svg)](https://github.com/baozifei123/sheet-name-manager/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/baozifei123/sheet-name-manager)](https://github.com/baozifei123/sheet-name-manager/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

Excel / WPS 通用的离线无损「名称管理器（Defined Names）」桌面软件（基于 Tauri v2 + React 19 + TypeScript）。

> **下载**：前往 [Releases](https://github.com/baozifei123/sheet-name-manager/releases) 下载最新的 `sheet-name-manager-vX.Y.Z-win-x64.exe`，双击即用，无需安装。

## 核心能力

- **实时联动模式（直连正在打开的 Excel / WPS）**：通过 Windows 原生 COM 直接附着已打开的工作簿（无需关闭表格），支持查看隐藏名称、一键定位跳转选中单元格区域、实时增删改与公式同步重命名、安全修改在内存（不自动覆盖硬盘，不保存关闭即可撤回），并配顶栏「窗口置顶」悬浮开关与「一键转入离线深度体检」。
- **100% 本地无损外科手术写回（离线模式）**：基于 ZIP 级按需重写，仅修改发生变化的 XML（`xl/workbook.xml`、受影响的 `sheet*.xml` / `chart*.xml`），完整原字节保留样式、主题、图片、透视表与 VBA 宏（`vbaProject.bin`）；读取时自动绕过 Windows 文件锁并在文件正打开时给出醒目提示。
- **5 类健康体检 + 内置保留名保护**：自动识别报错/断链（`#REF!` / `#NAME?` 等）、外部工作簿链接（`[xxx.xlsx]`）、隐藏名称（`hidden="1"`）、未被引用孤儿名称、跨作用域同名冲突，并默认保护 `_xlnm.Print_Area` / `_xlnm.Print_Titles` / `_xlnm._FilterDatabase` 等内置名称。
- **彻底根除幽灵外部链接弹窗**：删除外部链接名称后，若全工作簿已无任何引用，自动清理 `xl/externalLinks/externalLink*.xml` 及其在 `workbook.xml`、`.rels`、`[Content_Types].xml` 中的注册，并自动重排剩余 `[n]` 索引。
- **L1 + L2 引用反查与安全重命名**：通过 Excel 公式词法分析器反查单元格公式、其他名称、数据验证、条件格式、图表系列公式（`<c:f>`）及透视表数据源引用；重命名/批量重命名时同步改写 L1 + 图表公式（透视表引用高亮提示），并自动设置 `fullCalcOnLoad="1"`。
- **双工作台 + 双语支持**：单文件精细管理（支持 CSV/JSON 导入导出、正则筛选、高危删除二次确认）+ 多文件/整文件夹批量体检清理与报告导出（Markdown/CSV），内置简体中文 / English 一键切换。

## 运行与开发

```bash
# 安装依赖
pnpm install

# 运行核心引擎测试
pnpm test

# 启动桌面端开发模式
pnpm tauri:dev

# 仅启动浏览器预览模式
pnpm dev

# 编译独立桌面可执行文件 (.exe)
pnpm exec tauri build --no-bundle

# 打包安装包 (NSIS)
pnpm tauri:build
```

## 支持格式

- 原生支持：`.xlsx`、`.xlsm`、`.xltx`、`.xltm`
- 老旧 `.xls`、加密工作簿或 `.xlsb` 会给出明确转换提示，不强制破坏原文件。

## 版本管理与发布

三处版本号（`package.json` / `src-tauri/Cargo.toml` / `src-tauri/tauri.conf.json`）通过脚本保持同步：

```bash
pnpm bump 1.5.0        # 同步三处版本号（含 Cargo.lock）
# 编辑 CHANGELOG.md 记录本版变化
git add -A && git commit -m "chore(release): v1.5.0"
git tag -a v1.5.0 -m "v1.5.0"
git push --follow-tags
```

推送 `v*` 标签后，GitHub Actions 会自动运行全量测试、编译 Windows 可执行文件、
生成 `SHA256SUMS.txt` 并发布到 [Releases](https://github.com/baozifei123/sheet-name-manager/releases)。

- 分支策略：`main` 始终可发布；功能/修复走 `feat/*`、`fix/*`、`docs/*` 短分支。
- 提交规范：[Conventional Commits](https://www.conventionalcommits.org/zh-hans/)。
- 二进制文件（`.exe`、`release/`、`src-tauri/target/`）永不进入 Git 历史。
