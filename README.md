# Office·WPS 名称书签助手 / Office & WPS Name & Bookmark Assistant

[![CI](https://github.com/baozifei123/sheet-name-manager/actions/workflows/ci.yml/badge.svg)](https://github.com/baozifei123/sheet-name-manager/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/baozifei123/sheet-name-manager)](https://github.com/baozifei123/sheet-name-manager/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

Microsoft Office（Excel / Word）与 WPS Office（表格 / 文字）通用的离线无损 + 实时联动「定义名称与文档书签」桌面管理器（基于 Tauri v2 + React 19 + TypeScript）。

> **下载**：前往 [Releases](https://github.com/baozifei123/sheet-name-manager/releases) 下载最新的 `sheet-name-manager-vX.Y.Z-win-x64.exe`，双击即用，无需安装。

## 核心能力

- **Excel / WPS 表格 — 定义名称管理**：
  - 实时联动（直连已打开表格，ROT 多进程发现、`SAFEARRAY` 极速反查、点击直跳单元格、工作簿↔工作表作用域自由切换、选区新建、公式内联还原安全删除）。
  - 离线无损外科手术写回（原字节保留样式/图表/透视表/VBA 宏、5 类体检、根除孤立 `externalLinks` 弹窗、L1+L2 全量反查覆盖 `x14`/迷你图/控件/查询表/透视表）。
- **Word / WPS 文字 — 文档书签管理**：
  - 实时联动（直连已打开文档、读取隐藏书签与页码、一键滚动定位、点交叉引用跳转、在当前选区打书签、实时重命名与正文填值刷新域）。
  - 离线无损 DOCX 外科手术引擎（区分受保护目录书签 `_Toc*`/`_Ref*` 与粘贴垃圾 `_Hlk*`/`_GoBack`/`OLE_LINK*`、多段复杂域状态机反查与悬空断链检测、单段落书签样式继承填值与 CSV/JSON 批量模板填值、跨结构防排版损坏保护）。
- **混合批处理 + 双语 + 窗口置顶**：一次扫文件夹同时处理表格与文档，支持简体中文 / English 切换与顶栏窗口置顶悬浮。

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

- 表格：`.xlsx`、`.xlsm`、`.xltx`、`.xltm`（老旧 `.xls`/`.xlsb` 可通过「实时联动」操作，离线模式给出明确提示）
- 文档：`.docx`、`.docm`、`.dotx`、`.dotm`（老旧 `.doc` 可通过「实时联动」操作，离线模式给出明确提示）

## 版本管理与分发

三处版本号（`package.json` / `src-tauri/Cargo.toml` / `src-tauri/tauri.conf.json`）通过脚本保持同步：

```bash
pnpm bump 2.2.0                  # 同步版本号（含 Cargo.lock）
pnpm docs:build                  # 更新生成 docs/使用说明书.docx 与 .pdf
pnpm exec tauri build --no-bundle
pnpm pack:release                # 生成带版本号 .exe 与便携分发 .zip（位于 release/）
# 更新 CHANGELOG.md 后提交并打标签：
git add -A && git commit -m "chore(release): v2.2.0"
git tag -a v2.2.0 -m "v2.2.0" && git push origin main --follow-tags
```

- **国内微信/钉钉/网盘分发**：直接发送 `release/Office-WPS名称书签助手-vX.Y.Z-Windows便携版.zip`（内含带版本号 `.exe`、`使用说明书.pdf` 与首次放行指引，不会被聊天软件拦截改名）。
- **公开长期归档**：推送 `v*` 标签后，GitHub Actions 自动构建并上传单文件 `.exe`、便携 `.zip` 与 `SHA256SUMS.txt` 到 [Releases](https://github.com/baozifei123/sheet-name-manager/releases)。
- 详细面向办公用户的分步教程见 [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md) 或直接下载 [`docs/使用说明书.pdf`](docs/使用说明书.pdf)。
