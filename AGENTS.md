# AGENTS.md

> **演进优先原则**：极简根宪章，**不是开发禁令**。用户要求重构或扩展能力时直接推进，细节按需查阅下方参考页或 `.codegraph/`（优先 `codegraph_explore`），大部分约束交由自动化测试门禁兜底。

## 项目定位

**Office·WPS 名称书签助手**（Tauri v2 + React 19 + TS strict + Rust）：Windows 优先桌面工具，用于检查、重构、底稿直填与清理 Excel/WPS 定义名称及 Word/WPS 书签。离线走 `fflate` ZIP 外科 OOXML 改写，实时联动走 Rust STA COM 线程。

## 常用验证命令（pnpm）

```bash
pnpm test && pnpm build                                                    # 前端单测 + 类型检查 + 构建
cargo fmt --manifest-path src-tauri/Cargo.toml --check                     # Rust 格式
cargo test --manifest-path src-tauri/Cargo.toml                            # Rust 单测（含 TS↔Rust 黄金一致性）
cargo clippy --manifest-path src-tauri/Cargo.toml --all-targets -- -D warnings
pnpm tauri:dev                                                             # 桌面开发（验证 COM 实时联动）
pnpm bump <x.y.z>                                                          # 同步三处版本与 Cargo.lock
```

## 核心底线（测试不易完全兜底）

1. **原文档无损与原子写**：离线改写仅外科修改受影响 XML，其余 ZIP 条目逐字节透传；磁盘覆写走原子替换并默认留 `.bak`；实时编辑停留在内存，由用户显式保存。
2. **写前安全闸门**：保留 `refsState` 过时保护、`INDIRECT`/`LET`/`LAMBDA` 识别、内置名/受保护书签与底稿直填异常值拦截，以及跨结构 Word 书签离线只读保护。
3. **双端解析一致**：Excel 公式与 Word 域解析在 TS 与 Rust 各有一份实现，改动时同步两边并通过 `tests/fixtures/*-parity.json` 双端单测。
4. **脱敏与离线**：诊断日志与诊断包先脱敏，纯离线模式零外联；不提交 `.exe` / `release/` / `dist/`。

## 按需查阅

- 完整双引擎架构、COM 稳定性、Word 书签局部规则与发版陷阱：[`docs/AGENT_REFERENCE.md`](docs/AGENT_REFERENCE.md)
- 领域术语与架构决策：`GLOSSARY.md`、`docs/adr/`、`docs/v2.3-plan.md`
