#!/usr/bin/env node
/**
 * Unified Windows portable release packager used by BOTH local `pnpm pack:release`
 * and `.github/workflows/release.yml` so portable ZIP contents never drift.
 *
 * Local mode (default):
 *   - release/Office-WPS名称书签助手-vX.Y.Z.exe
 *   - release/Office-WPS名称书签助手-vX.Y.Z-Windows便携版.zip
 *   - release/SHA256SUMS-vX.Y.Z.txt
 *
 * CI mode (`--ci`):
 *   - release/sheet-name-manager-vX.Y.Z-win-x64.exe
 *   - release/sheet-name-manager-vX.Y.Z-win-x64-portable.zip
 *   - release/SHA256SUMS.txt
 *
 * Extra flags:
 *   --notes     Extract the current version section from CHANGELOG.md into release/NOTES.md
 *   --out-dir   Override output directory (default: release/)
 */
import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { zipSync } from 'fflate';

const args = process.argv.slice(2);
const isCi = args.includes('--ci');
const emitNotes = args.includes('--notes');
const outDirFlagIdx = args.indexOf('--out-dir');
const customOutDir = outDirFlagIdx >= 0 ? args[outDirFlagIdx + 1] : undefined;

const root = path.resolve(import.meta.dirname, '..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const version = pkg.version;

function resolveCargoTargetDir() {
  const candidates = [];
  if (process.env.CARGO_TARGET_DIR) {
    candidates.push(path.resolve(root, process.env.CARGO_TARGET_DIR));
  }
  try {
    const raw = execFileSync(
      'cargo',
      ['metadata', '--manifest-path', path.join(root, 'src-tauri', 'Cargo.toml'), '--no-deps', '--format-version', '1'],
      { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] },
    );
    const meta = JSON.parse(raw);
    if (meta && typeof meta.target_directory === 'string') {
      candidates.push(meta.target_directory);
    }
  } catch {
    // Fall back to default local target directory
  }
  candidates.push(path.join(root, 'src-tauri', 'target'));

  for (const dir of candidates) {
    if (fs.existsSync(path.join(dir, 'release', 'sheet-name-manager.exe'))) {
      return dir;
    }
  }
  return candidates[0];
}

const cargoTargetDir = resolveCargoTargetDir();
const srcExe = path.join(cargoTargetDir, 'release', 'sheet-name-manager.exe');
if (!fs.existsSync(srcExe)) {
  console.error(`Missing compiled executable: ${srcExe}`);
  console.error('Run "pnpm tauri:build" or "pnpm exec tauri build --no-bundle" first.');
  process.exit(1);
}

const releaseDir = customOutDir ? path.resolve(root, customOutDir) : path.join(root, 'release');
fs.mkdirSync(releaseDir, { recursive: true });

const exeBytes = fs.readFileSync(srcExe);
const exeSha256 = crypto.createHash('sha256').update(exeBytes).digest('hex');

const innerExeName = `Office-WPS名称书签助手-v${version}.exe`;
const outerExeName = isCi ? `sheet-name-manager-v${version}-win-x64.exe` : innerExeName;
const zipName = isCi
  ? `sheet-name-manager-v${version}-win-x64-portable.zip`
  : `Office-WPS名称书签助手-v${version}-Windows便携版.zip`;
const shaFileName = isCi ? 'SHA256SUMS.txt' : `SHA256SUMS-v${version}.txt`;

const versionedExePath = path.join(releaseDir, outerExeName);
fs.writeFileSync(versionedExePath, exeBytes);

const innerShaContent = `${exeSha256}  ${innerExeName}\r\n`;

const smartScreenGuide = [
  `Office·WPS 名称书签助手 v${version} — 首次启动与使用必看`,
  '================================================================',
  '',
  '【1. 直接运行】',
  `  请双击文件夹中的：${innerExeName}`,
  '  （纯绿色便携版，无需安装，不需要管理员权限，断网可用）',
  '',
  '【2. 如果首次双击弹出"Windows 已保护你的电脑"蓝框】',
  '  这是 Windows 对未购买商业签名证书的免费开源程序的标准提示。',
  '  放行只需 2 步（仅首次需要，之后不会再弹）：',
  '    ① 点击蓝框中间的「更多信息」',
  '    ② 点击下方出现的「仍要运行」',
  '',
  '【3. 详细图文教程】',
  '  请打开同目录的《使用说明书.pdf》（或在软件右上角点「使用说明」随时查看）。',
  '',
  '【4. 隐私与安全】',
  '  - 100% 本地离线处理，绝不上传任何文档或表格数据；内置「纯离线模式」开关可禁用更新检查。',
  '  - 离线导出默认生成新文件，覆盖原文件时默认自动保留 .bak 备份。',
  '  - 开源仓库与源码校验：https://github.com/baozifei123/sheet-name-manager',
  `  - SHA256 校验值：${exeSha256}`,
  '',
].join('\r\n');

const zipRoot = `Office-WPS名称书签助手-v${version}`;
const zipEntries = {
  [`${zipRoot}/${innerExeName}`]: new Uint8Array(exeBytes),
  [`${zipRoot}/双击打不开点这里看说明.txt`]: new TextEncoder().encode(smartScreenGuide),
  [`${zipRoot}/SHA256SUMS.txt`]: new TextEncoder().encode(innerShaContent),
};

const pdfGuidePath = path.join(root, 'docs', '使用说明书.pdf');
const docxGuidePath = path.join(root, 'docs', '使用说明书.docx');
if (fs.existsSync(pdfGuidePath)) {
  // PDF is already compressed internally; store at level 0 for speed & minimal overhead
  zipEntries[`${zipRoot}/使用说明书.pdf`] = [new Uint8Array(fs.readFileSync(pdfGuidePath)), { level: 0 }];
} else if (fs.existsSync(docxGuidePath)) {
  zipEntries[`${zipRoot}/使用说明书.docx`] = [new Uint8Array(fs.readFileSync(docxGuidePath)), { level: 0 }];
}

const zipBytes = zipSync(zipEntries, { level: 6 });
const zipPath = path.join(releaseDir, zipName);
fs.writeFileSync(zipPath, zipBytes);

const zipSha256 = crypto.createHash('sha256').update(zipBytes).digest('hex');

// Archive NSIS Windows installer when present (local full `tauri build`)
let installerOutPath = null;
let installerName = null;
let installerSha256 = null;
let installerBytesLen = 0;
if (!isCi) {
  const nsisDir = path.join(cargoTargetDir, 'release', 'bundle', 'nsis');
  if (fs.existsSync(nsisDir)) {
    const nsisFiles = fs
      .readdirSync(nsisDir)
      .filter((f) => f.toLowerCase().endsWith('-setup.exe') && f.includes(version));
    if (nsisFiles.length > 0) {
      const srcInstaller = path.join(nsisDir, nsisFiles[0]);
      const instBytes = fs.readFileSync(srcInstaller);
      installerBytesLen = instBytes.length;
      installerSha256 = crypto.createHash('sha256').update(instBytes).digest('hex');
      installerName = `Office-WPS名称书签助手-v${version}-Windows安装版.exe`;
      installerOutPath = path.join(releaseDir, installerName);
      fs.writeFileSync(installerOutPath, instBytes);
    }
  }
}

const outerShaLines = [
  `${exeSha256}  ${outerExeName}`,
  `${zipSha256}  ${zipName}`,
];
if (installerSha256 && installerName) {
  outerShaLines.push(`${installerSha256}  ${installerName}`);
}
outerShaLines.push('');
fs.writeFileSync(path.join(releaseDir, shaFileName), outerShaLines.join('\r\n'), 'utf8');

if (emitNotes) {
  const changelog = fs.readFileSync(path.join(root, 'CHANGELOG.md'), 'utf8');
  const escaped = version.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = new RegExp(`^## \\[${escaped}\\][^\\r\\n]*\\r?\\n([\\s\\S]*?)(?=^## \\[|\\z)`, 'm').exec(
    changelog,
  );
  const notes = match && match[1].trim() ? match[1].trim() : `Release v${version}`;
  fs.writeFileSync(path.join(releaseDir, 'NOTES.md'), `${notes}\n`, 'utf8');
}

console.log(`\n✔ Target dir  : ${cargoTargetDir}`);
console.log(`✔ Executable  : ${path.relative(root, versionedExePath)} (${(exeBytes.length / 1024 / 1024).toFixed(2)} MB)`);
console.log(`✔ Portable ZIP: ${path.relative(root, zipPath)} (${(zipBytes.length / 1024 / 1024).toFixed(2)} MB)`);
if (installerOutPath) {
  console.log(`✔ Installer   : ${path.relative(root, installerOutPath)} (${(installerBytesLen / 1024 / 1024).toFixed(2)} MB)`);
}
console.log(`✔ SHA256SUMS  : ${path.relative(root, path.join(releaseDir, shaFileName))}`);
console.log(`  EXE SHA256  : ${exeSha256}`);
console.log(`  ZIP SHA256  : ${zipSha256}`);
if (installerSha256) {
  console.log(`  NSIS SHA256 : ${installerSha256}`);
}
console.log('');
