#!/usr/bin/env node
/**
 * Packages versioned portable Windows release artifacts into release/:
 *   1. release/Office-WPS名称书签助手-vX.Y.Z.exe
 *   2. release/Office-WPS名称书签助手-vX.Y.Z-Windows便携版.zip
 *      (contains versioned .exe + 使用说明书.pdf/docx + 双击打不开点这里看说明.txt + SHA256SUMS.txt)
 *
 * Usage: pnpm pack:release
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { zipSync } from 'fflate';

const root = path.resolve(import.meta.dirname, '..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const version = pkg.version;

const srcExe = path.join(root, 'src-tauri', 'target', 'release', 'sheet-name-manager.exe');
if (!fs.existsSync(srcExe)) {
  console.error(`Missing compiled executable: ${srcExe}`);
  console.error('Run "pnpm exec tauri build --no-bundle" first.');
  process.exit(1);
}

const releaseDir = path.join(root, 'release');
fs.mkdirSync(releaseDir, { recursive: true });

const exeName = `Office-WPS名称书签助手-v${version}.exe`;
const versionedExePath = path.join(releaseDir, exeName);
const exeBytes = fs.readFileSync(srcExe);
fs.writeFileSync(versionedExePath, exeBytes);

const sha256 = crypto.createHash('sha256').update(exeBytes).digest('hex');
const shaContent = `${sha256}  ${exeName}\r\n`;

const smartScreenGuide = [
  `Office·WPS 名称书签助手 v${version} — 首次启动与使用必看`,
  '================================================================',
  '',
  '【1. 直接运行】',
  `  请双击文件夹中的：${exeName}`,
  '  （纯绿色便携版，无需安装，不需要管理员权限，断网可用）',
  '',
  '【2. 如果首次双击弹出“Windows 已保护你的电脑”蓝框】',
  '  这是 Windows 对未购买商业签名证书的免费开源程序的标准提示。',
  '  放行只需 2 步（仅首次需要，之后不会再弹）：',
  '    ① 点击蓝框中间的「更多信息」',
  '    ② 点击下方出现的「仍要运行」',
  '',
  '【3. 详细图文教程】',
  '  请打开同目录的《使用说明书.pdf》（或在软件右上角点「使用说明」随时查看）。',
  '',
  '【4. 隐私与安全】',
  '  - 100% 本地离线运行，绝不上传任何文档或表格数据。',
  '  - 离线导出默认生成新文件，永不静默覆盖原文件。',
  '  - 开源仓库与源码校验：https://github.com/baozifei123/sheet-name-manager',
  `  - SHA256 校验值：${sha256}`,
  '',
].join('\r\n');

const zipRoot = `Office-WPS名称书签助手-v${version}`;
const zipEntries = {
  [`${zipRoot}/${exeName}`]: new Uint8Array(exeBytes),
  [`${zipRoot}/双击打不开点这里看说明.txt`]: new TextEncoder().encode(smartScreenGuide),
  [`${zipRoot}/SHA256SUMS.txt`]: new TextEncoder().encode(shaContent),
};

const pdfGuidePath = path.join(root, 'docs', '使用说明书.pdf');
const docxGuidePath = path.join(root, 'docs', '使用说明书.docx');
if (fs.existsSync(pdfGuidePath)) {
  zipEntries[`${zipRoot}/使用说明书.pdf`] = new Uint8Array(fs.readFileSync(pdfGuidePath));
} else if (fs.existsSync(docxGuidePath)) {
  zipEntries[`${zipRoot}/使用说明书.docx`] = new Uint8Array(fs.readFileSync(docxGuidePath));
}

const zipBytes = zipSync(zipEntries, { level: 6 });
const zipName = `Office-WPS名称书签助手-v${version}-Windows便携版.zip`;
const zipPath = path.join(releaseDir, zipName);
fs.writeFileSync(zipPath, zipBytes);

// Also write per-version SHA256 file in release/
fs.writeFileSync(path.join(releaseDir, `SHA256SUMS-v${version}.txt`), shaContent, 'utf8');

console.log(`\n✔ Versioned EXE : release/${exeName} (${(exeBytes.length / 1024 / 1024).toFixed(2)} MB)`);
console.log(`✔ Portable ZIP  : release/${zipName} (${(zipBytes.length / 1024 / 1024).toFixed(2)} MB)`);
console.log(`✔ SHA256        : ${sha256}\n`);
