#!/usr/bin/env node
/**
 * One-command version bump: keeps package.json, src-tauri/Cargo.toml,
 * src-tauri/tauri.conf.json and src-tauri/Cargo.lock in perfect sync.
 *
 * Usage: pnpm bump 1.5.0
 */
import fs from 'node:fs';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const newVersion = process.argv[2];

if (!newVersion || !/^\d+\.\d+\.\d+$/.test(newVersion)) {
  console.error('Usage: pnpm bump <major.minor.patch>   e.g. pnpm bump 1.5.0');
  process.exit(1);
}

const targets = [];

function updateJson(relPath, keyPath) {
  const full = path.join(root, relPath);
  const raw = fs.readFileSync(full, 'utf8');
  const data = JSON.parse(raw);
  const old = data[keyPath];
  if (old === newVersion) {
    targets.push({ file: relPath, old, changed: false });
    return;
  }
  data[keyPath] = newVersion;
  fs.writeFileSync(full, JSON.stringify(data, null, 2) + '\n', 'utf8');
  targets.push({ file: relPath, old, changed: true });
}

updateJson('package.json', 'version');
updateJson('src-tauri/tauri.conf.json', 'version');

// Cargo.toml: only replace the [package] version (first occurrence)
const cargoTomlPath = path.join(root, 'src-tauri/Cargo.toml');
const cargoToml = fs.readFileSync(cargoTomlPath, 'utf8');
const pkgVersionRe = /(\[package\][\s\S]*?\nversion\s*=\s*")([^"]+)(")/;
const match = cargoToml.match(pkgVersionRe);
if (!match) {
  console.error('Could not locate [package] version in src-tauri/Cargo.toml');
  process.exit(1);
}
if (match[2] !== newVersion) {
  fs.writeFileSync(
    cargoTomlPath,
    cargoToml.replace(pkgVersionRe, `$1${newVersion}$3`),
    'utf8',
  );
  targets.push({ file: 'src-tauri/Cargo.toml', old: match[2], changed: true });
} else {
  targets.push({ file: 'src-tauri/Cargo.toml', old: match[2], changed: false });
}

// Cargo.lock: update the [[package]] entry for our own crate
const lockPath = path.join(root, 'src-tauri/Cargo.lock');
if (fs.existsSync(lockPath)) {
  const lock = fs.readFileSync(lockPath, 'utf8');
  const lockRe = /(\[\[package\]\]\nname = "sheet-name-manager"\nversion = ")([^"]+)(")/;
  const lockMatch = lock.match(lockRe);
  if (lockMatch && lockMatch[2] !== newVersion) {
    fs.writeFileSync(lockPath, lock.replace(lockRe, `$1${newVersion}$3`), 'utf8');
    targets.push({ file: 'src-tauri/Cargo.lock', old: lockMatch[2], changed: true });
  } else if (lockMatch) {
    targets.push({ file: 'src-tauri/Cargo.lock', old: lockMatch[2], changed: false });
  }
}

console.log(`\nVersion -> ${newVersion}\n`);
for (const t of targets) {
  console.log(`  ${t.changed ? '✔ updated' : '· already'}  ${t.file}  (was ${t.old})`);
}
console.log('\nNext: update CHANGELOG.md, then commit & tag:');
console.log(`  git add -A && git commit -m "chore(release): v${newVersion}"`);
console.log(`  git tag -a v${newVersion} -m "v${newVersion}" && git push --follow-tags\n`);
