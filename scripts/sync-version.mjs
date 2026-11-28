#!/usr/bin/env node
/**
 * Synchronizes semantic version (X.Y.Z) across package.json, src-tauri/tauri.conf.json,
 * and src-tauri/Cargo.toml, or extracts a version section from CHANGELOG.md for GitHub Releases.
 *
 * Usage:
 *   node scripts/sync-version.mjs 1.0.0
 *   node scripts/sync-version.mjs --extract-changelog 1.0.0
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');

const SEMVER_RE = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/;

function normalizeVersion(raw) {
  const cleaned = String(raw ?? '').trim().replace(/^v/i, '');
  if (!SEMVER_RE.test(cleaned)) {
    throw new Error(`Format versi tidak valid: "${raw}". Gunakan SemVer seperti 1.0.0 atau v1.0.0.`);
  }
  return cleaned;
}

function syncVersionFiles(version) {
  // 1. package.json
  const pkgPath = path.join(rootDir, 'package.json');
  const pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8'));
  pkg.version = version;
  fs.writeFileSync(pkgPath, `${JSON.stringify(pkg, null, 2)}\n`, 'utf8');

  // 2. src-tauri/tauri.conf.json
  const tauriConfPath = path.join(rootDir, 'src-tauri', 'tauri.conf.json');
  if (fs.existsSync(tauriConfPath)) {
    const conf = JSON.parse(fs.readFileSync(tauriConfPath, 'utf8'));
    conf.version = version;
    fs.writeFileSync(tauriConfPath, `${JSON.stringify(conf, null, 2)}\n`, 'utf8');
  }

  // 3. src-tauri/Cargo.toml (replace only package version line under [package])
  const cargoPath = path.join(rootDir, 'src-tauri', 'Cargo.toml');
  if (fs.existsSync(cargoPath)) {
    const cargo = fs.readFileSync(cargoPath, 'utf8');
    const updated = cargo.replace(
      /(^\[package\][\s\S]*?^version\s*=\s*")[^"]+(")/m,
      `$1${version}$2`,
    );
    fs.writeFileSync(cargoPath, updated, 'utf8');
  }

  console.log(`Versi disinkronkan ke ${version}`);
}

function extractChangelogSection(version) {
  const changelogPath = path.join(rootDir, 'CHANGELOG.md');
  if (!fs.existsSync(changelogPath)) return '';

  const content = fs.readFileSync(changelogPath, 'utf8').replace(/\r\n/g, '\n');
  const escaped = version.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const headingRe = new RegExp(`^##\\s+\\[?v?${escaped}\\]?(?:\\s*-.*)?$`, 'm');
  const match = headingRe.exec(content);
  if (!match) return '';

  const start = match.index + match[0].length;
  const rest = content.slice(start);
  const nextHeading = /^##\s+/m.exec(rest);
  const body = (nextHeading ? rest.slice(0, nextHeading.index) : rest).trim();
  return body;
}

const args = process.argv.slice(2);
if (args[0] === '--extract-changelog') {
  const version = normalizeVersion(args[1]);
  const section = extractChangelogSection(version);
  if (section) {
    process.stdout.write(`${section}\n`);
  }
} else if (args[0]) {
  const version = normalizeVersion(args[0]);
  syncVersionFiles(version);
} else {
  console.error('Usage: node scripts/sync-version.mjs <version> | --extract-changelog <version>');
  process.exit(1);
}
