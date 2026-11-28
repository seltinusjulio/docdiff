#!/usr/bin/env node
/**
 * Calculates the next Semantic Version (X.Y.Z) automatically from git commits
 * since the latest SemVer tag (or package.json baseline when no tags exist).
 *
 * Bump rules:
 *   - BREAKING CHANGE or `<type>!:`  -> major
 *   - `feat:` or feature lead        -> minor
 *   - `fix:` or any other code commit -> patch
 *   - no eligible commits            -> none
 *
 * Usage:
 *   node scripts/next-version.mjs
 *   node scripts/next-version.mjs --json
 */
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { shouldIgnoreCommit } from './generate-changelog.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DEFAULT_ROOT_DIR = path.resolve(__dirname, '..');

const SEMVER_RE = /^v?(\d+)\.(\d+)\.(\d+)(?:-[0-9A-Za-z.-]+)?$/;
const BREAKING_SUBJECT_RE = /^[a-zA-Z]+(?:\([^)]+\))?!:/;
const BREAKING_BODY_RE = /^BREAKING[ -]CHANGE:/m;
const FEAT_SUBJECT_RE = /^feat(?:\([^)]+\))?:/i;
const NATURAL_FEAT_RE = /^(?:add|tambah|menambahkan|buat|create|implement|fitur)\b/i;

/**
 * @typedef {'major' | 'minor' | 'patch' | 'none'} BumpLevel
 * @typedef {{ hash: string; subject: string; body?: string }} CommitMessage
 */

/**
 * Parses a SemVer string into numeric major/minor/patch parts.
 * @param {string} raw
 * @returns {{ major: number; minor: number; patch: number }}
 */
export function parseSemver(raw) {
  const match = String(raw ?? '').trim().match(SEMVER_RE);
  if (!match) {
    throw new Error(`Format SemVer tidak valid: "${raw}"`);
  }
  return {
    major: Number.parseInt(match[1], 10),
    minor: Number.parseInt(match[2], 10),
    patch: Number.parseInt(match[3], 10),
  };
}

/**
 * Compares two SemVer strings (`> 0` if `a > b`, `< 0` if `a < b`, `0` if equal).
 * @param {string} a
 * @param {string} b
 * @returns {number}
 */
export function compareSemver(a, b) {
  const pa = parseSemver(a);
  const pb = parseSemver(b);
  if (pa.major !== pb.major) return pa.major - pb.major;
  if (pa.minor !== pb.minor) return pa.minor - pb.minor;
  return pa.patch - pb.patch;
}

/**
 * Bumps a base SemVer string by `level`.
 * @param {string} baseVersion
 * @param {BumpLevel} level
 * @returns {string}
 */
export function bumpSemver(baseVersion, level) {
  const { major, minor, patch } = parseSemver(baseVersion);
  if (level === 'major') return `${major + 1}.0.0`;
  if (level === 'minor') return `${major}.${minor + 1}.0`;
  if (level === 'patch') return `${major}.${minor}.${patch + 1}`;
  return `${major}.${minor}.${patch}`;
}

/**
 * Determines the required SemVer bump level from a list of commits.
 * @param {CommitMessage[]} commits
 * @returns {{ bump: BumpLevel; eligibleCount: number }}
 */
export function determineBumpLevel(commits) {
  /** @type {BumpLevel} */
  let bump = 'none';
  let eligibleCount = 0;

  for (const commit of commits) {
    const subject = String(commit?.subject ?? '').trim();
    const body = String(commit?.body ?? '').trim();
    if (shouldIgnoreCommit(subject)) continue;

    eligibleCount += 1;

    if (BREAKING_SUBJECT_RE.test(subject) || BREAKING_BODY_RE.test(body)) {
      bump = 'major';
      continue;
    }

    if (bump !== 'major' && (FEAT_SUBJECT_RE.test(subject) || NATURAL_FEAT_RE.test(subject))) {
      bump = 'minor';
      continue;
    }

    if (bump === 'none') {
      bump = 'patch';
    }
  }

  return { bump, eligibleCount };
}

/**
 * Reads the latest SemVer tag (`vX.Y.Z`) from git history, or null if none exist.
 * @param {string} cwd
 * @returns {string | null}
 */
export function getLatestSemverTag(cwd) {
  try {
    const output = execFileSync('git', ['tag', '--list', 'v*.*.*', '--sort=-v:refname'], {
      cwd,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
    if (!output) return null;
    const tags = output
      .split(/\r?\n/)
      .map((t) => t.trim())
      .filter((t) => SEMVER_RE.test(t));
    return tags[0] ?? null;
  } catch {
    return null;
  }
}

/**
 * Reads commits (subject + body) since `sinceTag` (or `HEAD` when null).
 * @param {string} cwd
 * @param {string | null} sinceTag
 * @returns {CommitMessage[]}
 */
export function readCommitsSinceTag(cwd, sinceTag) {
  const range = sinceTag ? `${sinceTag}..HEAD` : 'HEAD';
  try {
    const output = execFileSync(
      'git',
      ['log', range, '--no-merges', '-n', '100', '--pretty=format:%h%x1f%s%x1f%b%x1e'],
      {
        cwd,
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'ignore'],
      },
    ).trim();

    if (!output) return [];

    return output
      .split('\x1e')
      .map((record) => record.trim())
      .filter(Boolean)
      .map((record) => {
        const [hash, subject, ...bodyParts] = record.split('\x1f');
        return {
          hash: (hash ?? '').trim(),
          subject: (subject ?? '').trim(),
          body: bodyParts.join('\x1f').trim(),
        };
      })
      .filter((c) => c.hash && c.subject);
  } catch {
    return [];
  }
}

/**
 * Computes the next release plan for a repository directory.
 * @param {string} [cwd]
 */
export function computeNextRelease(cwd = DEFAULT_ROOT_DIR) {
  const pkgPath = path.join(cwd, 'package.json');
  const pkgVersion = fs.existsSync(pkgPath)
    ? String(JSON.parse(fs.readFileSync(pkgPath, 'utf8')).version || '0.1.0')
    : '0.1.0';

  const latestTag = getLatestSemverTag(cwd);
  const tagVersion = latestTag ? latestTag.replace(/^v/i, '') : null;

  let baseVersion = pkgVersion;
  if (tagVersion && compareSemver(tagVersion, baseVersion) > 0) {
    baseVersion = tagVersion;
  }

  const commits = readCommitsSinceTag(cwd, latestTag);
  const { bump, eligibleCount } = determineBumpLevel(commits);
  const nextVersion = bump === 'none' ? baseVersion : bumpSemver(baseVersion, bump);

  return {
    baseVersion,
    latestTag,
    bump,
    nextVersion,
    eligibleCount,
  };
}

function runCli() {
  const args = new Set(process.argv.slice(2));
  const result = computeNextRelease(DEFAULT_ROOT_DIR);

  if (args.has('--json')) {
    process.stdout.write(`${JSON.stringify(result)}\n`);
    return;
  }

  if (result.bump === 'none') {
    console.log(`Tidak ada commit baru untuk dirilis (versi saat ini: v${result.baseVersion}).`);
    return;
  }

  process.stdout.write(`${result.nextVersion}\n`);
}

const isDirectRun =
  typeof process !== 'undefined' &&
  process.argv[1] &&
  path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);

if (isDirectRun) {
  runCli();
}
