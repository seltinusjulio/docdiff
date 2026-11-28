#!/usr/bin/env node
/**
 * Reads recent commits from git history and automatically updates CHANGELOG.md
 * following the Keep a Changelog format (in Indonesian) while preserving curated entries.
 *
 * Usage:
 *   node scripts/generate-changelog.js
 *   node scripts/generate-changelog.js --version 1.0.0
 *   node scripts/generate-changelog.js --version 1.0.0 --date 2026-11-28
 *   node scripts/generate-changelog.js --since v0.9.0 --dry-run
 */
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DEFAULT_ROOT_DIR = path.resolve(__dirname, '..');

const DEFAULT_HEADER = [
  '# Changelog',
  '',
  'Semua perubahan penting pada **DocDiff** dicatat di berkas ini mengikuti format [Keep a Changelog](https://keepachangelog.com/id/1.1.0/) dan [Semantic Versioning](https://semver.org/).',
].join('\n');

export const CATEGORY_ORDER = [
  'Ditambahkan',
  'Diperbaiki',
  'Diubah',
  'Dihapus',
  'Keamanan',
];

const IGNORE_PATTERNS = [
  /^merge\s+(pull request|branch|remote-tracking|tag)/i,
  /\[skip ci\]/i,
  /\[ci skip\]/i,
  /^chore\((?:release|changelog)\):/i,
  /^auto-update\s+changelog/i,
  /^(?:release|bump)\s+v?\d+\.\d+\.\d+/i,
];

const CONVENTIONAL_RE = /^([a-zA-Z]+)(?:\(([^)]+)\))?(!)?:\s*(.+)$/;
const HASH_TOKEN_RE = /`([0-9a-f]{7,40})`/gi;
const RELEASE_HEADING_RE = /^##\s+\[([^\]]+)\](?:\s*-\s*(.+))?$/;
const GROUP_HEADING_RE = /^###\s+(.+)$/;
const BULLET_RE = /^[-*]\s+(.+)$/;

/**
 * @typedef {{ hash: string; subject: string }} GitCommitEntry
 * @typedef {{ version: string; date?: string; groups: Map<string, string[]> }} ChangelogSection
 */

/**
 * @param {string} subject
 * @returns {boolean}
 */
export function shouldIgnoreCommit(subject) {
  const trimmed = String(subject ?? '').trim();
  if (!trimmed) return true;
  return IGNORE_PATTERNS.some((pattern) => pattern.test(trimmed));
}

/**
 * @param {string} text
 * @returns {string}
 */
function capitalizeFirst(text) {
  if (!text) return text;
  return text.charAt(0).toUpperCase() + text.slice(1);
}

/**
 * @param {string} type
 * @param {string} description
 * @returns {string}
 */
function resolveCategory(type, description) {
  const lowerType = type.toLowerCase();
  const lowerDesc = description.toLowerCase();

  if (lowerType === 'feat' || lowerType === 'add') return 'Ditambahkan';
  if (lowerType === 'fix' || lowerType === 'bugfix' || lowerType === 'hotfix') return 'Diperbaiki';
  if (lowerType === 'revert' || lowerType === 'remove') return 'Dihapus';
  if (lowerType === 'security' || lowerType === 'sec') return 'Keamanan';
  if (
    lowerType === 'perf' ||
    lowerType === 'refactor' ||
    lowerType === 'style' ||
    lowerType === 'docs' ||
    lowerType === 'build' ||
    lowerType === 'ci' ||
    lowerType === 'chore' ||
    lowerType === 'test'
  ) {
    return 'Diubah';
  }

  // Natural-language fallback for non-conventional commit messages
  if (/^(?:add|tambah|menambahkan|buat|create|implement|fitur)\b/.test(lowerDesc)) {
    return 'Ditambahkan';
  }
  if (/^(?:fix|perbaik|memperbaiki|resolve|bug|patch|hotfix)\b/.test(lowerDesc)) {
    return 'Diperbaiki';
  }
  if (/^(?:remove|delete|hapus|menghapus|revert)\b/.test(lowerDesc)) {
    return 'Dihapus';
  }
  if (/^(?:security|keamanan|vuln|cve)\b/.test(lowerDesc)) {
    return 'Keamanan';
  }
  return 'Diubah';
}

/**
 * Converts a git commit entry into a categorized Keep a Changelog bullet line.
 * @param {GitCommitEntry} commit
 * @returns {{ category: string; line: string } | null}
 */
export function classifyCommit(commit) {
  const subject = String(commit?.subject ?? '').trim();
  if (shouldIgnoreCommit(subject)) return null;

  const shortHash = String(commit?.hash ?? '')
    .trim()
    .slice(0, 7);

  let category = 'Diubah';
  let description = subject;
  let scope = '';
  let breaking = false;

  const match = subject.match(CONVENTIONAL_RE);
  if (match) {
    const [, rawType, rawScope, rawBang, rawDesc] = match;
    scope = (rawScope ?? '').trim();
    breaking = Boolean(rawBang);
    description = rawDesc.trim();
    category = resolveCategory(rawType, description);
  } else {
    category = resolveCategory('', subject);
  }

  const formattedDesc = capitalizeFirst(description.replace(/\.+$/, ''));
  const scopePrefix = scope ? `**${scope}**: ` : '';
  const breakingPrefix = breaking ? '**BREAKING**: ' : '';
  const hashSuffix = shortHash ? ` (\`${shortHash}\`)` : '';

  return {
    category,
    line: `${breakingPrefix}${scopePrefix}${formattedDesc}.${hashSuffix}`,
  };
}

/**
 * @param {string} line
 * @returns {string}
 */
function normalizeEntryText(line) {
  return line
    .replace(HASH_TOKEN_RE, '')
    .replace(/\(\s*\)/g, '')
    .replace(/[*_`]/g, '')
    .replace(/[.\s]+/g, ' ')
    .trim()
    .toLowerCase();
}

/**
 * Extracts all short commit hashes present in a markdown string.
 * @param {string} markdown
 * @returns {Set<string>}
 */
function extractExistingHashes(markdown) {
  const hashes = new Set();
  for (const match of markdown.matchAll(HASH_TOKEN_RE)) {
    hashes.add(match[1].slice(0, 7).toLowerCase());
  }
  return hashes;
}

/**
 * Parses an existing CHANGELOG.md into header text and structured release sections.
 * @param {string} markdown
 * @returns {{ header: string; sections: ChangelogSection[] }}
 */
export function parseExistingChangelog(markdown) {
  const normalized = String(markdown ?? '').replace(/\r\n/g, '\n');
  const lines = normalized.split('\n');

  /** @type {string[]} */
  const headerLines = [];
  /** @type {ChangelogSection[]} */
  const sections = [];

  /** @type {ChangelogSection | null} */
  let currentSection = null;
  /** @type {string | null} */
  let currentGroup = null;

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();

    const releaseMatch = trimmed.match(RELEASE_HEADING_RE);
    if (releaseMatch) {
      currentSection = {
        version: releaseMatch[1].trim(),
        date: releaseMatch[2]?.trim() || undefined,
        groups: new Map(),
      };
      sections.push(currentSection);
      currentGroup = null;
      continue;
    }

    if (!currentSection) {
      headerLines.push(rawLine);
      continue;
    }

    if (!trimmed) continue;

    const groupMatch = trimmed.match(GROUP_HEADING_RE);
    if (groupMatch) {
      currentGroup = groupMatch[1].trim();
      if (!currentSection.groups.has(currentGroup)) {
        currentSection.groups.set(currentGroup, []);
      }
      continue;
    }

    const bulletMatch = trimmed.match(BULLET_RE);
    if (bulletMatch) {
      if (!currentGroup) {
        currentGroup = 'Diubah';
        if (!currentSection.groups.has(currentGroup)) {
          currentSection.groups.set(currentGroup, []);
        }
      }
      currentSection.groups.get(currentGroup)?.push(bulletMatch[1].trim());
      continue;
    }

    // Continuation line for the previous bullet item
    if (currentGroup) {
      const items = currentSection.groups.get(currentGroup);
      if (items && items.length > 0) {
        items[items.length - 1] = `${items[items.length - 1]} ${trimmed}`;
      }
    }
  }

  const header = headerLines.join('\n').trim() || DEFAULT_HEADER;
  return { header, sections };
}

/**
 * @param {ChangelogSection} target
 * @param {string} category
 * @param {string} line
 * @param {Set<string>} seenTexts
 */
function appendEntryUnique(target, category, line, seenTexts) {
  const norm = normalizeEntryText(line);
  if (!norm || seenTexts.has(norm)) return;
  seenTexts.add(norm);

  if (!target.groups.has(category)) {
    target.groups.set(category, []);
  }
  target.groups.get(category)?.push(line);
}

/**
 * Serializes header + release sections back into clean Keep a Changelog markdown.
 * @param {string} header
 * @param {ChangelogSection[]} sections
 * @returns {string}
 */
export function serializeChangelog(header, sections) {
  /** @type {string[]} */
  const chunks = [header.trim()];

  for (const section of sections) {
    const heading = section.date
      ? `## [${section.version}] - ${section.date}`
      : `## [${section.version}]`;

    /** @type {string[]} */
    const sectionLines = [heading];

    // Emit canonical categories first, then any custom categories
    const orderedGroups = [
      ...CATEGORY_ORDER.filter((name) => (section.groups.get(name)?.length ?? 0) > 0),
      ...[...section.groups.keys()].filter(
        (name) => !CATEGORY_ORDER.includes(name) && (section.groups.get(name)?.length ?? 0) > 0,
      ),
    ];

    for (const groupName of orderedGroups) {
      const items = section.groups.get(groupName) ?? [];
      if (items.length === 0) continue;
      sectionLines.push('');
      sectionLines.push(`### ${groupName}`);
      for (const item of items) {
        sectionLines.push(`- ${item}`);
      }
    }

    chunks.push(sectionLines.join('\n'));
  }

  return `${chunks.join('\n\n')}\n`;
}

/**
 * Merges git commits into an existing CHANGELOG.md markdown string without losing manual notes.
 * @param {string} existingMarkdown
 * @param {GitCommitEntry[]} commits
 * @param {{ version?: string; date?: string; promoteUnreleased?: boolean }} [options]
 * @returns {{ markdown: string; addedCount: number }}
 */
export function mergeCommitsIntoChangelog(existingMarkdown, commits, options = {}) {
  const { header, sections } = parseExistingChangelog(existingMarkdown);
  const existingHashes = extractExistingHashes(existingMarkdown);

  const cleanVersion = options.version
    ? String(options.version).trim().replace(/^v/i, '')
    : '';
  const releaseDate = options.date || new Date().toISOString().slice(0, 10);
  const promoteUnreleased = options.promoteUnreleased !== false;

  // Ensure an Unreleased section reference is known
  let unreleasedIdx = sections.findIndex((s) => s.version.toLowerCase() === 'unreleased');

  /** @type {ChangelogSection} */
  let targetSection;

  if (cleanVersion) {
    const existingReleaseIdx = sections.findIndex(
      (s) => s.version.toLowerCase() === cleanVersion.toLowerCase(),
    );

    if (existingReleaseIdx !== -1) {
      targetSection = sections[existingReleaseIdx];
      if (!targetSection.date) {
        targetSection.date = releaseDate;
      }
    } else {
      targetSection = {
        version: cleanVersion,
        date: releaseDate,
        groups: new Map(),
      };
      // Insert right after [Unreleased] if present, otherwise at the top
      const insertAt = unreleasedIdx !== -1 ? unreleasedIdx + 1 : 0;
      sections.splice(insertAt, 0, targetSection);
    }

    // Promote curated Unreleased notes into the new release section
    if (promoteUnreleased && unreleasedIdx !== -1) {
      const unreleasedSection = sections[unreleasedIdx];
      const existingTargetTexts = new Set(
        [...targetSection.groups.values()].flat().map(normalizeEntryText),
      );
      for (const [groupName, items] of unreleasedSection.groups.entries()) {
        for (const item of items) {
          appendEntryUnique(targetSection, groupName, item, existingTargetTexts);
        }
      }
      // Keep [Unreleased] header clean for subsequent development commits
      unreleasedSection.groups = new Map();
    }
  } else {
    if (unreleasedIdx === -1) {
      targetSection = { version: 'Unreleased', groups: new Map() };
      sections.unshift(targetSection);
      unreleasedIdx = 0;
    } else {
      targetSection = sections[unreleasedIdx];
    }
  }

  const targetSeenTexts = new Set(
    [...targetSection.groups.values()].flat().map(normalizeEntryText),
  );

  let addedCount = 0;
  for (const commit of commits) {
    const shortHash = String(commit?.hash ?? '')
      .trim()
      .slice(0, 7)
      .toLowerCase();
    if (shortHash && existingHashes.has(shortHash)) {
      continue;
    }

    const classified = classifyCommit(commit);
    if (!classified) continue;

    const beforeCount = targetSeenTexts.size;
    appendEntryUnique(targetSection, classified.category, classified.line, targetSeenTexts);
    if (targetSeenTexts.size > beforeCount) {
      addedCount += 1;
      if (shortHash) existingHashes.add(shortHash);
    }
  }

  // Drop empty [Unreleased] section only when releasing and nothing else is under it?
  // Keep [Unreleased] only if it has items OR if there are no other sections yet.
  const finalSections = sections.filter((section) => {
    if (section.version.toLowerCase() !== 'unreleased') return true;
    const itemCount = [...section.groups.values()].reduce((sum, list) => sum + list.length, 0);
    return itemCount > 0 || sections.length === 1;
  });

  return {
    markdown: serializeChangelog(header, finalSections),
    addedCount,
  };
}

/**
 * Finds the previous semantic version tag in git history (excluding `currentVersion` if present).
 * @param {string} cwd
 * @param {string} [currentVersion]
 * @returns {string | null}
 */
export function findPreviousSemverTag(cwd, currentVersion) {
  try {
    const output = execFileSync('git', ['tag', '--list', 'v*.*.*', '--sort=-v:refname'], {
      cwd,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();

    if (!output) return null;
    const tags = output.split(/\r?\n/).map((t) => t.trim()).filter(Boolean);
    const currentTag = currentVersion
      ? `v${String(currentVersion).trim().replace(/^v/i, '')}`
      : '';

    for (const tag of tags) {
      if (currentTag && tag.toLowerCase() === currentTag.toLowerCase()) {
        continue;
      }
      return tag;
    }
    return null;
  } catch {
    return null;
  }
}

/**
 * Reads commit history from git safely without shell interpolation.
 * @param {{ cwd?: string; since?: string; maxCommits?: number; currentVersion?: string }} [options]
 * @returns {{ commits: GitCommitEntry[]; rangeLabel: string }}
 */
export function readGitCommits(options = {}) {
  const cwd = options.cwd ?? DEFAULT_ROOT_DIR;
  const maxCommits = options.maxCommits ?? 40;
  const sinceRef = options.since || findPreviousSemverTag(cwd, options.currentVersion);
  const range = sinceRef ? `${sinceRef}..HEAD` : 'HEAD';

  try {
    const args = [
      'log',
      range,
      '--no-merges',
      `-n`,
      String(maxCommits),
      '--pretty=format:%h%x1f%s',
    ];
    const output = execFileSync('git', args, {
      cwd,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();

    if (!output) {
      return { commits: [], rangeLabel: range };
    }

    const commits = output
      .split(/\r?\n/)
      .map((line) => {
        const [hash, ...rest] = line.split('\x1f');
        return {
          hash: (hash ?? '').trim(),
          subject: rest.join('\x1f').trim(),
        };
      })
      .filter((entry) => entry.hash && entry.subject);

    return { commits, rangeLabel: range };
  } catch {
    return { commits: [], rangeLabel: 'none' };
  }
}

/**
 * Parses CLI flags for `scripts/generate-changelog.js`.
 * @param {string[]} argv
 */
function parseCliArgs(argv) {
  const opts = {
    version: '',
    date: '',
    since: '',
    maxCommits: 40,
    changelogPath: path.join(DEFAULT_ROOT_DIR, 'CHANGELOG.md'),
    promoteUnreleased: true,
    dryRun: false,
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--version' && argv[i + 1]) {
      opts.version = argv[++i];
    } else if (arg === '--date' && argv[i + 1]) {
      opts.date = argv[++i];
    } else if (arg === '--since' && argv[i + 1]) {
      opts.since = argv[++i];
    } else if (arg === '--max-commits' && argv[i + 1]) {
      const parsed = Number.parseInt(argv[++i], 10);
      if (Number.isFinite(parsed) && parsed > 0) opts.maxCommits = parsed;
    } else if (arg === '--changelog' && argv[i + 1]) {
      opts.changelogPath = path.resolve(argv[++i]);
    } else if (arg === '--no-promote-unreleased') {
      opts.promoteUnreleased = false;
    } else if (arg === '--dry-run') {
      opts.dryRun = true;
    }
  }

  return opts;
}

function runCli() {
  const opts = parseCliArgs(process.argv.slice(2));
  const existing = fs.existsSync(opts.changelogPath)
    ? fs.readFileSync(opts.changelogPath, 'utf8')
    : `${DEFAULT_HEADER}\n\n## [Unreleased]\n`;

  const { commits, rangeLabel } = readGitCommits({
    cwd: DEFAULT_ROOT_DIR,
    since: opts.since || undefined,
    maxCommits: opts.maxCommits,
    currentVersion: opts.version || undefined,
  });

  const { markdown, addedCount } = mergeCommitsIntoChangelog(existing, commits, {
    version: opts.version || undefined,
    date: opts.date || undefined,
    promoteUnreleased: opts.promoteUnreleased,
  });

  if (opts.dryRun) {
    process.stdout.write(markdown);
    return;
  }

  if (markdown !== existing) {
    fs.writeFileSync(opts.changelogPath, markdown, 'utf8');
    console.log(
      `CHANGELOG.md diperbarui (${addedCount} commit baru dari rentang ${rangeLabel}${
        opts.version ? `, rilis v${opts.version.replace(/^v/i, '')}` : ''
      }).`,
    );
  } else {
    console.log(`CHANGELOG.md sudah mutakhir (tidak ada commit baru dari rentang ${rangeLabel}).`);
  }
}

const isDirectRun =
  typeof process !== 'undefined' &&
  process.argv[1] &&
  path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);

if (isDirectRun) {
  runCli();
}
