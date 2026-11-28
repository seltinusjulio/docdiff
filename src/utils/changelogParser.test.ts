import { describe, expect, it } from 'vitest';
import { APP_VERSION, CHANGELOG_MARKDOWN } from './appMeta';
import {
  countReleaseEntries,
  parseChangelogMarkdown,
  parseInlineMarkdown,
} from './changelogParser';

describe('changelogParser', () => {
  it('parses Keep a Changelog sections, dates, groups, and bullet items', () => {
    const sample = `# Changelog

Catatan perubahan proyek.

## [Unreleased]

### Ditambahkan
- Fitur **ekspor PDF** baru dengan \`jsPDF\`.

## [1.0.0] - 2026-11-28

### Diperbaiki
- Perbaikan tata letak tabel
  pada layar kecil.

[unreleased]: https://example.com/compare/v1.0.0...HEAD
`;

    const doc = parseChangelogMarkdown(sample);
    expect(doc.title).toBe('Changelog');
    expect(doc.intro).toBe('Catatan perubahan proyek.');
    expect(doc.releases).toHaveLength(2);

    expect(doc.releases[0].version).toBe('Unreleased');
    expect(doc.releases[0].isUnreleased).toBe(true);
    expect(doc.releases[0].groups[0].heading).toBe('Ditambahkan');
    expect(doc.releases[0].groups[0].items).toEqual(['Fitur **ekspor PDF** baru dengan `jsPDF`.']);
    expect(countReleaseEntries(doc.releases[0])).toBe(1);

    expect(doc.releases[1].version).toBe('1.0.0');
    expect(doc.releases[1].date).toBe('2026-11-28');
    expect(doc.releases[1].isUnreleased).toBe(false);
    expect(doc.releases[1].groups[0].items).toEqual(['Perbaikan tata letak tabel pada layar kecil.']);
  });

  it('parses inline bold, italic, code, and safe http/https links while rejecting unsafe URLs', () => {
    const tokens = parseInlineMarkdown(
      'Gunakan **DocDiff** (`v0.1.0`) untuk *offline* — lihat [SemVer](https://semver.org/) atau [bahaya](javascript:alert(1)).',
    );

    expect(tokens).toEqual([
      { type: 'text', value: 'Gunakan ' },
      { type: 'bold', value: 'DocDiff' },
      { type: 'text', value: ' (' },
      { type: 'code', value: 'v0.1.0' },
      { type: 'text', value: ') untuk ' },
      { type: 'italic', value: 'offline' },
      { type: 'text', value: ' — lihat ' },
      { type: 'link', label: 'SemVer', href: 'https://semver.org/' },
      { type: 'text', value: ' atau ' },
      { type: 'text', value: 'bahaya' },
      { type: 'text', value: '.' },
    ]);
  });

  it('parses bundled CHANGELOG.md and exposes valid SemVer APP_VERSION from package.json', () => {
    expect(APP_VERSION).toMatch(/^\d+\.\d+\.\d+/);
    const parsed = parseChangelogMarkdown(CHANGELOG_MARKDOWN);
    expect(parsed.releases.length).toBeGreaterThan(0);
    expect(countReleaseEntries(parsed.releases[0])).toBeGreaterThan(0);
  });
});
