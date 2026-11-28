import { describe, expect, it } from 'vitest';
import {
  classifyCommit,
  mergeCommitsIntoChangelog,
  shouldIgnoreCommit,
} from '../../scripts/generate-changelog.js';
import { parseChangelogMarkdown } from './changelogParser';

describe('scripts/generate-changelog.js', () => {
  it('classifies conventional and natural-language commits into Indonesian Keep a Changelog groups', () => {
    expect(
      classifyCommit({ hash: 'a1b2c3d4', subject: 'feat(pdf): tambah orientasi lanskap' }),
    ).toEqual({
      category: 'Ditambahkan',
      line: '**pdf**: Tambah orientasi lanskap. (`a1b2c3d`)',
    });

    expect(
      classifyCommit({ hash: 'f00ba77', subject: 'fix: perbaiki posisi gulir saat pindah tab' }),
    ).toEqual({
      category: 'Diperbaiki',
      line: 'Perbaiki posisi gulir saat pindah tab. (`f00ba77`)',
    });

    expect(
      classifyCommit({ hash: '9988776', subject: 'Hapus dependensi lama yang tidak terpakai' }),
    ).toEqual({
      category: 'Dihapus',
      line: 'Hapus dependensi lama yang tidak terpakai. (`9988776`)',
    });

    expect(shouldIgnoreCommit('Merge pull request #12 from user/feat')).toBe(true);
    expect(shouldIgnoreCommit('chore(changelog): update CHANGELOG.md [skip ci]')).toBe(true);
    expect(classifyCommit({ hash: '1234567', subject: 'chore(release): v1.0.0' })).toBeNull();
  });

  it('appends new commits into Unreleased without duplicating existing hashes or losing curated notes', () => {
    const existing = `# Changelog

Ringkasan perubahan DocDiff.

## [Unreleased]

### Ditambahkan
- Catatan manual yang sudah ditulis sebelumnya.
- Fitur lama dari git. (\`111aaaa\`)
`;

    const commits = [
      { hash: '111aaaa', subject: 'feat: fitur lama dari git' },
      { hash: '222bbbb', subject: 'fix(parser): tangani font embedded kosong' },
      { hash: '333cccc', subject: 'Merge branch main into feat' },
    ];

    const first = mergeCommitsIntoChangelog(existing, commits);
    expect(first.addedCount).toBe(1);
    expect(first.markdown).toContain('- Catatan manual yang sudah ditulis sebelumnya.');
    expect(first.markdown).toContain('**parser**: Tangani font embedded kosong. (`222bbbb`)');
    expect(first.markdown).not.toContain('Merge branch');

    // Re-running with the same commits is strictly idempotent
    const second = mergeCommitsIntoChangelog(first.markdown, commits);
    expect(second.addedCount).toBe(0);
    expect(second.markdown).toBe(first.markdown);
  });

  it('promotes Unreleased entries into a dated version section and remains compatible with in-app parser', () => {
    const existing = `# Changelog

Ringkasan perubahan DocDiff.

## [Unreleased]

### Ditambahkan
- Rilis desktop Windows Portable berbasis Tauri v2.

## [0.1.0] - 2026-10-01

### Ditambahkan
- Rilis awal DocDiff.
`;

    const commits = [
      { hash: 'abc1234', subject: 'feat(ui): tambah modal changelog di dalam aplikasi' },
      { hash: 'def5678', subject: 'fix: perbaiki loading paralel dokumen A dan B' },
    ];

    const { markdown, addedCount } = mergeCommitsIntoChangelog(existing, commits, {
      version: '1.0.0',
      date: '2026-11-28',
    });

    expect(addedCount).toBe(2);
    expect(markdown).toContain('## [1.0.0] - 2026-11-28');
    expect(markdown).toContain('- Rilis desktop Windows Portable berbasis Tauri v2.');
    expect(markdown).toContain('**ui**: Tambah modal changelog di dalam aplikasi. (`abc1234`)');
    expect(markdown).toContain('- Perbaiki loading paralel dokumen A dan B. (`def5678`)');
    expect(markdown).toContain('## [0.1.0] - 2026-10-01');

    // Verify in-app changelog parser reads the generated markdown cleanly
    const parsed = parseChangelogMarkdown(markdown);
    expect(parsed.releases.map((r) => r.version)).toEqual(['1.0.0', '0.1.0']);
    expect(parsed.releases[0].date).toBe('2026-11-28');
  });
});
