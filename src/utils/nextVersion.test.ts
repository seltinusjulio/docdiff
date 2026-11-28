import { describe, expect, it } from 'vitest';
import {
  bumpSemver,
  compareSemver,
  determineBumpLevel,
  parseSemver,
} from '../../scripts/next-version.mjs';

describe('scripts/next-version.mjs', () => {
  it('parses, compares, and bumps SemVer versions accurately', () => {
    expect(parseSemver('v1.2.3')).toEqual({ major: 1, minor: 2, patch: 3 });
    expect(compareSemver('1.2.0', '1.1.9')).toBeGreaterThan(0);
    expect(compareSemver('0.1.0', '0.1.0')).toBe(0);

    expect(bumpSemver('0.1.0', 'patch')).toBe('0.1.1');
    expect(bumpSemver('0.1.4', 'minor')).toBe('0.2.0');
    expect(bumpSemver('0.2.4', 'major')).toBe('1.0.0');
    expect(bumpSemver('1.2.3', 'none')).toBe('1.2.3');
  });

  it('determines major, minor, patch, and none bump levels while skipping automated commits', () => {
    expect(
      determineBumpLevel([
        { hash: '111aaaa', subject: 'chore(changelog): update CHANGELOG.md [skip ci]' },
        { hash: '222bbbb', subject: 'Merge pull request #5 from user/main' },
      ]),
    ).toEqual({ bump: 'none', eligibleCount: 0 });

    expect(
      determineBumpLevel([
        { hash: '333cccc', subject: 'fix(scroll): perbaiki lompatan virtual scroll' },
        { hash: '444dddd', subject: 'refactor: rapikan helper parser' },
      ]),
    ).toEqual({ bump: 'patch', eligibleCount: 2 });

    expect(
      determineBumpLevel([
        { hash: '555eeee', subject: 'fix: perbaiki tampilan font' },
        { hash: '666ffff', subject: 'feat(ui): tambah modal changelog' },
      ]),
    ).toEqual({ bump: 'minor', eligibleCount: 2 });

    expect(
      determineBumpLevel([
        { hash: '777aaaa', subject: 'feat(engine)!: ubah format output worker' },
      ]),
    ).toEqual({ bump: 'major', eligibleCount: 1 });

    expect(
      determineBumpLevel([
        {
          hash: '888bbbb',
          subject: 'refactor: ganti struktur api',
          body: 'BREAKING CHANGE: format konfigurasi berubah.',
        },
      ]),
    ).toEqual({ bump: 'major', eligibleCount: 1 });
  });
});
