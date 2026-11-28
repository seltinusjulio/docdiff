export type InlineToken =
  | { type: 'text'; value: string }
  | { type: 'bold'; value: string }
  | { type: 'italic'; value: string }
  | { type: 'code'; value: string }
  | { type: 'link'; label: string; href: string };

export interface ChangelogGroup {
  heading: string;
  items: string[];
}

export interface ChangelogRelease {
  id: string;
  version: string;
  date?: string;
  isUnreleased: boolean;
  groups: ChangelogGroup[];
}

export interface ChangelogDocument {
  title: string;
  intro: string;
  releases: ChangelogRelease[];
}

const RELEASE_HEADING_RE = /^##\s+\[([^\]]+)\](?:\s*-\s*(.+))?$/;
const GROUP_HEADING_RE = /^###\s+(.+)$/;
const BULLET_ITEM_RE = /^[-*]\s+(.+)$/;
const LINK_REF_DEF_RE = /^\[[^\]]+\]:\s+https?:\/\/\S+$/;

function isSafeHttpUrl(url: string): boolean {
  try {
    const parsed = new URL(url);
    return parsed.protocol === 'https:' || parsed.protocol === 'http:';
  } catch {
    return false;
  }
}

/**
 * Parses a Keep a Changelog formatted markdown string into structured releases and groups.
 */
export function parseChangelogMarkdown(raw: string): ChangelogDocument {
  const lines = raw.replace(/\r\n/g, '\n').split('\n');
  let title = 'Changelog';
  const introLines: string[] = [];
  const releases: ChangelogRelease[] = [];

  let currentRelease: ChangelogRelease | null = null;
  let currentGroup: ChangelogGroup | null = null;

  for (const rawLine of lines) {
    const line = rawLine.trim();

    if (!line) {
      continue;
    }

    // Skip markdown reference-style link definitions at the bottom of CHANGELOG.md
    if (LINK_REF_DEF_RE.test(line)) {
      continue;
    }

    if (line.startsWith('# ') && !currentRelease && releases.length === 0) {
      title = line.slice(2).trim() || 'Changelog';
      continue;
    }

    const releaseMatch = line.match(RELEASE_HEADING_RE);
    if (releaseMatch) {
      const version = releaseMatch[1].trim();
      const date = releaseMatch[2]?.trim() || undefined;
      const isUnreleased = version.toLowerCase() === 'unreleased';
      currentRelease = {
        id: version.toLowerCase().replace(/[^a-z0-9.-]+/g, '-'),
        version,
        date,
        isUnreleased,
        groups: [],
      };
      releases.push(currentRelease);
      currentGroup = null;
      continue;
    }

    if (!currentRelease) {
      introLines.push(line);
      continue;
    }

    const groupMatch = line.match(GROUP_HEADING_RE);
    if (groupMatch) {
      currentGroup = {
        heading: groupMatch[1].trim(),
        items: [],
      };
      currentRelease.groups.push(currentGroup);
      continue;
    }

    const bulletMatch = line.match(BULLET_ITEM_RE);
    if (bulletMatch) {
      if (!currentGroup) {
        currentGroup = { heading: 'Perubahan', items: [] };
        currentRelease.groups.push(currentGroup);
      }
      currentGroup.items.push(bulletMatch[1].trim());
      continue;
    }

    // Continuation line for previous bullet item
    if (currentGroup && currentGroup.items.length > 0) {
      const lastIndex = currentGroup.items.length - 1;
      currentGroup.items[lastIndex] = `${currentGroup.items[lastIndex]} ${line}`;
    }
  }

  return {
    title,
    intro: introLines.join(' '),
    releases,
  };
}

/**
 * Parses inline markdown syntax (`code`, **bold**, *italic*, and [label](https://...))
 * into safe tokens for React JSX rendering without raw HTML injection.
 */
export function parseInlineMarkdown(text: string): InlineToken[] {
  const tokens: InlineToken[] = [];
  const pattern = /(`[^`]+`|\*\*[^*]+\*\*|\*[^*\n]+\*|\[[^\]]+\]\((?:[^()\s]+|\([^()\s]*\))+\))/g;
  let lastIndex = 0;

  for (const match of text.matchAll(pattern)) {
    const index = match.index ?? 0;
    if (index > lastIndex) {
      tokens.push({ type: 'text', value: text.slice(lastIndex, index) });
    }

    const matched = match[0];
    if (matched.startsWith('`') && matched.endsWith('`')) {
      tokens.push({ type: 'code', value: matched.slice(1, -1) });
    } else if (matched.startsWith('**') && matched.endsWith('**')) {
      tokens.push({ type: 'bold', value: matched.slice(2, -2) });
    } else if (matched.startsWith('*') && matched.endsWith('*')) {
      tokens.push({ type: 'italic', value: matched.slice(1, -1) });
    } else if (matched.startsWith('[')) {
      const linkMatch = matched.match(/^\[([^\]]+)\]\((.+)\)$/);
      if (linkMatch && isSafeHttpUrl(linkMatch[2].trim())) {
        tokens.push({
          type: 'link',
          label: linkMatch[1],
          href: linkMatch[2].trim(),
        });
      } else {
        tokens.push({ type: 'text', value: linkMatch ? linkMatch[1] : matched });
      }
    } else {
      tokens.push({ type: 'text', value: matched });
    }

    lastIndex = index + matched.length;
  }

  if (lastIndex < text.length) {
    tokens.push({ type: 'text', value: text.slice(lastIndex) });
  }

  return tokens.length > 0 ? tokens : [{ type: 'text', value: text }];
}

export function countReleaseEntries(release: ChangelogRelease): number {
  return release.groups.reduce((sum, group) => sum + group.items.length, 0);
}
