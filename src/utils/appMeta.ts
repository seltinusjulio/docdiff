import { version as packageVersion } from '../../package.json';
import changelogRaw from '../../CHANGELOG.md?raw';

export const APP_VERSION: string = packageVersion || '0.0.0';
export const APP_VERSION_LABEL = `v${APP_VERSION}`;
export const CHANGELOG_MARKDOWN: string = changelogRaw;
