#!/usr/bin/env node
/**
 * Cross-platform frontend build script for Tauri desktop releases (Windows/macOS/Linux).
 * Sets VITE_TAURI_BUILD=1 so Vite disables PWA Service Worker and uses relative local paths.
 */
import { spawnSync } from 'node:child_process';

const npxCmd = process.platform === 'win32' ? 'npx.cmd' : 'npx';
const result = spawnSync(npxCmd, ['vite', 'build'], {
  stdio: 'inherit',
  shell: process.platform === 'win32',
  env: {
    ...process.env,
    VITE_TAURI_BUILD: '1',
  },
});

if (result.error) {
  console.error(result.error);
  process.exit(1);
}
process.exit(result.status ?? 0);
