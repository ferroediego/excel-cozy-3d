#!/usr/bin/env node
/**
 * Copies only the runtime web assets into www/ for Capacitor Android packaging,
 * keeping node_modules, .git, .github, and scripts out of the APK.
 */

import fs from 'node:fs';
import path from 'node:path';

const root = process.cwd();
const outDir = path.join(root, 'www');

const ITEMS_TO_COPY = [
  'index.html',
  'css',
  'js',
  'assets',
  'vendor'
];

fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });

for (const item of ITEMS_TO_COPY) {
  const src = path.join(root, item);
  const dst = path.join(outDir, item);
  if (!fs.existsSync(src)) {
    throw new Error(`Missing required asset for APK build: ${item}`);
  }
  fs.cpSync(src, dst, { recursive: true });
}

console.log('✅ www/ prepared cleanly for offline Android APK:', ITEMS_TO_COPY.join(', '));
