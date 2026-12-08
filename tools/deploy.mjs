#!/usr/bin/env node
/**
 * Deploy this add-on to Google Apps Script with clasp (https://github.com/google/clasp).
 *
 *   npm run deploy -- login              sign in to Google (opens a browser, once per computer)
 *   npm run deploy -- setup              create the Apps Script project and .clasp.json (once)
 *   npm run deploy -- push               upload src/ to the Apps Script project
 *   npm run deploy -- release "notes"    push, create a version and a versioned deployment,
 *                                        then print the IDs the Marketplace SDK asks for
 *   npm run deploy -- open               open the project in the Apps Script editor
 *
 * Before the first run, turn on the Apps Script API at https://script.google.com/home/usersettings
 */
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const title = pkg.displayName ?? pkg.name;
const [command = 'help', ...rest] = process.argv.slice(2);

function clasp(args, { capture = false } = {}) {
  const res = spawnSync('npx', ['--no-install', 'clasp', ...args], {
    cwd: root,
    stdio: capture ? ['inherit', 'pipe', 'inherit'] : 'inherit',
    encoding: 'utf8',
    shell: process.platform === 'win32',
  });
  if (res.status !== 0) {
    if (capture && res.stdout) process.stdout.write(res.stdout);
    console.error(`\nclasp ${args.join(' ')} failed (exit ${res.status}).`);
    process.exit(res.status ?? 1);
  }
  if (capture) process.stdout.write(res.stdout);
  return res.stdout ?? '';
}

function requireProject() {
  if (!fs.existsSync(path.join(root, '.clasp.json'))) {
    console.error('No .clasp.json yet. Run: npm run deploy -- setup');
    process.exit(1);
  }
}

switch (command) {
  case 'login':
    clasp(['login']);
    break;
  case 'setup': {
    if (fs.existsSync(path.join(root, '.clasp.json'))) {
      console.log('.clasp.json already exists; this add-on is already linked to an Apps Script project.');
      break;
    }
    // create-script pulls a default appsscript.json into src/; keep ours.
    const manifest = path.join(root, 'src', 'appsscript.json');
    const saved = fs.readFileSync(manifest, 'utf8');
    try {
      clasp(['create-script', '--type', 'standalone', '--title', title, '--rootDir', 'src']);
    } finally {
      fs.writeFileSync(manifest, saved);
    }
    console.log('\nLinked. Next: npm run deploy -- push');
    break;
  }
  case 'push':
    requireProject();
    clasp(['push', '--force']);
    break;
  case 'release': {
    // Editor add-ons are published by script ID + version number. Updates need a new *version*
    // (then change the version number in the Marketplace SDK), not a new deployment.
    requireProject();
    const notes = rest.join(' ') || `${title} ${pkg.version}`;
    clasp(['push', '--force']);
    const out = clasp(['create-version', notes], { capture: true });
    const version = /version (\d+)/i.exec(out)?.[1];
    const { scriptId } = JSON.parse(fs.readFileSync(path.join(root, '.clasp.json'), 'utf8'));
    console.log('\nEnter these in Google Cloud console > Google Workspace Marketplace SDK > App Configuration > Sheets add-on:');
    console.log(`  Script ID:       ${scriptId}`);
    console.log(`  Version number:  ${version ?? '(see the output above, or run: npx clasp list-versions)'}`);
    break;
  }
  case 'open':
    requireProject();
    clasp(['open-script']);
    break;
  default:
    console.log(fs.readFileSync(fileURLToPath(import.meta.url), 'utf8').split('*/')[0].replace(/^#!.*\n\/\*\*?/, '').replace(/^ \* ?/gm, ''));
}
