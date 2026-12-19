// S-2b (2026-12-18) tests for check-ignored.mjs: a file that .gitignore ignores cannot be committed, even with git add -f.
//   node --test tools/check-ignored.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { ignoredOf } from './check-ignored.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const TOOL = join(ROOT, 'tools', 'check-ignored.mjs');
const GITIGNORE = '/Bible\n*.docm\n*.docx\n!keep/Sample.docx\n';

/** A scratch repository with the patterns that matter here; `files` are written (relative path to text). */
function scratchRepo(files) {
  const dir = mkdtempSync(join(tmpdir(), 'check-ignored-'));
  execFileSync('git', ['init', '-q', dir]);
  writeFileSync(join(dir, '.gitignore'), GITIGNORE);
  for (const [path, text] of Object.entries(files)) {
    mkdirSync(dirname(join(dir, path)), { recursive: true });
    writeFileSync(join(dir, path), text);
  }
  return dir;
}
const run = (dir, args = []) => spawnSync('node', [TOOL, ...args], { cwd: dir, encoding: 'utf8' });
const addForced = (dir, ...paths) => execFileSync('git', ['-C', dir, 'add', '-f', '--', ...paths]);

test('mutation check: a forced docm and a forced Bible/ file are refused and named with their .gitignore line', () => {
  const dir = scratchRepo({ 'a.docm': 'x', 'Bible/copy.pdf': 'x', 'src/ok.bas': 'x' });
  try {
    addForced(dir, 'a.docm', 'Bible/copy.pdf', 'src/ok.bas');
    const result = run(dir);
    assert.equal(result.status, 1);
    assert.match(result.stdout, /ERROR a\.docm: ignored by \.gitignore:2 \(\*\.docm\)/);
    assert.match(result.stdout, /ERROR Bible\/copy\.pdf: ignored by \.gitignore:1 \(\/Bible\)/);
    assert.doesNotMatch(result.stdout, /src\/ok\.bas/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('a negated pattern keeps its file allowed; plain files pass; nothing staged passes', () => {
  const dir = scratchRepo({ 'keep/Sample.docx': 'x', 'notes.md': 'x' });
  try {
    assert.equal(run(dir).status, 0, 'nothing staged');
    addForced(dir, 'keep/Sample.docx', 'notes.md');
    const result = run(dir);
    assert.equal(result.status, 0, result.stdout);
    assert.match(result.stdout, /check-ignored: OK \(no staged file is ignored\)/);
    assert.deepEqual(ignoredOf(dir, ['keep/Sample.docx', 'other.docx']).map(({ path }) => path), ['other.docx']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('removing a tracked ignored file is allowed (the fix); --all still sees one that stays tracked', () => {
  const dir = scratchRepo({ 'old.docm': 'x', 'stay.docm': 'x' });
  try {
    addForced(dir, 'old.docm', 'stay.docm');
    const identity = ['-c', 'user.name=t', '-c', 'user.email=t@example.invalid'];
    execFileSync('git', ['-C', dir, ...identity, 'commit', '-q', '--no-verify', '-m', 'seed']);
    execFileSync('git', ['-C', dir, 'rm', '-q', '--cached', 'old.docm']);
    assert.equal(run(dir).status, 0, 'a staged deletion is not a staged file');
    const all = run(dir, ['--all']);
    assert.equal(all.status, 1);
    assert.match(all.stdout, /ERROR stay\.docm/);
    assert.equal(run(dir, ['--bogus']).status, 2);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('the repository today: no tracked file is ignored', () => {
  const output = execFileSync('node', [TOOL, '--all'], { cwd: ROOT, encoding: 'utf8' });
  assert.match(output, /check-ignored: OK/);
});
