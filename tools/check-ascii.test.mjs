// RT-166 (2026-12-05) tests for check-ascii.mjs: the ASCII rule for VBA source, with the ceiling of 2026-12-05.
//   node --test tools/check-ascii.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { VBA_SOURCE, checkFiles, nonAsciiBytes, nonAsciiOf } from './check-ascii.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const file = (path, text) => ({ path, bytes: Buffer.from(text, 'utf8') });

test('nonAsciiOf names the line and the character; nonAsciiBytes counts bytes (an em dash is three)', () => {
  const bytes = Buffer.from("Dim a As String\r\n' a dash — here\r\nx = ChrW(&H2014)\r\n", 'utf8');
  assert.deepEqual(nonAsciiOf(bytes), [{ line: 2, codePoint: 0x2014 }]);
  assert.equal(nonAsciiBytes(bytes), 3);
  assert.deepEqual(nonAsciiOf(Buffer.from('x = ChrW(EM_DASH_CODE)\r\n')), [], 'ChrW with a named constant is plain ASCII');
});

test('mutation check: a new non-ASCII file and a file above its ceiling are refused; below the ceiling is a note', () => {
  const baseline = { 'src/a.cls': 3 };
  const planted = checkFiles([file('src/b.bas', 'x = "“quoted”"\r\n')], baseline);
  assert.match(planted.problems.join(' '), /src\/b\.bas: 6 non-ASCII byte\(s\), allowed 0 \(line 1 U\+201C, line 1 U\+201D\)/);
  assert.match(checkFiles([file('src/a.cls', '——')], baseline).problems.join(' '), /src\/a\.cls: 6 non-ASCII byte\(s\), allowed 3/);
  const better = checkFiles([file('src/a.cls', 'clean')], baseline);
  assert.deepEqual(better.problems, []);
  assert.match(better.lower.join(' '), /src\/a\.cls: 0 non-ASCII byte\(s\), ceiling 3/);
});

test('R1217-17: the rule measures src and aeRibbon/src, and nothing else', () => {
  for (const path of ['src/aeBibleClass.cls', 'src/basUIStrings.bas', 'aeRibbon/src/aeRibbonClass.cls', 'aeRibbon/src/basUIStrings.bas']) {
    assert.ok(VBA_SOURCE.test(path), path);
  }
  for (const path of ['aeRibbon/other/a.bas', 'tools/src/a.bas', 'src/sub/a.bas', 'aeRibbon/src/a.txt']) {
    assert.ok(!VBA_SOURCE.test(path), path);
  }
});

test('the repository today: no VBA source file above its ceiling', () => {
  const output = execFileSync('node', [join(ROOT, 'tools', 'check-ascii.mjs')], { cwd: ROOT, encoding: 'utf8' });
  assert.match(output, /check-ascii: OK/);
});
