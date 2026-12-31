// R1217-19 MP-2 (2026-12-31) tests for check-test-list.mjs: a small list that agrees, each kind of drift on its own, and the
// real files of the repository.
//   node --test tools/check-test-list.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { CLASS_FILE, LIST_FILE, TEXT_FILE, parseTexts, problems } from './check-test-list.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const LIST = ['# a comment', '1\t0\t-\tCountA\tCountA', '2\t7\tOneVersePerPara\tCountB("x")\tU+2019 CountB("{contraction}")'].join('\n');
const TEXT = ['# a comment', '1 = Rule: one', '2 = Rule: two = still two', '2.hint = look here'].join('\n');
const CLASS = ['Private Const MaxTests = 2', 'Private Sub DispatchTest(ByVal TestNum As Long)', '    Select Case TestNum',
  '    Case 1: ResultArray(TestNum) = CountA', '    Case 2: ResultArray(TestNum) = CountB("x")', '    End Select', 'End Sub'].join('\r\n');

test('a list, a dispatch and descriptions that agree have no problem; a value may hold "="', () => {
  assert.deepEqual(problems(LIST, TEXT, CLASS), []);
  assert.equal(parseTexts(TEXT).get('2'), 'Rule: two = still two');
});

test('each kind of drift is reported', () => {
  const one = (list, text, cls) => problems(list ?? LIST, text ?? TEXT, cls ?? CLASS);
  assert.match(one(LIST.replace('CountB("x")\t', 'CountC\t')).join(), /Test 2: DispatchTest calls CountB\("x"\)/);
  assert.match(one(undefined, undefined, CLASS.replace('MaxTests = 2', 'MaxTests = 3')).join(), /2 rows, MaxTests is 3/);
  assert.match(one(LIST.replace('1\t0\t-', '3\t0\t-')).join(), /number 3, not 1/);
  assert.match(one(LIST.replace('\t-\t', '\tSomeSwitch\t')).join(), /unknown condition SomeSwitch/);
  assert.match(one(LIST.replace('{contraction}', '{other}')).join(), /unknown placeholder \{other\}/);
  assert.match(one(LIST.replace('1\t0\t-\tCountA\tCountA', '1\t0\t-\tCountA')).join(), /4 columns, not 5/);
  assert.match(one(LIST.replace('1\t0\t', '1\t\t')).join(), /empty expected/);
  assert.match(one(undefined, TEXT.replace('1 = Rule: one', '')).join(), /no description of Test 1/);
  assert.match(one(undefined, `${TEXT}\n9.hint = stray`).join(), /key 9.hint names no test/);
  assert.match(one(undefined, undefined, CLASS.replace('    Case 2: ResultArray(TestNum) = CountB("x")\r\n', '')).join(),
    /DispatchTest has 1 tests, the list 2/);
  assert.match(one(undefined, undefined, CLASS.replace('DispatchTest', 'OtherName')).join(), /no Private Sub DispatchTest/);
});

test('the real test list, descriptions and aeBibleClass.cls agree', () => {
  const read = (path) => readFileSync(join(ROOT, path), 'utf8');
  assert.deepEqual(problems(read(LIST_FILE), read(TEXT_FILE), read(CLASS_FILE)), []);
});
