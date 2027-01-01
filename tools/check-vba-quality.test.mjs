// R1217-8 (2026-12-17) tests for check-vba-quality.mjs: each rule on a small module, comments and strings are not code, the ceiling
// arithmetic, and the real source against the stored ceiling.
//   node --test tools/check-vba-quality.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  BASELINE_NAME, KINDS, MAX_COLUMNS, MAX_PROCEDURE_LINES, codeOf, countsOf, faultsOf, increases, lowered, trackedModules, withoutComment,
} from './check-vba-quality.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const kindsOf = (lines) => faultsOf(lines.join('\r\n')).map((fault) => fault.kind);

test('comments and string literals are not code; a doubled quote stays inside its string', () => {
  assert.equal(codeOf('    x = 1 \' a MsgBox in a comment'), '    x = 1 ');
  assert.equal(codeOf('    s = "it\'s ""quoted"" MsgBox" \' note'), '    s = """""" ');
  assert.equal(withoutComment('    p = "C:/x" \' "D:/y"'), '    p = "C:/x" ');
  assert.equal(codeOf('Rem MsgBox here'), '');
});

test('a clean procedure has no fault', () => {
  assert.deepEqual(kindsOf(['Public Sub Clean()', '    Dim total As Long', '    Debug.Print "done"', 'End Sub']), []);
});

test('each rule on its own line', () => {
  assert.deepEqual(kindsOf(["' " + 'x'.repeat(MAX_COLUMNS)]), ['columns']);
  const body = Array.from({ length: MAX_PROCEDURE_LINES }, () => '    total = total + 1');
  assert.deepEqual(kindsOf(['Private Function Long1() As Long', ...body, 'End Function']), ['length']);
  assert.deepEqual(kindsOf(['    On Error Resume Next']), ['resumeNext']);
  assert.deepEqual(kindsOf(['    MsgBox "hello"']), ['msgbox']);
  assert.deepEqual(kindsOf(['        Stop']), ['stop']);
  assert.deepEqual(kindsOf(['    If done Then Stop']), ['stop']);
  assert.deepEqual(kindsOf(['        .Wrap = wdFindStop', "    ' Stop", '    Debug.Print "Stop"']), [], 'wdFindStop, a comment, a string');
  assert.deepEqual(kindsOf(['    Open "C:\\adaept\\x.txt" For Output As #1']), ['paths']);
  assert.deepEqual(kindsOf(['    Dim i As Long, total As Long, s() As String']), ['names', 'names'], 'i and s, not total');
  assert.deepEqual(kindsOf(['    For Each p In ActiveDocument.Paragraphs']), ['names']);
  assert.deepEqual(kindsOf(['    For index = 1 To 9']), []);
});

test('a one-line Case is table data, not procedure length (MPD-1 A); a Case on its own line still counts', () => {
  const table = Array.from({ length: MAX_PROCEDURE_LINES * 2 }, (_, index) => `    Case ${index + 1}: total = Count${index + 1}`);
  assert.deepEqual(kindsOf(['Private Sub Dispatch(ByVal n2 As Long)', '    Select Case n2', ...table, '    End Select', 'End Sub']), []);
  const written = Array.from({ length: MAX_PROCEDURE_LINES }, (_, index) => [`    Case ${index + 1}`, '        total = 1']).flat();
  assert.deepEqual(kindsOf(['Private Sub Spread(ByVal n2 As Long)', '    Select Case n2', ...written, '    End Select', 'End Sub']),
    ['length']);
  assert.deepEqual(kindsOf(['Private Sub Label(ByVal n2 As Long)', '    Select Case n2', '    Case "a:b"', '        total = 1',
    '    End Select', 'End Sub']), [], 'a colon inside a string label does not make a one-line Case');
});

test('the same words in a comment or a string are not counted', () => {
  assert.deepEqual(kindsOf(["    ' On Error Resume Next and MsgBox and Dim i", '    Debug.Print "use MsgBox? no"']), []);
  assert.deepEqual(kindsOf(['    \' Open "C:\\old\\path.txt"']), [], 'a drive path in a comment is an example, not a path of the code');
});

test('the ceiling: a rise is refused, a fall is written down, a clean module leaves the table', () => {
  const zero = Object.fromEntries(KINDS.map((kind) => [kind, 0]));
  const ceiling = { 'src/a.bas': { msgbox: 2 } };
  assert.deepEqual(increases(ceiling, { 'src/a.bas': { ...zero, msgbox: 3 }, 'src/b.bas': { ...zero, names: 1 } }),
    ['src/a.bas: msgbox 3 (ceiling 2)', 'src/b.bas: names 1 (ceiling 0)']);
  assert.deepEqual(lowered(ceiling, { 'src/a.bas': { ...zero, msgbox: 1 } }), { 'src/a.bas': { msgbox: 1 } });
  assert.deepEqual(lowered(ceiling, { 'src/a.bas': zero }), {});
});

test('the real VBA source is no worse than the stored ceiling; Module1.bas (scratch) is not measured', () => {
  const file = join(ROOT, BASELINE_NAME);
  assert.ok(existsSync(file), BASELINE_NAME);
  const ceiling = JSON.parse(readFileSync(file, 'utf8')).counts;
  const modules = trackedModules(ROOT);
  assert.ok(!modules.some(({ path }) => path === 'src/Module1.bas'));
  assert.ok(modules.some(({ path }) => path.startsWith('aeRibbon/src/')), 'the production ribbon copy is measured too');
  const current = Object.fromEntries(modules.map(({ path, text }) => [path, countsOf(faultsOf(text))]));
  assert.deepEqual(increases(ceiling, current), []);
});
