#!/usr/bin/env node
// check-test-list.mjs - the test list and the code say the same (R1217-19 MP-2, owner decisions MPD-1 A and MPD-3, 2026-12-31).
// data/tests.tsv holds one row per VBA test (number, expected, condition, call, label); data/tests.en-US.txt its description
// (and the fixed First-hit hints); src/aeBibleClass.cls reads both and names each test's function once, in DispatchTest. This
// check fails when they drift apart:
//   rows       one row per test, numbered 1 to MaxTests in order, five columns, no empty cell
//   condition  "-" or a condition aeBibleClass.cls knows (TestApplies)
//   label      only the placeholders the code fills in ({contraction}, {unicodeLabel}, {unicodeString})
//   dispatch   DispatchTest has exactly "Case n: ResultArray(TestNum) = <call>" for every row, in order, with the row's call
//   texts      tests.en-US.txt has a description for every test, and its other keys are "<number>.hint" of a test
// Run by .githooks/pre-commit when one of the three files is staged.
//   node tools/check-test-list.mjs        exit 0 they agree, 1 they do not (each difference is printed)
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

export const LIST_FILE = join('data', 'tests.tsv');
export const TEXT_FILE = join('data', 'tests.en-US.txt');
export const CLASS_FILE = join('src', 'aeBibleClass.cls');
const COLUMNS = ['number', 'expected', 'condition', 'call', 'label'];
const CONDITIONS = new Set(['-', 'OneVersePerPara']);
const PLACEHOLDERS = new Set(['{contraction}', '{unicodeLabel}', '{unicodeString}']);
const HINT_KEY = /^(\d+)\.hint$/;
const DISPATCH_LINE = /^\s*Case\s+(\d+):\s*ResultArray\(TestNum\)\s*=\s*(.+?)\s*$/i;

const dataLines = (text) => text.split(/\r?\n/).filter((line) => line.trim() && !line.trimStart().startsWith('#'));

/** The rows of tests.tsv as arrays of cells. */
export const parseList = (text) => dataLines(text).map((line) => line.split('\t'));

/** The "key = value" pairs of a text file, read as the VBA reads them (basDataFiles.ReadKeyValueFile). */
export function parseTexts(text) {
  const pairs = new Map();
  for (const line of dataLines(text)) {
    const at = line.indexOf('=');
    if (at > 0) pairs.set(line.slice(0, at).trim(), line.slice(at + 1).trim());
  }
  return pairs;
}

/** MaxTests and the (number, call) lines of DispatchTest. */
export function parseClass(text) {
  const lines = text.split(/\r?\n/);
  const maxTests = Number((text.match(/Private Const MaxTests\s*=\s*(\d+)/) ?? [])[1]);
  const start = lines.findIndex((line) => /^Private Sub DispatchTest\b/.test(line));
  const end = lines.findIndex((line, index) => index > start && /^End Sub\b/.test(line));
  const dispatch = start < 0 ? null : lines.slice(start + 1, end).map((line) => line.match(DISPATCH_LINE))
    .filter(Boolean).map((match) => ({ number: Number(match[1]), call: match[2] }));
  return { maxTests, dispatch };
}

/** Every difference between the three files, as text (empty when they agree). */
export function problems(listText, textText, classText) {
  const found = [];
  const rows = parseList(listText);
  const { maxTests, dispatch } = parseClass(classText);
  if (!Number.isInteger(maxTests) || maxTests < 1) found.push(`${CLASS_FILE}: no "Private Const MaxTests = n"`);
  if (rows.length !== maxTests) found.push(`${LIST_FILE}: ${rows.length} rows, MaxTests is ${maxTests}`);
  rows.forEach((cells, index) => {
    const where = `${LIST_FILE} row ${index + 1}`;
    if (cells.length !== COLUMNS.length) { found.push(`${where}: ${cells.length} columns, not ${COLUMNS.length}`); return; }
    if (cells[0] !== String(index + 1)) found.push(`${where}: number ${cells[0]}, not ${index + 1}`);
    cells.forEach((cell, column) => { if (cell.trim() === '') found.push(`${where}: empty ${COLUMNS[column]}`); });
    if (!CONDITIONS.has(cells[2])) found.push(`${where}: unknown condition ${cells[2]}`);
    for (const placeholder of cells[4].match(/\{[^}]*\}/g) ?? []) {
      if (!PLACEHOLDERS.has(placeholder)) found.push(`${where}: unknown placeholder ${placeholder} in the label`);
    }
  });
  if (!dispatch) {
    found.push(`${CLASS_FILE}: no Private Sub DispatchTest`);
  } else {
    if (dispatch.length !== rows.length) found.push(`${CLASS_FILE}: DispatchTest has ${dispatch.length} tests, the list ${rows.length}`);
    dispatch.forEach(({ number, call }, index) => {
      if (number !== index + 1) found.push(`${CLASS_FILE}: DispatchTest line ${index + 1} is Case ${number}`);
      const row = rows[number - 1];
      if (row && row[3] !== call) found.push(`Test ${number}: DispatchTest calls ${call}, ${LIST_FILE} says ${row[3]}`);
    });
  }
  const texts = parseTexts(textText);
  for (let number = 1; number <= rows.length; number += 1) {
    if (!texts.get(String(number))) found.push(`${TEXT_FILE}: no description of Test ${number}`);
  }
  for (const key of texts.keys()) {
    const hint = key.match(HINT_KEY);
    const number = Number(hint ? hint[1] : key);
    if (!(Number.isInteger(number) && number >= 1 && number <= rows.length)) found.push(`${TEXT_FILE}: key ${key} names no test`);
  }
  return found;
}

function main() {
  const root = join(dirname(fileURLToPath(import.meta.url)), '..');
  const read = (path) => readFileSync(join(root, path), 'utf8');
  const found = problems(read(LIST_FILE), read(TEXT_FILE), read(CLASS_FILE));
  for (const problem of found) console.log(`FAIL  ${problem}`);
  if (found.length) return 1;
  console.log(`PASS  ${parseList(read(LIST_FILE)).length} tests: the list, DispatchTest and the descriptions agree`);
  return 0;
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) process.exitCode = main();
