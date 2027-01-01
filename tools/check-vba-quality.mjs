#!/usr/bin/env node
// check-vba-quality.mjs - the quality ratchet for the VBA source (R1217-8, aeBibleAddin review 2026-12-17). For every tracked
// src/*.bas|cls|frm and aeRibbon/src/*.bas|cls|frm (src/Module1.bas, the owner's scratch module, is left out) it counts:
//   columns     a line longer than MAX_COLUMNS (140) characters
//   length      a procedure (Sub, Function, Property) longer than MAX_PROCEDURE_LINES (40) lines; a one-line Case
//               ("Case 7: total = Count7") is table data, not length (owner decision MPD-1 A, R1217-19 MP-2, 2026-12-31:
//               the test dispatch is one line per test, so its length grows with the tests and says nothing about its reading)
//   resumeNext  an On Error Resume Next in code (an error after it is skipped without a word until On Error GoTo 0)
//   msgbox      a MsgBox in code (owner rule 2026-12-02: new VBA reports with Debug.Print, never MsgBox)
//   stop        a Stop statement in code (R1217-19 MP-3d, owner 2027-01-01): it waits in the debugger, so a run halts, an
//               unattended Word hangs and no report is written; a finding goes to the report, a bad start refuses the run
//   paths       a string literal that starts with a drive ("C:\..." or "C:/..."): a path of one machine
//   names       a one-letter name declared by Dim, Static, ReDim or a For / For Each loop
// Comments and string literals are not code: a MsgBox in a comment is not counted. The counts of 2026-12-17 are the ceiling
// (tools/check-vba-quality-baseline.json): a count may fall but never rise, so new code adds no fault; --update writes a clean-up down.
// Run by .githooks/pre-commit after check-eol.mjs.
// The shared rules and why (one note for all four ratchets, R1217-18): adaept5tudio/docs/quality-rules.md.
//   node tools/check-vba-quality.mjs            check (exit 0 nothing got worse, 1 a count rose)
//   node tools/check-vba-quality.mjs --report   every fault with its file and line
//   node tools/check-vba-quality.mjs --update   lower the ceiling to today's counts (refuses if a count rose)
//   node tools/check-vba-quality.mjs --init     write the first ceiling (only when there is none)
// Exit 0 = ok, 1 = a count rose, 2 = usage.
import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

export const BASELINE_NAME = join('tools', 'check-vba-quality-baseline.json');
export const MAX_COLUMNS = 140;
export const MAX_PROCEDURE_LINES = 40;
export const KINDS = Object.freeze(['columns', 'length', 'resumeNext', 'msgbox', 'stop', 'paths', 'names']);
const VBA_SOURCE = /^(?:src|aeRibbon\/src)\/[^/]+\.(?:bas|cls|frm)$/i;
const SKIPPED = new Set(['src/Module1.bas']);
const PROCEDURE_START = /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)/i;
const PROCEDURE_END = /^\s*End\s+(?:Sub|Function|Property)\b/i;
const DECLARATION = /^\s*(?:Dim|Static|ReDim(?:\s+Preserve)?)\s+(.+)$/i;
const ONE_LINE_CASE = /^\s*Case\s+[^:]+:\s*\S/i;
const LOOP_VARIABLE = /^\s*For\s+(?:Each\s+)?(\w+)\b/i;
const STOP_STATEMENT = /(?:^|:|\bThen\b|\bElse\b)\s*Stop\s*(?::|$)/i;
const DRIVE_PATH = /"[A-Za-z]:[\\/]/;
const ABOUT = 'R1217-8 (2026-12-17): the most faults of each kind each VBA module may have, counted with tools/check-vba-quality.mjs. ' +
  'Counts only come down (--update); a module not listed must have none.';

/**
 * A line without its comment: everything before the first ' that is outside a string literal ("" is an escaped quote inside one).
 * `keepStrings` false empties the literals too, which leaves only the code.
 */
export function withoutComment(line, keepStrings = true) {
  let code = '';
  let inString = false;
  for (const char of line) {
    if (char === '"') { inString = !inString; code += char; continue; }
    if (inString) { if (keepStrings) code += char; continue; }
    if (char === "'") break;
    code += char;
  }
  return /^\s*Rem\b/i.test(code) ? '' : code;
}

/** A line's code: the comment removed and the string literals emptied. */
export const codeOf = (line) => withoutComment(line, false);

/** The names a Dim / Static / ReDim line declares ("Dim a As Long, b() As String" gives a and b). */
const declaredNames = (list) => list.split(',').map((part) => part.trim().split(/[\s(]/)[0]).filter(Boolean);

/** The faults of one module's text, as { kind, line, detail }. */
export function faultsOf(text) {
  const faults = [];
  const add = (kind, line, detail) => faults.push({ kind, line, detail });
  let procedure = null;
  text.split(/\r?\n/).forEach((raw, index) => {
    const line = index + 1;
    if (raw.length > MAX_COLUMNS) add('columns', line, `${raw.length} characters`);
    if (DRIVE_PATH.test(withoutComment(raw))) add('paths', line, 'a drive path in a string');
    const code = codeOf(raw);
    const started = PROCEDURE_START.exec(code);
    if (started && !procedure) procedure = { name: started[1], line, tableLines: 0 };
    if (procedure && ONE_LINE_CASE.test(code)) procedure.tableLines += 1;
    if (procedure && PROCEDURE_END.test(code)) {
      const lines = line - procedure.line + 1 - procedure.tableLines;
      if (lines > MAX_PROCEDURE_LINES) add('length', procedure.line, `${procedure.name}: ${lines} lines`);
      procedure = null;
    }
    if (/\bOn\s+Error\s+Resume\s+Next\b/i.test(code)) add('resumeNext', line, 'On Error Resume Next');
    if (/\bMsgBox\b/i.test(code)) add('msgbox', line, 'MsgBox');
    if (STOP_STATEMENT.test(code)) add('stop', line, 'Stop');
    const declared = DECLARATION.exec(code);
    const names = declared ? declaredNames(declared[1]) : [LOOP_VARIABLE.exec(code)?.[1]].filter(Boolean);
    for (const name of names) if (name.length === 1) add('names', line, name);
  });
  return faults;
}

export const countsOf = (faults) => Object.fromEntries(KINDS.map((kind) => [kind, faults.filter((fault) => fault.kind === kind).length]));

/** The counts above the ceiling, as text; a module or kind not in the ceiling allows zero. */
export function increases(ceiling, current) {
  const worse = [];
  for (const [path, counts] of Object.entries(current)) {
    for (const kind of KINDS) {
      const allowed = ceiling[path]?.[kind] ?? 0;
      if (counts[kind] > allowed) worse.push(`${path}: ${kind} ${counts[kind]} (ceiling ${allowed})`);
    }
  }
  return worse;
}

/** The ceiling after a clean-up: today's counts, never above the old ceiling; zero counts and clean modules left out. */
export function lowered(ceiling, current) {
  const table = {};
  for (const [path, counts] of Object.entries(current)) {
    const row = {};
    for (const kind of KINDS) {
      const kept = Math.min(counts[kind], ceiling[path]?.[kind] ?? counts[kind]);
      if (kept > 0) row[kind] = kept;
    }
    if (Object.keys(row).length) table[path] = row;
  }
  return table;
}

/** The measured modules of the repository at `root`, as [{ path, text }]. */
export function trackedModules(root) {
  const listed = execFileSync('git', ['-C', root, 'ls-files'], { encoding: 'utf8' }).split('\n');
  return listed.filter((path) => VBA_SOURCE.test(path) && !SKIPPED.has(path))
    .map((path) => ({ path, text: readFileSync(join(root, path), 'utf8') }));
}

const readCeiling = (file) => (existsSync(file) ? JSON.parse(readFileSync(file, 'utf8')).counts : null);
const writeCeiling = (file, table) => writeFileSync(file, JSON.stringify({ about: ABOUT, counts: table }, null, 2) + '\n');

function main(argv) {
  const known = new Set(['--report', '--update', '--init']);
  if (argv.some((arg) => !known.has(arg))) { console.log(`usage: node tools/check-vba-quality.mjs [${[...known].join('|')}]`); return 2; }
  const root = execFileSync('git', ['rev-parse', '--show-toplevel'], { encoding: 'utf8' }).trim();
  const file = join(root, BASELINE_NAME);
  const modules = trackedModules(root).map(({ path, text }) => ({ path, faults: faultsOf(text) }));
  const current = Object.fromEntries(modules.map(({ path, faults }) => [path, countsOf(faults)]));
  if (argv.includes('--report')) for (const { path, faults } of modules) for (const fault of faults) console.log(`${path}:${fault.line}  ${fault.kind}  ${fault.detail}`);
  const ceiling = readCeiling(file);
  if (argv.includes('--init')) {
    if (ceiling) { console.log('FAIL  a ceiling exists already; use --update to lower it'); return 1; }
    writeCeiling(file, lowered(current, current));
    console.log('PASS  first ceiling written: the counts of today');
    return 0;
  }
  const worse = increases(ceiling ?? {}, current);
  if (argv.includes('--update') && !worse.length) { writeCeiling(file, lowered(ceiling ?? {}, current)); console.log('PASS  ceiling lowered'); return 0; }
  for (const message of worse) console.log(`WORSE  ${message} (see node tools/check-vba-quality.mjs --report)`);
  const total = Object.values(current).reduce((sum, counts) => sum + KINDS.reduce((inner, kind) => inner + counts[kind], 0), 0);
  console.log(`${worse.length ? `FAIL  ${worse.length} count(s) above the ceiling` : 'PASS  nothing got worse'}: ${total} faults in ${modules.length} modules`);
  return worse.length ? 1 : 0;
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) process.exit(main(process.argv.slice(2)));
