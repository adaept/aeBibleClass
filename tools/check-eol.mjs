#!/usr/bin/env node
// check-eol.mjs - the line-ending policy check (owner decision 2026-11-14; read LINE_ENDINGS.md at the root of the repository).
//
// THE RULE (one source: the .gitattributes of the repository, which every repository carries):
//   - git STORES every text file with LF (the index): a file with CR in the index is an ERROR, whoever wrote it.
//   - the WORKING copy of a file must have the line ending its .gitattributes rule names: `eol=crlf` for VBA source (.bas .cls .frm)
//     and the Windows scripts (.bat .cmd), `eol=lf` for everything else. A file that has no explicit rule is an ERROR (the rule must be
//     written down).
//   - `-text` (byte-exact release files, binaries) and files marked `eol-exempt` (output that a tool rewrites in its own style, for
//     example the reports VBA writes) are not checked in the working tree; the index check still applies to them unless they are `-text`.
// It reads `git ls-files --eol`, so it checks tracked files (staged ones included). Exit 0 = clean, 1 = violations (listed), 2 = usage.
//   node check-eol.mjs            check the repository that holds the current folder
//   node check-eol.mjs --fix      rewrite the WORKING files to the rule (only line endings change; no content is staged: it only
//                                 refreshes git's size cache for files without real changes, so `git status` does not list them)
//   node check-eol.mjs --repo <dir>
// Q-T1 (2026-11-19, FU-81): a tracked text file that holds a control character (below space except TAB, LF, CR; and DEL) is an ERROR too:
// the file, line and character are named (kind 'control'); --fix cannot repair it, the content is wrong.
// IDENTICAL COPIES of this file live in every repository that follows the policy (the list is in adaept5tudio/CLAUDE.md, "Line endings"):
// change all of them together.
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

/** One entry of `git ls-files --eol -z`: "i/lf    w/crlf  attr/text eol=lf \tpath". */
export function parseEolEntry(entry) {
  const tab = entry.indexOf('\t');
  if (tab < 0) return null;
  const match = entry.slice(0, tab).trim().match(/^i\/(\S*)\s+w\/(\S*)\s+attr\/(.*)$/);
  if (!match) return null;
  const [, index, work, attr] = match;
  return { index, work, attr: attr.trim(), path: entry.slice(tab + 1) };
}

/** A file git keeps byte for byte (-text or binary): no line-ending rule applies to it. */
const isBytesExact = (entry) => entry.index === '-text' || entry.work === '-text'
  || /(^|\s)-text(\s|$)|(^|\s)binary(\s|$)/.test(entry.attr);
/** Line endings that git must never store. */
const BAD_INDEX = new Set(['crlf', 'mixed', 'lone-cr']);
/** What `ls-files --eol` says about an empty working file. */
const EMPTY_WORK = new Set(['', 'none']);

/** The working-tree problem of an entry that has a rule, or null. */
function workingProblem(entry, want, exempt) {
  if (exempt(entry.path) || EMPTY_WORK.has(entry.work) || entry.work === want) return null;
  return { path: entry.path, kind: 'working', want, why: `working file is ${entry.work}, the rule says ${want}` };
}

/** The problem of one entry, or null: the index first, then the rule, then the working file. */
function problemOf(entry, exempt) {
  if (isBytesExact(entry)) return null;
  if (BAD_INDEX.has(entry.index)) {
    return { path: entry.path, kind: 'index', why: `committed with ${entry.index} line endings (git must store LF)` };
  }
  const want = (entry.attr.match(/eol=(lf|crlf)/) || [])[1];
  if (!want) return { path: entry.path, kind: 'rule', why: 'no explicit eol rule in .gitattributes' };
  return workingProblem(entry, want, exempt);
}

/** The violations among parsed entries. `exempt(path)` says whether the working-tree check is skipped for a path. */
export function findProblems(entries, exempt = () => false) {
  return entries.map((entry) => problemOf(entry, exempt)).filter(Boolean);
}

/** The largest output read from one git command (256 MiB: `ls-files --eol` of a big repository is a few MB). */
const GIT_MAX_BUFFER = 256 * 1024 * 1024;
const git = (root, args, input) => execFileSync('git', ['-C', root, ...args], { input, maxBuffer: GIT_MAX_BUFFER, encoding: 'utf8' });

export function listEntries(root) {
  return git(root, ['ls-files', '--eol', '-z']).split('\0').filter(Boolean).map(parseEolEntry).filter(Boolean);
}

/** Paths that carry the attribute `eol-exempt` (set in .gitattributes for output that a tool writes in its own style). */
export function exemptPaths(root, paths) {
  if (!paths.length) return new Set();
  const fields = git(root, ['check-attr', '-z', '--stdin', 'eol-exempt'], paths.join('\0') + '\0').split('\0');
  const exempt = new Set();
  // `check-attr -z` answers three fields per path: the path, the attribute name, its value
  for (let start = 0; start + ATTR_VALUE < fields.length + 1; start += ATTR_FIELDS) {
    if (fields[start + ATTR_VALUE] === 'set') exempt.add(fields[start]);
  }
  return exempt;
}
const ATTR_FIELDS = 3;
const ATTR_VALUE = 2; // the position of the value within the three fields

/** Names of the control characters that usually arrive by accident (a `\a` or `\v` in a Windows path inside a script string). */
const CONTROL_NAMES = { 0: 'NUL', 7: 'BEL', 8: 'BS', 11: 'VT', 12: 'FF', 27: 'ESC', 127: 'DEL' };
/** Q-T1 (2026-11-19, FU-81): everything below space except TAB, LF and CR, and DEL. Bytes above 127 are never matched (UTF-8 text is
 *  fine). */
// eslint-disable-next-line no-control-regex -- matching control characters is the whole purpose of this check (FU-84)
const CONTROL = /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/;

/** How a control character without a name is written: U+ and four hexadecimal digits. */
const HEX_RADIX = 16;
const CODE_POINT_DIGITS = 4;

/** The first control character of a text read as latin1: {line, column, code, name}, or null. */
export function findControlChar(text) {
  const match = CONTROL.exec(text);
  if (!match) return null;
  const before = text.slice(0, match.index);
  const code = match[0].charCodeAt(0);
  const name = CONTROL_NAMES[code] ?? `U+${code.toString(HEX_RADIX).toUpperCase().padStart(CODE_POINT_DIGITS, '0')}`;
  return { line: before.split('\n').length, column: match.index - before.lastIndexOf('\n'), code, name };
}

/** Control characters in tracked text files (not byte-exact, not eol-exempt): one problem per file, naming the first one. */
export function findControlProblems(root, entries, exempt = () => false) {
  const out = [];
  for (const entry of entries) {
    // Only an explicit rule (-text, binary) or a NUL byte makes a file byte-exact here. git's own guess (`i/-text`) is NOT trusted: it
    // calls a small text file with one BEL "binary", which is exactly how a control character slipped past this check before.
    if (/(^|\s)-text(\s|$)|(^|\s)binary(\s|$)/.test(entry.attr) || exempt(entry.path)) continue;
    let text;
    try { text = readFileSync(join(root, entry.path), 'latin1'); } catch { continue; } // deleted in the working tree: nothing to read
    if (text.includes('\0')) continue; // a NUL byte: a real binary (image, archive), not a text file
    const hit = findControlChar(text);
    if (hit) {
      const why = `control character ${hit.name} (code ${hit.code}) at line ${hit.line}, column ${hit.column}`;
      out.push({ path: entry.path, kind: 'control', why });
    }
  }
  return out;
}

export function toLineEnding(text, want) {
  const lf = text.replace(/\r\n/g, '\n');
  return want === 'crlf' ? lf.replace(/\n/g, '\r\n') : lf;
}

export function check(root) {
  const entries = listEntries(root);
  const exempt = exemptPaths(root, entries.map((entry) => entry.path));
  const isExempt = (path) => exempt.has(path);
  return { entries, problems: [...findProblems(entries, isExempt), ...findControlProblems(root, entries, isExempt)] };
}

const EXIT = Object.freeze({ OK: 0, VIOLATIONS: 1, USAGE: 2 });
const PROBLEMS_SHOWN = 40; // the first problems listed; the rest are counted
const KIND_WIDTH = 7; // 'control', the longest kind, so the paths line up
const CONTROL_ADVICE = 'A control character is almost always a mangled Windows path (a backslash-a, -v, -r or -b in a Python, sed or ' +
  'heredoc string): open the file at the line shown and rewrite it; --fix cannot repair it. Use the Write tool or a raw string for paths.';
const INDEX_ADVICE = 'A file in the index has CR, or has no rule: fix .gitattributes or re-add the file after fixing it ' +
  '(git add --renormalize <path>). Do not bypass with --no-verify.';

/** --fix: rewrites the working files of the 'working' problems to their rule; returns the paths rewritten. */
function rewriteWorkingFiles(root, problems) {
  const rewritten = [];
  for (const problem of problems.filter((candidate) => candidate.kind === 'working')) {
    const file = join(root, problem.path);
    const before = readFileSync(file, 'latin1');
    const after = toLineEnding(before, problem.want);
    if (after !== before) { writeFileSync(file, after, 'latin1'); rewritten.push(problem.path); }
  }
  return rewritten;
}

/** git remembers the file size of each tracked file; after a rewrite the old size makes `git status` list the file as modified although
 *  git diff finds nothing. Re-adding such a file with --renormalize only refreshes that cache (the content is the same blob). Files that
 *  also have real changes are NOT touched, so nothing unrelated is ever staged here. Returns how many were refreshed. */
function refreshGitCache(root, rewritten) {
  let refreshed = 0;
  for (const path of rewritten) {
    let sameContent = true;
    try { git(root, ['diff', '--quiet', '--', path]); } catch { sameContent = false; }
    if (sameContent) { git(root, ['add', '--renormalize', '--', path]); refreshed++; }
  }
  return refreshed;
}

function report(root, problems) {
  if (!problems.length) {
    console.log('check-eol: OK (every tracked text file follows its .gitattributes eol rule; the index holds LF only).');
    return EXIT.OK;
  }
  console.error(`check-eol: ${problems.length} LINE-ENDING POLICY VIOLATION(S) in ${root} (see LINE_ENDINGS.md):`);
  for (const problem of problems.slice(0, PROBLEMS_SHOWN)) {
    console.error(`  ${problem.kind.padEnd(KIND_WIDTH)} ${problem.path}: ${problem.why}`);
  }
  if (problems.length > PROBLEMS_SHOWN) console.error(`  ... and ${problems.length - PROBLEMS_SHOWN} more`);
  const onlyWorking = problems.every((problem) => problem.kind === 'working');
  if (problems.some((problem) => problem.kind === 'control')) console.error(CONTROL_ADVICE);
  console.error(onlyWorking ? 'Fix: node check-eol.mjs --fix (rewrites working files only).' : INDEX_ADVICE);
  return EXIT.VIOLATIONS;
}

function main(argv) {
  const fix = argv.includes('--fix');
  const repoAt = argv.indexOf('--repo');
  const known = (arg) => arg === '--fix' || arg === '--repo' || (repoAt >= 0 && argv[repoAt + 1] === arg);
  if (!argv.every(known)) { console.error('usage: node check-eol.mjs [--fix] [--repo <dir>]'); return EXIT.USAGE; }
  const root = repoAt >= 0 ? argv[repoAt + 1] : git(process.cwd(), ['rev-parse', '--show-toplevel']).trim();
  let { problems } = check(root);
  if (fix) {
    const rewritten = rewriteWorkingFiles(root, problems);
    const refreshed = refreshGitCache(root, rewritten);
    console.log(`check-eol --fix: rewrote the line endings of ${rewritten.length} working file(s) to their rule; refreshed git's cache ` +
      `for ${refreshed} of them (the others have real changes and stay as they are).`);
    problems = check(root).problems;
  }
  return report(root, problems);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) process.exit(main(process.argv.slice(2)));
