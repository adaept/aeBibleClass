#!/usr/bin/env node
// check-ascii.mjs - the ASCII rule for VBA source (RT-166, owner 2026-12-05). Every byte of a tracked src/*.bas and src/*.cls
// file, and since R1217-17 (2026-12-30) of aeRibbon/src/*.bas and *.cls too, must be ASCII:
// the VBA editor shows other characters badly, and Word's code export plus py/normalize_vba.py (which read the files as UTF-8 with
// errors='replace') turn them into U+FFFD without notice. A test that names a special character must do it as ChrW(<named constant>),
// never as the literal character: a literal could be corrupted into U+FFFD and the test would then search for the wrong character and pass.
//
// The six files that held non-ASCII bytes on 2026-12-05 are allowed up to their count of that day (tools/check-ascii-baseline.json, a
// ceiling that only comes down: the clean-up of RT-166 lowers it to nothing). A file above its ceiling, or any other file with a non-ASCII
// byte, is an ERROR and names the file, the line and the character. Run by .githooks/pre-commit after check-eol.mjs.
// aeRibbon/src is frozen for aeRibbon 1.0.1 (FU-180), so its two comment lines with an arrow and a section sign
// (aeRibbonClass.cls lines 865 and 984, 5 bytes) are held by a ceiling instead of being cleaned; they go when that file is next changed.
//   node tools/check-ascii.mjs            check the repository that holds the current folder
//   node tools/check-ascii.mjs --update   lower the ceiling to today's counts (never raises it)
// Exit 0 = clean, 1 = violations (listed), 2 = usage.
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

export const BASELINE_NAME = join('tools', 'check-ascii-baseline.json');
export const VBA_SOURCE = /^(?:aeRibbon\/)?src\/[^/]+\.(?:bas|cls)$/i;
const ASCII_LIMIT = 0x7f;
const SHOWN_PER_FILE = 5;

/** The non-ASCII characters of a file's bytes, as { line, codePoint } (decoded as UTF-8; an invalid byte counts as one). */
export function nonAsciiOf(bytes) {
  const found = [];
  let line = 1;
  for (const char of bytes.toString('utf8')) {
    if (char === '\n') line += 1;
    else if (char.codePointAt(0) > ASCII_LIMIT) found.push({ line, codePoint: char.codePointAt(0) });
  }
  return found;
}

/** The number of non-ASCII BYTES (the unit of the ceiling). */
export const nonAsciiBytes = (bytes) => bytes.reduce((count, byte) => count + (byte > ASCII_LIMIT ? 1 : 0), 0);

const codeName = (codePoint) => `U+${codePoint.toString(16).toUpperCase().padStart(4, '0')}`;

/**
 * The violations: a file above its ceiling, or with non-ASCII bytes and no ceiling. `files` is [{ path, bytes }].
 * @returns {{ problems:string[], lower:string[], counts:Record<string, number> }}  `lower` names files now below their ceiling
 */
export function checkFiles(files, baseline) {
  const problems = [];
  const lower = [];
  const counts = {};
  for (const { path, bytes } of files) {
    const count = nonAsciiBytes(bytes);
    if (count > 0) counts[path] = count;
    const ceiling = baseline[path] ?? 0;
    if (count > ceiling) {
      const places = nonAsciiOf(bytes).slice(0, SHOWN_PER_FILE).map((hit) => `line ${hit.line} ${codeName(hit.codePoint)}`);
      problems.push(`${path}: ${count} non-ASCII byte(s), allowed ${ceiling} (${places.join(', ')}); use ChrW(<named constant>) ` +
        'in code and plain ASCII in comments');
    } else if (count < ceiling) {
      lower.push(`${path}: ${count} non-ASCII byte(s), ceiling ${ceiling}: run node tools/check-ascii.mjs --update`);
    }
  }
  return { problems, lower, counts };
}

/** The tracked VBA source files of the repository, with their working-tree bytes. */
function trackedVbaFiles(root) {
  const listed = execFileSync('git', ['-C', root, 'ls-files', '-z'], { encoding: 'utf8' }).split('\0').filter(Boolean);
  return listed.filter((path) => VBA_SOURCE.test(path)).map((path) => ({ path, bytes: readFileSync(join(root, path)) }));
}

function main(argv) {
  if (argv.some((arg) => arg !== '--update')) {
    console.error('usage: node tools/check-ascii.mjs [--update]');
    return 2;
  }
  const root = execFileSync('git', ['rev-parse', '--show-toplevel'], { encoding: 'utf8' }).trim();
  const baselinePath = join(root, BASELINE_NAME);
  const baseline = JSON.parse(readFileSync(baselinePath, 'utf8'));
  const { problems, lower, counts } = checkFiles(trackedVbaFiles(root), baseline.ceilings);
  if (argv.includes('--update') && !problems.length) {
    const ceilings = Object.fromEntries(Object.entries(baseline.ceilings).filter(([path]) => counts[path]).map(([path]) => [path,
      Math.min(baseline.ceilings[path], counts[path])]));
    writeFileSync(baselinePath, `${JSON.stringify({ ...baseline, ceilings }, null, 2)}\n`);
    console.log(`check-ascii: ceiling lowered (${Object.keys(ceilings).length} file(s) still allowed some non-ASCII bytes)`);
    return 0;
  }
  for (const line of lower) console.log(`NOTE  ${line}`);
  for (const line of problems) console.log(`ERROR ${line}`);
  const verdict = problems.length ? 'FAILED (RT-166: VBA source must be ASCII)' : 'OK (no new non-ASCII byte in src or aeRibbon/src)';
  console.log(`check-ascii: ${verdict}`);
  return problems.length ? 1 : 0;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) process.exitCode = main(process.argv.slice(2));
