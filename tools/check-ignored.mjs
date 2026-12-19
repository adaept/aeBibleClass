// check-ignored.mjs - nothing that .gitignore ignores may be committed (S-2b, owner 2026-12-18). This repository is PUBLIC: the docm,
// its release archives in Bible/ and the third-party drops are kept out by .gitignore, but `git add -f` (or a file committed before its
// pattern existed: branch v59 published Bible/ that way, deleted 2026-12-18) gets past it. .gitignore stays the one list of what is
// private; this check only refuses a commit that would carry such a file anyway. Deleting a tracked ignored file is allowed (that is
// the fix). Run by .githooks/pre-commit after check-ascii.mjs.
//   node tools/check-ignored.mjs           the staged files (added, copied, modified, renamed) of the repository of the current folder
//   node tools/check-ignored.mjs --all     every tracked file (what a bypassed hook would have let in)
// Exit 0 = clean, 1 = a staged or tracked file is ignored (listed with the .gitignore line that ignores it), 2 = usage.
import { execFileSync } from 'node:child_process';
import { pathToFileURL } from 'node:url';

const STAGED = ['diff', '--cached', '--name-only', '--diff-filter=ACMR', '-z'];
const TRACKED = ['ls-files', '-z'];
const VERBOSE_FIELDS = 4; // git check-ignore -v -z: source, line number, pattern, path
const EXIT = Object.freeze({ OK: 0, IGNORED: 1, USAGE: 2 });

const git = (root, args, input) => execFileSync('git', ['-C', root, ...args], { encoding: 'utf8', input });
const nulList = (text) => text.split('\0').filter(Boolean);

/**
 * The ignored ones among `paths`, each with the rule that ignores it: [{ path, source, line, pattern }]. Uses the patterns only
 * (--no-index), so a tracked file is judged like a new one; a negated pattern (`!rpt/JUDE - Sample.docx`) keeps its file allowed.
 */
export function ignoredOf(root, paths) {
  if (!paths.length) return [];
  let output;
  try {
    output = git(root, ['check-ignore', '--no-index', '-v', '-z', '--stdin'], `${paths.join('\0')}\0`);
  } catch (error) {
    if (error.status === 1) return []; // git check-ignore: exit 1 = none of the paths is ignored
    throw error;
  }
  const fields = nulList(output);
  const found = [];
  for (let at = 0; at + VERBOSE_FIELDS <= fields.length; at += VERBOSE_FIELDS) {
    const [source, line, pattern, path] = fields.slice(at, at + VERBOSE_FIELDS);
    if (!pattern.startsWith('!')) found.push({ path, source, line, pattern });
  }
  return found;
}

function main(argv) {
  if (argv.some((arg) => arg !== '--all')) {
    console.error('usage: node tools/check-ignored.mjs [--all]');
    return EXIT.USAGE;
  }
  const root = execFileSync('git', ['rev-parse', '--show-toplevel'], { encoding: 'utf8' }).trim();
  const scope = argv.includes('--all') ? 'tracked' : 'staged';
  const found = ignoredOf(root, nulList(git(root, scope === 'tracked' ? TRACKED : STAGED)));
  for (const { path, source, line, pattern } of found) console.log(`ERROR ${path}: ignored by ${source}:${line} (${pattern})`);
  const verdict = found.length
    ? `FAILED (${found.length} ${scope} file(s) that .gitignore ignores; this repository is public: unstage them, or git rm --cached)`
    : `OK (no ${scope} file is ignored)`;
  console.log(`check-ignored: ${verdict}`);
  return found.length ? EXIT.IGNORED : EXIT.OK;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) process.exitCode = main(process.argv.slice(2));
