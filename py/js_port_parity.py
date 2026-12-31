#!/usr/bin/env python3
"""Parity check: aeBibleClass.cls VBA Test/Case numbers vs. aeBibleAddin JS port status.

Built per adaept5tudio-word-addin-conversion-plan.md Section 15.11a's proposed
mechanism: enumerate the VBA side's actual Case-N set (since R1217-19 MP-2, 2026-12-31: the
DispatchTest of aeBibleClass.cls, the test list data/tests.tsv and its descriptions
data/tests.en-US.txt; before, the four dispatch switches of aeBibleClass.cls), enumerate what
aeBibleAddin has ported/tested/live-wired for each
Case number (found via "Case N" / "Test N" annotations in source comments, linked to
the nearest function definition below them), and report one row per VBA Case.

This is a review tool, not an authority: it surfaces candidates by pattern-matching
comments, which can over- or under-attribute in edge cases. Read the per-case
evidence (file:line, function name) before trusting a status, especially for
MENTIONED and NOT PORTED rows.

Wiring statuses (best reach of any function attributed to the Case; revised 2026-10-21):
  LIVE-WIRED        reachable from taskpane.ts (the real UI), directly or through other functions
  SPIKE-WIRED       reachable from audit-spike.ts (the aeAuditSpike console hooks) but not from the UI
  TESTED-ONLY       exercised by tests only: no UI path and no console path (an "orphan")
  PORTED-NOT-WIRED  not reachable from the UI, the console hooks or any test
Reachability follows IDENTIFIER references between top-level functions (comments and imports
stripped), so a core passed as an argument to a wrapper (countOoxmlRange(..., countXInParagraphs))
counts, and a wrapper that is tested or hooked makes its core tested or hooked. The UI walk does
not enter audit-spike.ts, so taskpane.ts calling wireUpAuditSpike does not make every hook "LIVE".
Since FU-182 (2026-12-28) a function is a (file, name) node and a name resolves through ITS file
only: the file's own function, else the function its import names (re-exports, `export *` barrels,
`ns.member` of a namespace import followed). Before, any same-named identifier in any file (a
parameter, an object key) linked to every function of that name, which made two ports look more
wired than they were (Case 109's helper looked LIVE; countContractions looked hooked by its key).
Clean pass for a re-pin of the baseline tag: 0 NOT PORTED, 0 MENTIONED, 0 PORTED-NOT-WIRED.

Usage: python3 py/js_port_parity.py [--case N] [--js-root PATH]
"""
import argparse
import os
import re
import sys
from datetime import datetime
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
VBA_FILE = REPO_ROOT / "src" / "aeBibleClass.cls"
DEFAULT_JS_ROOT = REPO_ROOT.parent / "aeBibleAddin"

DISPATCH_NAME = "DispatchTest"
TEST_LIST_FILE = REPO_ROOT / "data" / "tests.tsv"
TEST_TEXT_FILE = REPO_ROOT / "data" / "tests.en-US.txt"

# The comment walk above a function: at most this many lines, and it stops after this many non-comment lines in a row.
MAX_COMMENT_WALK_LINES = 80
MAX_NONCOMMENT_GAP = 3
# An evidence row is (file, function, live, spike, tested): the reach flags follow the two name columns.
EVIDENCE_NAME_COLUMNS = 2
STATUSES = ["NOT PORTED", "MENTIONED", "PORTED-NOT-WIRED", "TESTED-ONLY", "SPIKE-WIRED", "LIVE-WIRED"]

HEADER_RE = re.compile(r'^\s*(Public\s+|Private\s+)?(Function|Sub|Property)\s+', re.IGNORECASE)
# "Case 7" on its own line, or the one-line "Case 7: ResultArray(TestNum) = Count7" of DispatchTest (the part before the colon).
CASE_LINE_RE = re.compile(r'^\s*Case\s+([^:]+?)\s*(?::.*)?$', re.IGNORECASE)
FUNC_DEF_RE = re.compile(r'^(export\s+)?(async\s+)?function\s+(?P<name>\w+)\s*\(')

# Top-level (column 0) function declarations, and the column-0 declarations that end a function body.
COL0_FUNC_RE = re.compile(r'^(export\s+)?(default\s+)?(async\s+)?function\s+(?P<name>\w+)\s*[(<]')
COL0_DECL_RE = re.compile(r'^(export\s|async\s|const\s|let\s|var\s|interface\s|type\s|function\s|class\s|enum\s|declare\s)')
IDENT_RE = re.compile(r'[A-Za-z_]\w*')
IMPORT_RE = re.compile(r'^[ \t]*import\b.*?\bfrom\s+[\'"][^\'"]*[\'"]', re.MULTILINE | re.DOTALL)
REEXPORT_RE = re.compile(r'^[ \t]*export\b[^;\n]*?\bfrom\s+[\'"][^\'"]*[\'"]', re.MULTILINE | re.DOTALL)

# Matches "Case N", "Cases N", "Test N", "Tests N" followed by a digit/separator run
# (comma, slash, hyphen/en-dash, or the word "to"/"To" for VBA-style ranges).
NUM_LIST_RE = re.compile(
    r'\b(?:Case|Cases|Test|Tests)\s+(\d+(?:\s*(?:,|/|-|\u2013|[Tt]o)\s*\d+)*)'
)


def fail(msg):
    print(f"ERROR: {msg}", file=sys.stderr)
    sys.exit(1)


# ---------------------------------------------------------------------------
# VBA side
# ---------------------------------------------------------------------------

def extract_vba_block(lines, func_name):
    start = None
    pat = re.compile(rf'^\s*(Public\s+|Private\s+)?(Function|Sub)\s+{re.escape(func_name)}\b', re.IGNORECASE)
    for row, line in enumerate(lines):
        if pat.match(line):
            start = row
            break
    if start is None:
        fail(f"could not find VBA routine {func_name} in {VBA_FILE}")
    end = len(lines)
    for later in range(start + 1, len(lines)):
        if HEADER_RE.match(lines[later]):
            end = later
            break
    return lines[start:end]


def parse_vba_case_numbers(block_lines):
    nums = set()
    for line in block_lines:
        match = CASE_LINE_RE.match(line)
        if not match:
            continue
        spec = match.group(1).strip()
        if spec.lower().startswith("else"):
            continue
        for part in re.split(r'\s*,\s*', spec):
            to_m = re.match(r'^(\d+)\s+To\s+(\d+)$', part, re.IGNORECASE)
            if to_m:
                nums.update(range(int(to_m.group(1)), int(to_m.group(2)) + 1))
            elif part.isdigit():
                nums.add(int(part))
    return nums


def data_lines(path):
    """The lines of a data file that are neither empty nor a "#" comment; fails when the file is missing."""
    if not path.is_file():
        fail(f"could not find {path}")
    return [line for line in path.read_text(encoding="utf-8").splitlines() if line.strip() and not line.lstrip().startswith("#")]


def test_list_numbers():
    """The test numbers of data/tests.tsv (its first column)."""
    return {int(line.split("\t")[0]) for line in data_lines(TEST_LIST_FILE) if line.split("\t")[0].isdigit()}


def description_numbers():
    """The test numbers that have a description in data/tests.en-US.txt (the keys that are a number; "94.hint" is not)."""
    keys = (line.split("=")[0].strip() for line in data_lines(TEST_TEXT_FILE) if "=" in line)
    return {int(key) for key in keys if key.isdigit()}


def load_vba_cases():
    text = VBA_FILE.read_text(encoding="utf-8", errors="replace")
    lines = text.splitlines()
    match = re.search(r'Private\s+Const\s+MaxTests\s*=\s*(\d+)', text)
    if not match:
        fail("could not find 'Private Const MaxTests = N' in aeBibleClass.cls")
    max_tests = int(match.group(1))

    switch_cases = {
        DISPATCH_NAME: parse_vba_case_numbers(extract_vba_block(lines, DISPATCH_NAME)),
        "data/tests.tsv": test_list_numbers(),
        "data/tests.en-US.txt": description_numbers(),
    }

    expected = set(range(1, max_tests + 1))
    consistency_issues = []
    for name, nums in switch_cases.items():
        missing = sorted(expected - nums)
        extra = sorted(nums - expected)
        if missing:
            consistency_issues.append(f"{name}: missing Case(s) {missing}")
        if extra:
            consistency_issues.append(f"{name}: out-of-range Case(s) {extra}")

    return max_tests, expected, consistency_issues


# ---------------------------------------------------------------------------
# JS side
# ---------------------------------------------------------------------------

def expand_prose_numbers(spec):
    tokens = re.split(r'\s*(?:,|/|[Tt]o)\s*', spec)
    nums = set()
    for tok in tokens:
        tok = tok.strip()
        if not tok:
            continue
        span = re.match(r'^(\d+)\s*[-\u2013]\s*(\d+)$', tok)
        if span:
            nums.update(range(int(span.group(1)), int(span.group(2)) + 1))
        elif tok.isdigit():
            nums.add(int(tok))
    return nums


def find_case_refs(text):
    found = set()
    for match in NUM_LIST_RE.finditer(text):
        found |= expand_prose_numbers(match.group(1))
    return found


def iter_ts_files(js_root, pattern="*.ts"):
    for path in js_root.rglob(pattern):
        parts = path.parts
        if "node_modules" in parts or "dist" in parts or ".git" in parts:
            continue
        yield path


def is_comment_or_blank(line):
    stripped = line.strip()
    return (
        stripped == ""
        or stripped.startswith("//")
        or stripped.startswith("*")
        or stripped.startswith("/**")
        or stripped.startswith("/*")
        or stripped.endswith("*/")
    )


def extract_function_case_map(path, max_lines=MAX_COMMENT_WALK_LINES, max_noncomment_gap=MAX_NONCOMMENT_GAP):
    """Map function name -> set of Case/Test numbers mentioned in the comment block
    immediately preceding its definition. Walks upward from the function, tolerating
    up to `max_noncomment_gap` consecutive non-comment lines in a row (e.g. a lone
    `const X = ...` sitting between a doc-comment and the function it describes)
    before giving up -- this stops the walk from bleeding into an unrelated, distant
    file-header comment while still crossing small intervening declarations. Also
    truncated at the previous function's own definition line and at `max_lines`."""
    try:
        lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        return {}
    func_positions = []
    for row, line in enumerate(lines):
        match = FUNC_DEF_RE.match(line.strip())
        if match:
            func_positions.append((row, match.group("name")))
    mapping = {}
    for idx, (row, func_name) in enumerate(func_positions):
        prev_end = func_positions[idx - 1][0] + 1 if idx > 0 else 0
        collected = []
        noncomment_streak = 0
        above = row - 1
        while above >= prev_end and (row - above) <= max_lines:
            line = lines[above]
            if is_comment_or_blank(line):
                noncomment_streak = 0
            else:
                noncomment_streak += 1
                if noncomment_streak > max_noncomment_gap:
                    break
            collected.append(line)
            above -= 1
        chunk = "\n".join(reversed(collected))
        nums = find_case_refs(chunk)
        if nums:
            mapping.setdefault(func_name, set()).update(nums)
    return mapping


def strip_code(text):
    """Source text with block comments, line comments (not the // of a URL), imports and
    re-exports removed, so identifier matching only sees real code."""
    text = re.sub(r'/\*.*?\*/', ' ', text, flags=re.DOTALL)
    text = re.sub(r'(?<!:)//[^\n]*', ' ', text)
    text = IMPORT_RE.sub(' ', text)
    text = REEXPORT_RE.sub(' ', text)
    return text


def split_functions(code):
    """[(name, segment_text)] for each top-level function: the segment runs from the declaration
    to the next column-0 declaration. Nested functions stay inside their parent's segment."""
    lines = code.splitlines()
    starts = []
    for row, line in enumerate(lines):
        match = COL0_FUNC_RE.match(line)
        if match:
            starts.append((row, match.group("name")))
    segments = []
    for row, name in starts:
        end = len(lines)
        for later in range(row + 1, len(lines)):
            if COL0_DECL_RE.match(lines[later]):
                end = later
                break
        segments.append((name, "\n".join(lines[row:end])))
    return segments


def strip_comments(text):
    """Source text with block and line comments removed (not the // of a URL); imports kept."""
    text = re.sub(r'/\*.*?\*/', ' ', text, flags=re.DOTALL)
    return re.sub(r'(?<!:)//[^\n]*', ' ', text)


class FileScope:
    """What one source file can name (FU-182, 2026-12-28): its own top-level functions, the names it imports (local name ->
    (module specifier, exported name)), its namespace imports (alias -> specifier), and what it re-exports."""

    def __init__(self, text):
        code = strip_comments(text)
        self.imports = {}
        self.namespaces = {}
        self.reexports = {}      # exported name -> (specifier, name in that module)
        self.star_reexports = []  # specifiers of `export * from`
        self.default_name = None
        for match in IMPORT_CLAUSE_RE.finditer(code):
            self._add_import(match.group(1).strip(), match.group(2))
        for match in REEXPORT_NAMED_RE.finditer(code):
            for exported, original in named_bindings(match.group(1)):
                self.reexports[exported] = (match.group(2), original)
        self.star_reexports = STAR_REEXPORT_RE.findall(code)
        for match in LOCAL_EXPORT_RE.finditer(code):  # `export { a, b as c }` without from: a local or an imported name
            for exported, original in named_bindings(match.group(1)):
                if original in self.imports:
                    self.reexports[exported] = self.imports[original]
        match = DEFAULT_FUNC_RE.search(code)
        self.default_name = match.group(1) if match else None
        self.code = strip_code(text)  # kept: file_references reads it instead of the file again
        self.segments = split_functions(self.code)
        self.defined = {name for name, _ in self.segments}

    def _add_import(self, clause, spec):
        if clause.startswith("type "):
            return
        ns = re.match(r'\*\s+as\s+(\w+)', clause)
        if ns:
            self.namespaces[ns.group(1)] = spec
            return
        default = re.match(r'(\w+)\s*(,|$)', clause)
        if default:
            self.imports[default.group(1)] = (spec, "default")
        braces = re.search(r'\{(.*)\}', clause, re.DOTALL)
        if braces:
            for local, original in named_bindings(braces.group(1)):
                self.imports[local] = (spec, original)


IMPORT_CLAUSE_RE = re.compile(r'^[ \t]*import\s+(?!\()([^\'";]*?)\s+from\s+[\'"]([^\'"]+)[\'"]', re.MULTILINE | re.DOTALL)
REEXPORT_NAMED_RE = re.compile(r'^[ \t]*export\s+(?!type\b)\{([^}]*)\}\s*from\s+[\'"]([^\'"]+)[\'"]', re.MULTILINE)
STAR_REEXPORT_RE = re.compile(r'^[ \t]*export\s+\*\s+from\s+[\'"]([^\'"]+)[\'"]', re.MULTILINE)
LOCAL_EXPORT_RE = re.compile(r'^[ \t]*export\s+\{([^}]*)\}[ \t]*;?[ \t]*$', re.MULTILINE)
DEFAULT_FUNC_RE = re.compile(r'^export\s+default\s+(?:async\s+)?function\s+(\w+)', re.MULTILINE)


def named_bindings(inner):
    """`a, b as c, type T` -> [(exported, original)] (or [(local, original)] for an import); type-only names dropped."""
    out = []
    for part in inner.split(","):
        part = part.strip()
        if not part or part.startswith("type "):
            continue
        match = re.match(r'(\w+)(?:\s+as\s+(\w+))?$', part)
        if match:
            original, alias = match.group(1), match.group(2) or match.group(1)
            out.append((alias, original))
    return out


class ModuleGraph:
    """Functions as (file, name) nodes; a name in a function resolves through ITS file only (FU-182): the file's own function, else
    the function its import names (following re-exports and `export *` barrels), else a namespace import's `ns.member`. Before
    FU-182 every same-named identifier anywhere linked to a function of that name, so a parameter called `paragraphText` in a file
    the pane reaches made an unrelated function `paragraphText` look LIVE (Case 109, 2026-12-27)."""

    def __init__(self, source_files):
        self.scopes = {}
        self.by_path = {}
        for path in source_files:
            try:
                self.scopes[path] = FileScope(path.read_text(encoding="utf-8", errors="replace"))
            except OSError:
                continue
            self.by_path[os.path.normpath(str(path))] = path
        self.spec_cache = {}

    def resolve_spec(self, from_file, spec):
        """The source file a relative specifier names (x.ts, x/index.ts; a .js or .ts suffix read as .ts), or None. Paths are
        normalized as strings: Path.resolve() asks the file system per folder, about 20 s per run on /mnt/c (profiled 2026-12-28)."""
        if not spec.startswith("."):
            return None
        key = (from_file.parent, spec)
        if key not in self.spec_cache:
            base = os.path.normpath(os.path.join(str(from_file.parent), spec))
            stem = base[:-len(".js")] if base.endswith((".js", ".ts")) else base
            candidates = (stem + ".ts", os.path.join(stem, "index.ts"))
            found = [self.by_path[candidate] for candidate in candidates if candidate in self.by_path]
            self.spec_cache[key] = found[0] if found else None
        return self.spec_cache[key]

    def resolve_export(self, file, name, seen=None):
        """The node (file, function) that `name` exported by `file` is, through re-exports; None when it is not a function."""
        seen = seen if seen is not None else set()
        if file is None or (file, name) in seen or file not in self.scopes:
            return None
        seen.add((file, name))
        scope = self.scopes[file]
        if name == "default":
            name = scope.default_name
            if name is None:
                return None
        if name in scope.defined:
            return (file, name)
        if name in scope.reexports:
            spec, original = scope.reexports[name]
            return self.resolve_export(self.resolve_spec(file, spec), original, seen)
        for spec in scope.star_reexports:
            found = self.resolve_export(self.resolve_spec(file, spec), name, seen)
            if found:
                return found
        return None

    def resolve_in(self, file, code):
        """The function nodes the code of one file names."""
        scope = self.scopes[file]
        found = set()
        for ident in set(IDENT_RE.findall(code)):
            if ident in scope.defined:
                found.add((file, ident))
            elif ident in scope.imports:
                spec, original = scope.imports[ident]
                node = self.resolve_export(self.resolve_spec(file, spec), original)
                if node:
                    found.add(node)
        for alias, spec in scope.namespaces.items():
            for member in re.findall(rf'\b{re.escape(alias)}\s*\.\s*(\w+)', code):
                node = self.resolve_export(self.resolve_spec(file, spec), member)
                if node:
                    found.add(node)
        return found

    def edges(self):
        out = {}
        for file, scope in self.scopes.items():
            for name, seg in scope.segments:
                node = (file, name)
                out[node] = out.get(node, set()) | (self.resolve_in(file, seg) - {node})
        return out

    def file_references(self, paths):
        """The function nodes named anywhere in the code of these files."""
        refs = set()
        for path in paths:
            if path in self.scopes:
                refs |= self.resolve_in(path, self.scopes[path].code)
        return refs


def reach(seeds, edges, blocked=frozenset()):
    """Every function reachable from the seed names by following references."""
    seen = set()
    stack = [seed for seed in seeds if seed not in blocked]
    while stack:
        node = stack.pop()
        if node in seen:
            continue
        seen.add(node)
        for target in edges.get(node, ()):
            if target not in seen and target not in blocked:
                stack.append(target)
    return seen


def reach_sets(all_ts, source_files):
    """(ui_reach, spike_reach, tested_reach): the function nodes reached from taskpane.ts, audit-spike.ts and the tests."""
    test_files = [path for path in all_ts if path.name.endswith(".test.ts")]
    ui_files = [path for path in source_files if path.name == "taskpane.ts"]
    spike_files = [path for path in source_files if path.name == "audit-spike.ts"]
    graph = ModuleGraph(all_ts)
    edges = graph.edges()
    spike_defined = {node for node in edges if node[0].name == "audit-spike.ts"}
    # UI walk never enters audit-spike.ts (taskpane.ts calls wireUpAuditSpike, which would otherwise
    # make every console hook look "live"); the console and test walks go everywhere.
    ui_reach = reach(graph.file_references(ui_files), edges, blocked=spike_defined)
    spike_reach = reach(graph.file_references(spike_files), edges)
    tested_reach = reach(graph.file_references(test_files), edges)
    return ui_reach, spike_reach, tested_reach


def case_attributions(source_files):
    """(case_to_funcs, bare_mentions): Case number -> {(file, function)} from the comment above a function, and Case number ->
    {file} for every mention anywhere (docstring notes, out-of-scope callouts), so a Case with no function still shows MENTIONED."""
    case_to_funcs = {}
    bare_mentions = {}
    for path in source_files:
        for func_name, nums in extract_function_case_map(path).items():
            for num in nums:
                case_to_funcs.setdefault(num, set()).add((path, func_name))
        try:
            text = path.read_text(encoding="utf-8", errors="replace")
        except OSError:
            continue
        for num in find_case_refs(text):
            bare_mentions.setdefault(num, set()).add(path)
    return case_to_funcs, bare_mentions


def wiring_status(live, spike, tested):
    """The best reach of a ported Case, as the report names it."""
    if live:
        return "LIVE-WIRED"
    if spike:
        return "SPIKE-WIRED"
    return "TESTED-ONLY" if tested else "PORTED-NOT-WIRED"


def load_js_status(js_root):
    """Returns case_number -> dict(status, evidence=[(file, func_name, live, spike, tested), ...])."""
    all_ts = list(iter_ts_files(js_root))
    source_files = [path for path in all_ts if not path.name.endswith(".test.ts")]
    reaches = reach_sets(all_ts, source_files)
    case_to_funcs, bare_mentions = case_attributions(source_files)
    result = {}
    for num in set(case_to_funcs) | set(bare_mentions):
        # Sort before iterating -- Python randomizes str hash seeds per process, so iterating
        # a set of (Path, str) tuples directly would reorder this evidence on every run with no
        # underlying change, turning the tracked report into diff noise.
        funcs = sorted(case_to_funcs.get(num, set()), key=lambda pair: (str(pair[0]), pair[1]))
        evidence = [(str(path.relative_to(js_root)), func_name, *((path, func_name) in found for found in reaches))
                    for path, func_name in funcs]
        if funcs:
            flags = zip(*(row[EVIDENCE_NAME_COLUMNS:] for row in evidence))  # (live...), (spike...), (tested...)
            status = wiring_status(*(any(column) for column in flags))
        else:
            status = "MENTIONED"
            evidence = [(str(path.relative_to(js_root)), "(no associated function found)", False, False, False)
                        for path in sorted(bare_mentions.get(num, set()), key=str)]
        result[num] = {"status": status, "evidence": evidence}
    return result


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

def build_report(args, max_tests, expected, consistency_issues, js_status):
    lines = []
    out = lines.append
    out(f"Generated: {datetime.now().isoformat(timespec='seconds')}")
    out(f"Command: python3 py/js_port_parity.py{' --case ' + str(args.case) if args.case else ''}")
    out("This file is overwritten on every run -- diff it in git to see what changed.")
    out("")
    out(f"VBA side: aeBibleClass.cls MaxTests = {max_tests} (Cases 1..{max_tests})")
    if consistency_issues:
        out("VBA test list consistency issues found:")
        for issue in consistency_issues:
            out(f"  - {issue}")
    else:
        out("VBA test list consistency: OK (DispatchTest, data/tests.tsv and data/tests.en-US.txt cover 1..MaxTests identically)")
    out("")

    cases_to_show = [args.case] if args.case else sorted(expected)
    counts = case_table(out, cases_to_show, js_status, args.js_root.name)
    if not args.case:
        summary(out, cases_to_show, js_status, counts)
    return "\n".join(lines) + "\n"


def case_table(out, cases_to_show, js_status, js_root_name):
    """One row (or one row per evidence line) per Case; returns the count of each status."""
    counts = dict.fromkeys(STATUSES, 0)
    header = f"{'Case':>4}  {'Status':<17}  Evidence"
    out(header)
    out("-" * len(header))
    for num in cases_to_show:
        info = js_status.get(num)
        status = info["status"] if info else "NOT PORTED"
        counts[status] += 1
        evidence = info["evidence"] if info else []
        if not evidence:
            out(f"{num:>4}  {status:<17}  (no mention found anywhere in {js_root_name})")
        for row, (fpath, fname, is_live, is_spike, is_tested) in enumerate(evidence):
            tags = [tag for tag, on in (("LIVE", is_live), ("SPIKE", is_spike), ("TESTED", is_tested)) if on]
            tag = "+".join(tags) if tags else "-"
            prefix = f"{num:>4}  {status:<17}" if row == 0 else f"{'':>4}  {'':<17}"
            out(f"{prefix}  {fpath} :: {fname} [{tag}]")
    return counts


def summary(out, cases_to_show, js_status, counts):
    """The counts, the Case lists still needing work, and the re-pin verdict."""
    def status_of(num):
        return (js_status.get(num) or {}).get("status", "NOT PORTED")
    out("")
    out("Summary:")
    for status in STATUSES:
        out(f"  {status:<17} {counts[status]}")
    not_ported = [num for num in cases_to_show if status_of(num) in ("NOT PORTED", "MENTIONED")]
    not_wired = [num for num in cases_to_show if status_of(num) == "PORTED-NOT-WIRED"]
    orphans = [num for num in cases_to_show if status_of(num) == "TESTED-ONLY"]
    out("")
    out(f"Candidates still needing JS-port work (NOT PORTED or MENTIONED-only): {not_ported}")
    out(f"Ported but not wired anywhere (PORTED-NOT-WIRED): {not_wired}")
    out(f"Orphans (TESTED-ONLY: tested, but no UI path and no console hook): {orphans}")
    clean = not not_ported and not not_wired
    out(f"Clean pass for a baseline re-pin (0 NOT PORTED, 0 MENTIONED, 0 PORTED-NOT-WIRED): {'YES' if clean else 'NO'}")
    out("")
    out("Evidence is a best-effort heuristic (comment-proximity attribution plus identifier")
    out("reachability) -- trust NOT PORTED as unambiguous (nothing was found at all); spot-check")
    out("LIVE/SPIKE/TESTED tags and function-name attributions before relying on them,")
    out("especially for older Cases where multiple functions sit close together in the source.")


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case", type=int, help="show detail for a single Case number only")
    ap.add_argument("--js-root", type=Path, default=DEFAULT_JS_ROOT)
    ap.add_argument(
        "--output", type=Path, default=None,
        help=f"write report to this file (default: <js-root>/rpt/js_port_parity_report.txt). "
             "Pass '-' to skip writing a file."
    )
    args = ap.parse_args()

    max_tests, expected, consistency_issues = load_vba_cases()
    js_status = load_js_status(args.js_root)
    report = build_report(args, max_tests, expected, consistency_issues, js_status)

    print(report, end="")

    output_path = args.output
    if output_path is None:
        output_path = args.js_root / "rpt" / "js_port_parity_report.txt"
    if str(output_path) != "-":
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(report, encoding="utf-8")
        print(f"\nReport written to {output_path}")


if __name__ == "__main__":
    main()
