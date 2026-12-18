#!/usr/bin/env python3
"""Quality ratchet for the Python tools of py/ (R1217-7, aeBibleAddin review 2026-12-17).

The same four rules as the owner's other repositories, written here on its own (this repository is public, LGPL-3.0-or-later):

  columns   a line longer than MAX_COLUMNS (140) characters
  length    a function longer than MAX_FUNCTION_LINES (40) lines
  names     a one-letter name of a variable, parameter, loop or comprehension target, with- or except-binding (`_` is allowed)
  numbers   a number other than 0, 1, 2 (and -1, written as minus one) outside a module-level constant with an UPPER_CASE name

The count of each kind per file is kept in py/quality_baseline.json. A count may fall but never rise: a new fault fails the check,
a clean-up is written down with --update, which refuses to raise any count. A new file starts at zero. The tests (test_*.py) are not
measured: they state expected numbers on purpose.

Run (WSL, like every Python tool here):
  python3 -I py/quality_ratchet.py            check: exit 1 when a count is above the baseline
  python3 -I py/quality_ratchet.py --report   the counts per file and every fault with its line
  python3 -I py/quality_ratchet.py --update   lower the baseline to today's counts (refuses if a count rose)
Exit codes: 0 ok, 1 a count rose, 2 usage error.
"""
import argparse
import ast
import json
import sys
from pathlib import Path

sys.dont_write_bytecode = True  # do not leave py/__pycache__ behind

HERE = Path(__file__).resolve().parent
BASELINE = HERE / "quality_baseline.json"
MAX_COLUMNS = 140
MAX_FUNCTION_LINES = 40
ALLOWED_NUMBERS = (0, 1, 2)
KINDS = ("columns", "length", "names", "numbers")
EXIT_OK, EXIT_WORSE, EXIT_USAGE = 0, 1, 2
ABOUT = ("R1217-7 (2026-12-17): the most faults of each kind each py/ tool may have; counted with py/quality_ratchet.py. "
         "Counts only come down (--update); a file not listed must have none.")


def _is_constant_name(name):
    """UPPER_CASE (letters upper case, digits and underscores allowed), the way a named constant is written."""
    return name == name.upper() and any(char.isalpha() for char in name)


def _module_constant_values(tree):
    """The value nodes of module-level assignments whose targets are all UPPER_CASE names: their numbers are named."""
    values = set()
    for statement in tree.body:
        targets = statement.targets if isinstance(statement, ast.Assign) else []
        if isinstance(statement, ast.AnnAssign) and statement.value is not None:
            targets = [statement.target]
        names = [target for target in targets if isinstance(target, ast.Name)]
        if names and len(names) == len(targets) and all(_is_constant_name(name.id) for name in names):
            values.update(id(node) for node in ast.walk(statement.value))
    return values


def _bound_names(tree):
    """Every (line, name) bound by an assignment, a parameter, a loop or comprehension target, a with- or except-binding."""
    found = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Name) and isinstance(node.ctx, ast.Store):
            found.append((node.lineno, node.id))
        elif isinstance(node, ast.arg):
            found.append((node.lineno, node.arg))
        elif isinstance(node, ast.ExceptHandler) and node.name:
            found.append((node.lineno, node.name))
    return found


def faults_of(text):
    """The faults of one file's source: a list of (kind, line, detail)."""
    tree = ast.parse(text)
    faults = [("columns", number, "%d characters" % len(line))
              for number, line in enumerate(text.splitlines(), start=1) if len(line) > MAX_COLUMNS]
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            lines = node.end_lineno - node.lineno + 1
            if lines > MAX_FUNCTION_LINES:
                faults.append(("length", node.lineno, "%s: %d lines" % (node.name, lines)))
    faults += [("names", line, name) for line, name in _bound_names(tree) if len(name) == 1 and name != "_"]
    named = _module_constant_values(tree)
    for node in ast.walk(tree):
        is_number = isinstance(node, ast.Constant) and type(node.value) in (int, float)
        if is_number and node.value not in ALLOWED_NUMBERS and id(node) not in named:
            faults.append(("numbers", node.lineno, repr(node.value)))
    return sorted(faults, key=lambda fault: (fault[1], fault[0]))


def counts_of(faults):
    return {kind: sum(1 for fault in faults if fault[0] == kind) for kind in KINDS}


def measured_files(folder=HERE):
    return [path for path in sorted(folder.glob("*.py")) if not path.name.startswith("test_")]


def measure_all(folder=HERE):
    """{ file name: [faults] } for every tool of the folder."""
    return {path.name: faults_of(path.read_text(encoding="utf8")) for path in measured_files(folder)}


def increases(baseline, current):
    """The counts above the baseline, as text; a file or kind missing from the baseline allows zero."""
    worse = []
    for name, counts in sorted(current.items()):
        for kind in KINDS:
            allowed = baseline.get(name, {}).get(kind, 0)
            if counts[kind] > allowed:
                worse.append("%s: %s %d (baseline %d)" % (name, kind, counts[kind], allowed))
    return worse


def lowered(baseline, current):
    """The baseline after a clean-up: today's counts, never above the old baseline, zero counts and clean files left out."""
    table = {}
    for name, counts in sorted(current.items()):
        row = {kind: min(counts[kind], baseline.get(name, {}).get(kind, counts[kind])) for kind in KINDS}
        row = {kind: count for kind, count in row.items() if count > 0}
        if row:
            table[name] = row
    return table


def load_baseline(path=BASELINE):
    return json.loads(path.read_text(encoding="utf8"))["counts"] if path.is_file() else {}


def write_baseline(table, path=BASELINE):
    path.write_text(json.dumps({"about": ABOUT, "counts": table}, indent=2) + "\n", encoding="utf8", newline="\n")


def main(argv):
    parser = argparse.ArgumentParser(description="Quality ratchet for py/ (R1217-7).")
    parser.add_argument("--report", action="store_true", help="print every fault and the counts per file")
    parser.add_argument("--update", action="store_true", help="lower the baseline to today's counts")
    parser.add_argument("--init", action="store_true", help="write the first baseline (only when there is none)")
    try:
        args = parser.parse_args(argv[1:])
    except SystemExit:
        return EXIT_USAGE
    faults = measure_all()
    current = {name: counts_of(found) for name, found in faults.items()}
    if args.init:
        if BASELINE.is_file():
            print("FAIL  a baseline exists already; use --update to lower it")
            return EXIT_WORSE
        write_baseline(lowered(current, current))
        print("PASS  first baseline written: today's counts are the ceiling")
        return EXIT_OK
    baseline = load_baseline()
    worse = increases(baseline, current)
    if args.report:
        for name, found in faults.items():
            for kind, line, detail in found:
                print("py/%s:%d  %s  %s" % (name, line, kind, detail))
    if args.update and not worse:
        write_baseline(lowered(baseline, current))
        print("PASS  baseline written")
        return EXIT_OK
    for message in worse:
        print("WORSE  " + message)
    total = sum(sum(counts.values()) for counts in current.values())
    verdict = "FAIL  %d count(s) above the baseline" % len(worse) if worse else "PASS  nothing got worse"
    print("%s: %d faults in %d files" % (verdict, total, len(current)))
    return EXIT_WORSE if worse else EXIT_OK


if __name__ == "__main__":
    sys.exit(main(sys.argv))
