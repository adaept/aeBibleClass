#!/usr/bin/env python3
"""
ribbon_export_trim.py - Production export gateway for the Radiant Word Bible ribbon.

Reads dev VBA sources from src/, computes the call graph rooted at the ribbon
callbacks declared in customUI14backupRWB.xml (plus AutoExec / RibbonOnLoad /
Document_Open), and writes trimmed copies into aeRibbon/src/ containing only
reachable routines.

Idempotent: re-running on the same src/ produces identical aeRibbon/src/ output.

Per md/aeProductionRibbonPlan.md sec 2.3:
  - TRIM (call-graph reachability): basBibleRibbonSetup.bas, aeRibbonClass.cls,
    aeBibleClass.cls, aeBibleCitationClass.cls
  - COPY AS-IS (small, all-public): basRibbonDeferred.bas, basUIStrings.bas
  - EXCLUDED: ThisDocument.cls (handled as build step; see BUILD.md sec 7.2)

Usage:
    python3 py/ribbon_export_trim.py
    python3 py/ribbon_export_trim.py --check    # writes nothing; lists each file that would change, exit 1 if any (FU-180)

Honors [feedback_casing]: no identifier-casing changes, ever. We only
add or remove whole routine blocks; surviving text is byte-identical to src/.
"""

from __future__ import annotations

import argparse
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Set, Tuple

# ----- Configuration ---------------------------------------------------------

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
OUT_DIR = REPO_ROOT / "aeRibbon" / "src"
LOG_PATH = REPO_ROOT / "aeRibbon" / "RoutineLog.md"
RIBBON_XML = REPO_ROOT / "customUI14backupRWB.xml"

TRIM_FILES = [
    "basBibleRibbonSetup.bas",
    "aeRibbonClass.cls",
    "aeBibleCitationClass.cls",
    "basSBL_VerseCountsGenerator.bas",
]
ASIS_FILES = [
    "basRibbonDeferred.bas",
    "basUIStrings.bas",
]

EXTRA_ROOTS = {"AutoExec", "RibbonOnLoad", "Document_Open", "Instance"}

# VBA implicit-call names: Word/VBA invokes these without an explicit caller.
# They must always be preserved if defined, regardless of static reachability.
LIFECYCLE_NAMES = {
    "class_initialize", "class_terminate",
    "document_open", "document_close", "document_new",
    "autoexec", "autonew", "autoopen", "autoclose", "autoexit",
}

# ----- Ribbon XML root extraction --------------------------------------------

def extract_callback_roots(xml_path: Path) -> Set[str]:
    """Pull every attribute value that looks like a VBA callback name."""
    roots: Set[str] = set()
    tree = ET.parse(xml_path)
    callback_attrs = {
        "onLoad", "onAction", "onChange",
        "getLabel", "getEnabled", "getKeytip",
        "getItemCount", "getItemLabel", "getItemID", "getText",
        "getVisible", "getImage", "getScreentip", "getSupertip",
    }
    for elem in tree.iter():
        for attr, value in elem.attrib.items():
            if attr in callback_attrs and value and re.match(r"^[A-Za-z_]\w*$", value):
                roots.add(value)
    return roots

# ----- VBA file parser -------------------------------------------------------

# A routine starts on a line matching this, ignoring leading whitespace:
ROUTINE_START = re.compile(
    r"^\s*(?:Public|Private|Friend)?\s*(?:Static\s+)?"
    r"(?P<kind>Sub|Function|Property\s+(?:Get|Let|Set))\s+"
    r"(?P<name>[A-Za-z_]\w*)\b",
    re.IGNORECASE,
)
ROUTINE_END = re.compile(
    r"^\s*End\s+(?:Sub|Function|Property)\s*$",
    re.IGNORECASE,
)
ATTRIBUTE_LINE = re.compile(r"^\s*Attribute\s+VB_", re.IGNORECASE)

# Identifier scan for call-graph edges: match VBA identifiers, case-insensitive.
IDENT = re.compile(r"[A-Za-z_]\w*")

class Routine:
    __slots__ = ("name", "kind", "start", "end", "lines", "attr_lines")
    def __init__(self, name: str, kind: str, start: int, end: int,
                 lines: List[str], attr_lines: List[str]):
        self.name = name
        self.kind = kind
        self.start = start
        self.end = end
        self.lines = lines
        self.attr_lines = attr_lines  # leading Attribute lines that belong to this routine

class ParsedFile:
    def __init__(self, path: Path, raw: str):
        self.path = path
        self.raw_lines = raw.splitlines(keepends=True)
        # Header: everything from line 0 up to (but not including) the first routine.
        # Routines: list of Routine.
        # Trailer: anything after the last End Sub/Function/Property (rare).
        self.header_end = 0
        self.routines: List[Routine] = []
        self.trailer_start = len(self.raw_lines)
        self._parse()

    def _parse(self) -> None:
        lines = self.raw_lines
        i = 0
        n = len(lines)
        first_routine_idx: int | None = None
        last_end_idx = -1

        while i < n:
            m = ROUTINE_START.match(lines[i])
            if m:
                # A routine begins. Capture any preceding Attribute lines that
                # were emitted between the prior routine's End and this start
                # (VBA Property attributes), but we treat them as part of the
                # header for the first routine, and as preface for subsequent
                # routines only if they appear inline with the routine.
                # Simpler: leading Attribute lines just before the routine
                # (no blank line separation) belong to this routine.
                attr_lines: List[str] = []
                j = i - 1
                while j > last_end_idx and ATTRIBUTE_LINE.match(lines[j]):
                    attr_lines.insert(0, lines[j])
                    j -= 1
                routine_first = j + 1  # first line that "belongs" to this routine (attrs or def)

                if first_routine_idx is None:
                    first_routine_idx = routine_first
                    self.header_end = routine_first

                # Find matching End
                k = i + 1
                while k < n and not ROUTINE_END.match(lines[k]):
                    k += 1
                if k >= n:
                    raise ValueError(f"Unterminated routine {m.group('name')} in {self.path}")
                routine_lines = lines[routine_first:k + 1]
                # attr_lines is a slice prefix of routine_lines, so do not pass
                # it separately when writing; we keep it only for diagnostics.
                self.routines.append(Routine(
                    name=m.group("name"),
                    kind=m.group("kind"),
                    start=routine_first,
                    end=k + 1,
                    lines=routine_lines,
                    attr_lines=attr_lines,
                ))
                last_end_idx = k
                i = k + 1
            else:
                i += 1

        if first_routine_idx is None:
            # No routines at all - entire file is "header".
            self.header_end = n
            self.trailer_start = n
        else:
            self.trailer_start = last_end_idx + 1

    def header(self) -> List[str]:
        return self.raw_lines[:self.header_end]

    def trailer(self) -> List[str]:
        return self.raw_lines[self.trailer_start:]


# ----- Identifier extraction (skipping comments and strings) ----------------

def strip_comments_and_strings(line: str) -> str:
    """Return line with VBA comments and string literals blanked out."""
    out = []
    i = 0
    in_str = False
    while i < len(line):
        ch = line[i]
        if in_str:
            if ch == '"':
                if i + 1 < len(line) and line[i + 1] == '"':
                    out.append(" "); out.append(" "); i += 2; continue
                in_str = False
                out.append(" ")
            else:
                out.append(" ")
            i += 1
            continue
        if ch == '"':
            in_str = True
            out.append(" ")
            i += 1
            continue
        if ch == "'":
            # Rest of line is comment
            out.append(" " * (len(line) - i))
            break
        out.append(ch)
        i += 1
    result = "".join(out)
    # Also strip "Rem " comments at start of a logical statement.
    m = re.match(r"^(\s*)Rem\b", result, re.IGNORECASE)
    if m:
        return m.group(1) + " " * (len(result) - len(m.group(1)))
    return result

def identifiers_in_body(lines: List[str]) -> Set[str]:
    found: Set[str] = set()
    for raw in lines:
        clean = strip_comments_and_strings(raw)
        for m in IDENT.finditer(clean):
            found.add(m.group(0).lower())
    return found

# ----- Build call graph + reachability --------------------------------------

def build_graph(parsed: Dict[str, ParsedFile]) -> Tuple[Dict[str, Set[str]], Dict[str, List[Tuple[str, Routine]]]]:
    """
    Returns (edges, defs):
      edges: lowercased routine name -> set of lowercased names it references
      defs:  lowercased routine name -> list of (filename, Routine) defining it
    """
    defs: Dict[str, List[Tuple[str, Routine]]] = {}
    for fname, pf in parsed.items():
        for r in pf.routines:
            defs.setdefault(r.name.lower(), []).append((fname, r))

    known = set(defs.keys())
    edges: Dict[str, Set[str]] = {}
    for name_lc, occurrences in defs.items():
        refs: Set[str] = set()
        for _, r in occurrences:
            # Skip the def line itself when scanning for outbound refs - it
            # contains the routine's own name, which would create a self-loop
            # (harmless but noisy).
            body = r.lines[1:] if r.lines else []
            for ident in identifiers_in_body(body):
                if ident in known and ident != name_lc:
                    refs.add(ident)
        edges[name_lc] = refs
    return edges, defs

def reachable_from(roots: Set[str], edges: Dict[str, Set[str]]) -> Set[str]:
    seen: Set[str] = set()
    stack = [r for r in roots if r in edges]
    while stack:
        cur = stack.pop()
        if cur in seen:
            continue
        seen.add(cur)
        for nxt in edges.get(cur, ()):
            if nxt not in seen:
                stack.append(nxt)
    return seen

# ----- Build the output (in memory) -----------------------------------------

# How each output is written to disk, as bytes. The VBA editor on Windows requires CRLF to recognize the .cls header
# ("VERSION 1.0 CLASS" block), so every module gets CRLF regardless of the in-memory state; RoutineLog.md stays LF.
CRLF = "\r\n"
LF = "\n"


def module_bytes(text: str) -> bytes:
    """A VBA module as it is written: CRLF line ends, UTF-8 (the same bytes write_text(newline=CRLF) produced)."""
    return text.replace(LF, CRLF).encode("utf-8")


def render_trimmed(pf: ParsedFile, keep_names_lc: Set[str]) -> Tuple[str, List[Routine], List[Routine]]:
    """The trimmed module text (header, the kept routines in their original order, trailer) and the kept and dropped routines."""
    kept: List[Routine] = []
    dropped: List[Routine] = []
    parts: List[str] = list(pf.header())
    for routine in pf.routines:
        if routine.name.lower() in keep_names_lc:
            kept.append(routine)
            parts.extend(routine.lines)
        else:
            dropped.append(routine)
    parts.extend(pf.trailer())
    return "".join(parts), kept, dropped


def reachable_routines(parsed: Dict[str, ParsedFile], xml_roots: Set[str]) -> Set[str]:
    """The lower-case names of every routine to keep: reachable from the ribbon roots, the AS-IS files, or a lifecycle hook."""
    roots = {name.lower() for name in xml_roots | EXTRA_ROOTS}
    # Every routine in an AS-IS file is a root too: those files ship whole and could call anything in a TRIM file.
    asis_root_names = {routine.name.lower() for fname in ASIS_FILES for routine in parsed[fname].routines}
    edges, defs = build_graph(parsed)
    keep = reachable_from(roots | asis_root_names, edges)
    # Word invokes VBA lifecycle / auto-macro hooks without an explicit caller, so they look unreachable to a static
    # call-graph analysis: always keep them, and whatever they call.
    for name_lc in defs:
        if name_lc in LIFECYCLE_NAMES:
            keep.add(name_lc)
            keep |= reachable_from({name_lc}, edges)
    return keep


def routine_log(log_rows: List[Tuple[str, str, str, str]]) -> str:
    """RoutineLog.md: one row per routine (file, routine, KEPT/REMOVED, reason) and the kept/removed summary per file."""
    log_lines: List[str] = [
        "# aeRibbon Routine Log\n\n",
        "Generated by `py/ribbon_export_trim.py`. Re-run to refresh.\n\n",
        "| File | Routine | Decision | Reason |\n",
        "|---|---|---|---|\n",
    ]
    for fname, rname, decision, reason in sorted(log_rows, key=lambda row: (row[0], row[1].lower())):
        log_lines.append(f"| {fname} | {rname} | {decision} | {reason} |\n")
    log_lines.append("\n## Summary\n\n")
    log_lines.append("| File | Kept | Removed |\n|---|---|---|\n")
    for fname, (kept_n, drop_n) in summary_counts(log_rows).items():
        log_lines.append(f"| {fname} | {kept_n} | {drop_n} |\n")
    return "".join(log_lines)


def summary_counts(log_rows: List[Tuple[str, str, str, str]]) -> Dict[str, Tuple[int, int]]:
    """(kept, removed) per file, in the order TRIM_FILES then ASIS_FILES."""
    counts: Dict[str, Tuple[int, int]] = {fname: (0, 0) for fname in TRIM_FILES + ASIS_FILES}
    for fname, _routine, decision, _reason in log_rows:
        kept_n, drop_n = counts[fname]
        counts[fname] = (kept_n + 1, drop_n) if decision == "KEPT" else (kept_n, drop_n + 1)
    return counts


def build_outputs(src_dir: Path, out_dir: Path, log_path: Path, ribbon_xml: Path):
    """Everything the trim writes, built in memory: ({path: bytes}, the XML roots, the summary counts). Writes nothing."""
    xml_roots = extract_callback_roots(ribbon_xml)
    # Parse every file we care about (TRIM + AS-IS): the AS-IS files are in the graph too, so that routines in TRIM files
    # reached only via AS-IS callers stay alive.
    parsed: Dict[str, ParsedFile] = {}
    for fname in TRIM_FILES + ASIS_FILES:
        path = src_dir / fname
        parsed[fname] = ParsedFile(path, path.read_text(encoding="utf-8"))
    keep = reachable_routines(parsed, xml_roots)

    outputs: Dict[Path, bytes] = {}
    log_rows: List[Tuple[str, str, str, str]] = []  # (file, routine, decision, reason)
    for fname in TRIM_FILES:
        text, kept, dropped = render_trimmed(parsed[fname], keep)
        outputs[out_dir / fname] = module_bytes(text)
        for routine in kept:
            reason = ("VBA lifecycle hook (always preserved)" if routine.name.lower() in LIFECYCLE_NAMES
                      else "reachable from ribbon callbacks")
            log_rows.append((fname, routine.name, "KEPT", reason))
        log_rows.extend((fname, routine.name, "REMOVED", "not reachable from ribbon callbacks") for routine in dropped)
    for fname in ASIS_FILES:
        # Copied whole from src/ (no trim applied).
        outputs[out_dir / fname] = module_bytes((src_dir / fname).read_text(encoding="utf-8"))
        log_rows.extend((fname, routine.name, "KEPT", "AS-IS file (no trim applied)") for routine in parsed[fname].routines)
    outputs[log_path] = routine_log(log_rows).encode("utf-8")
    return outputs, xml_roots, summary_counts(log_rows)


# ----- Check or write ----------------------------------------------------------

EXIT_OK, EXIT_DRIFT = 0, 1


def changed_outputs(outputs: Dict[Path, bytes]) -> List[Path]:
    """The output paths whose file is missing or holds other bytes than the regenerated output."""
    return [path for path, data in outputs.items() if not path.is_file() or path.read_bytes() != data]


def run(check: bool, src_dir: Path = SRC_DIR, out_dir: Path = OUT_DIR, log_path: Path = LOG_PATH,
        ribbon_xml: Path = RIBBON_XML) -> int:
    """Regenerate the trimmed ribbon source. check=True writes nothing: it lists the files that would change and
    returns EXIT_DRIFT if there is any (FU-180, 2026-12-26: --check used to write and return 0)."""
    outputs, xml_roots, counts = build_outputs(src_dir, out_dir, log_path, ribbon_xml)
    if check:
        changed = changed_outputs(outputs)
        for path in changed:
            print(f"WOULD CHANGE  {path.relative_to(REPO_ROOT) if path.is_relative_to(REPO_ROOT) else path}")
        if changed:
            print(f"CHECK FAILED  {len(changed)} of {len(outputs)} file(s) differ from src/: run py/ribbon_export_trim.py, "
                  "then import the changed ribbon modules")
            return EXIT_DRIFT
        print(f"CHECK OK  {len(outputs)} file(s) match src/ (nothing written)")
        return EXIT_OK
    for path, data in outputs.items():
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
    print(f"Roots from XML: {sorted(xml_roots)}")
    print(f"Total routines kept: {sum(kept_n for kept_n, _ in counts.values())}")
    print(f"Total routines removed: {sum(drop_n for _, drop_n in counts.values())}")
    print(f"Output: {out_dir}")
    print(f"Log:    {log_path}")
    return EXIT_OK


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--check", action="store_true",
                        help="Write nothing; list each file that regeneration would change and exit 1 if there is any.")
    return run(parser.parse_args().check)


if __name__ == "__main__":
    sys.exit(main())
