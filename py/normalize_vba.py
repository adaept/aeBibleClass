import re
import sys
from pathlib import Path

# =============================================================================
# VBA Casing Normalizer
# Fixes identifier casing that Word VBA IDE corrupts due to missing globals,
# and collapses runs of trailing blank lines at EOF (VBE export/import round
# trips can silently grow a module by one blank line per cycle - see
# ImportThisDocumentFile's vbCrLf-terminator fix, 2026-09-14 - and manual
# edits in the VBE can add more; this caps it rather than chasing every
# source, matching the majority of files in src/ which already end in
# exactly one trailing blank line).
# The casing rules apply to CODE only (2026-11-12): comments and string literals are left alone, because the VBE never
# changes them, so a word such as "note" in a comment or "result" in a message stays as written. Without that the
# rules rewrote prose (a comment said "any note" and came back "any Note").
# Run after export to src/ before committing.
# =============================================================================

# Each entry: (pattern, replacement, description)
# Patterns use word boundaries and are case-insensitive.
# Order matters — more specific patterns should come first.
NORMALIZATIONS = [
    (r'(?i)\bisEmpty\b',        'IsEmpty',          'IsEmpty built-in function casing'),
    (r'(?i)\bShell\b',          'Shell',            'Shell built-in function casing'),
    (r'(?i)\bspace\(',          'Space(',           'Space( built-in function casing (issue #616)'),
    (r'(?i)\.Range\b',          '.Range',           '.Range property on Word Paragraph/Selection/Section'),
    (r'(?i)\bRange(?=:=)',      'Range',            'Range named argument in VBA method calls (Fields.Add, Bookmarks.Add, etc.)'),
    (r'(?i)\.content\b',        '.Content',         '.Content property on Word.Document (canonical uppercase C)'),
    (r'(?i)\.Paragraphs\b',     '.Paragraphs',      '.Paragraphs collection property on Document/Range'),
    (r'(?i)\.PageSetup\b',      '.PageSetup',       '.PageSetup property on Section/Document'),
    (r'(?i)\.TopMargin\b',      '.TopMargin',       '.TopMargin property on PageSetup'),
    (r'(?i)\.BottomMargin\b',   '.BottomMargin',    '.BottomMargin property on PageSetup'),
    (r'(?i)\.PageHeight\b',     '.PageHeight',      '.PageHeight property on PageSetup'),
    (r'(?i)\.Orientation\b',    '.Orientation',     '.Orientation property on PageSetup'),
    (r'(?i)\bmid\$?\(',         'Mid$(',            'Mid$( string function — normalizes Mid( to Mid$( and fixes casing'),
    (r'(?i)\bhex(\$?)\(',       r'Hex\1(',          'Hex( and Hex$( built-in functions — case-preserve optional $ marker, fix Hex casing'),
    (r'(?i)\.Path\b',           '.Path',            '.Path property on Document/FileSystemObject'),
    (r'(?i)\.Item\b',           '.Item',            '.Item method on Collection'),
    (r'(?i)\bCount(?=:=)',      'Count',            'Count named argument in VBA method calls (e.g. MoveDown Count:=)'),
    (r'(?i)\.Count\b',          '.Count',           '.Count property on Collection/object'),
    (r'(?i)\bCount\b',          'Count',            'Count standalone variable/identifier casing'),
    (r'(?i)\.Font\b',           '.Font',            '.Font property on Range/Style/object'),
    (r'(?i)\.Color\b',          '.Color',           '.Color property on Font/Style/object (Font.Color access)'),
    (r'(?i)\.Keys\b',           '.Keys',            '.Keys property on Dictionary/object'),
    (r'(?i)\.Text\b',           '.Text',            '.Text property on Range/Field/object'),
    (r'(?i)\.Code\b',           '.Code',            '.Code property on Field object'),
    (r'(?i)\.Field\b',          '.Field',           '.Field property / type member (Word.Field, Range.Field) — preserve uppercase F'),
    (r'(?i)\.Hidden\b',         '.Hidden',          '.Hidden property on Style/Font (VBE auto-demotes to .hidden)'),
    (r'(?i)\.BaseStyle\b',      '.BaseStyle',       '.BaseStyle property on Style (VBE auto-demotes to .baseStyle)'),
    (r'(?i)\.InUse\b',          '.InUse',           '.InUse property on Style (VBE auto-demotes to .inUse when a same-named local exists or lingers in the name table)'),
    (r'(?i)\.Saved\b',          '.Saved',           '.Saved property on Document (VBE auto-demotes to .saved while a local variable named saved exists in any module; basDocmHygiene did this 2026-11-10 and flipped aeRibbonClass.cls)'),
    (r'(?i)\.Name\b',           '.Name',            '.Name property on VBProject/Style/Document/object'),
    (r'(?i)\.Style\b',          '.Style',           '.Style property on Paragraph/Range/Find/object (VBE auto-demotes to .style; added 2026-11-12, RT-24)'),
    (r'(?i)\.Exec\b',           '.Exec',            '.Exec method on WScript.Shell (late bound, so the VBE re-cases it project-wide to the last spelling typed; added 2026-11-12, RT-40 ExportPreflight turned wsh.exec into wsh.Exec in basTEST_aeBibleClass)'),
    (r'(?i)\bStoryType\b',      'StoryType',        'StoryType (Selection.StoryType, Range.StoryType): the VBE re-cased it project-wide to storyType after a parameter of that name (RT-146a, 2026-11-28; the parameter is renamed)'),
    (r'(?i)\bWhat(?=:=)',       'What',             'What named argument (Selection.GoTo What:=): the VBE re-cased it to what:= after a parameter named what (RT-146a, 2026-11-28; the parameter is renamed)'),
    (r'(?i)\bAs\s+(?:Word\.)?Range\b',      'As Word.Range',      'As Word.Range type declaration'),
    (r'(?i)\bAs\s+(?:Word\.)?Field\b',      'As Word.Field',      'As Word.Field type declaration'),
    (r'(?i)\bAs\s+(?:Word\.)?Paragraph\b',  'As Word.Paragraph',  'As Word.Paragraph type declaration'),
    (r'(?i)\bAs\s+(?:Word\.)?Paragraphs\b', 'As Word.Paragraphs', 'As Word.Paragraphs type declaration'),
    (r'(?i)\bAs\s+(?:Word\.)?Section\b',    'As Word.Section',    'As Word.Section type declaration'),
    (r'(?i)\bAs\s+(?:Word\.)?Style\b',      'As Word.Style',      'As Word.Style type declaration — added 2026-04-22'),
    (r'(?i)\bAs\s+PageSetup\b',             'As PageSetup',       'As PageSetup type declaration'),
    (r'(?i)\bnote\b',                       'Note',               'Note loop variable (Footnote collection iteration)'),
    (r'(?i)\bresult\b',                     'Result',             'Result loop variable (Result collection iteration)'),
    (r'(?i)\bitems\b',                      'Items',              'Items variable casing (Collection iteration)'),
    # --- Long-process framework identifiers (added 2026-04-09) ---
    (r'(?i)\bStyleName\b',                  'StyleName',          'StyleName property on aeUpdateCharStyleClass'),
    (r'(?i)\bBatchSize\b',                  'BatchSize',          'BatchSize property on aeLongProcessClass'),
    (r'(?i)\bPauseMs\b',                    'PauseMs',            'PauseMs property on aeLongProcessClass'),
    (r'(?i)\bTaskName\b',                   'TaskName',           'TaskName property on IaeLongProcessClass'),
    (r'(?i)\bItemCount\b',                  'ItemCount',          'ItemCount property on IaeLongProcessClass'),
    (r'(?i)\bExecuteItem\b',                'ExecuteItem',        'ExecuteItem method on IaeLongProcessClass'),
    (r'(?i)\bStartOrResume\b',              'StartOrResume',      'StartOrResume entry point in basLongProcess'),
    (r'(?i)\bStopTask\b',                   'StopTask',           'StopTask entry point in basLongProcess / aeLongProcessClass'),
    (r'(?i)\bResetTask\b',                  'ResetTask',          'ResetTask entry point in basLongProcess / aeLongProcessClass'),
    (r'(?i)\bLog_Init\b',                   'Log_Init',           'Log_Init method on aeLoggerClass'),
    (r'(?i)\bLog_Write\b',                  'Log_Write',          'Log_Write method on aeLoggerClass'),
    (r'(?i)\bLog_Close\b',                  'Log_Close',          'Log_Close method on aeLoggerClass'),
    (r'(?i)\bLog_UnicodeDetail\b',          'Log_UnicodeDetail',  'Log_UnicodeDetail method on aeLoggerClass'),
    (r'(?i)\bSetLogger\b',                  'SetLogger',          'SetLogger method on aeAssertClass'),
    # --- GoButton and SBL status identifiers (added 2026-04-18) ---
    (r'(?i)\bToSBLShortForm\b',             'ToSBLShortForm',     'ToSBLShortForm method on aeBibleCitationClass'),
    (r'(?i)\bUpdateStatusBar\b',            'UpdateStatusBar',    'UpdateStatusBar method on aeRibbonClass'),
    (r'(?i)\bUpdateStatusBarDeferred\b',    'UpdateStatusBarDeferred', 'UpdateStatusBarDeferred in basRibbonDeferred'),
    (r'(?i)\bGetGoEnabled\b',               'GetGoEnabled',       'GetGoEnabled callback in basBibleRibbonSetup / method on aeRibbonClass'),
    (r'(?i)\bOnGoClick\b',                  'OnGoClick',          'OnGoClick callback in basBibleRibbonSetup / method on aeRibbonClass'),
    (r'(?i)\bFocusBookDeferred\b',          'FocusBookDeferred',  'FocusBookDeferred in basRibbonDeferred (Bug #597)'),
    # --- Ribbon keyboard navigation identifiers (added 2026-04-13) ---
    (r'(?i)\bGetPrevBkEnabled\b',           'GetPrevBkEnabled',   'GetPrevBkEnabled method on aeRibbonClass'),
    (r'(?i)\bGetNextBkEnabled\b',           'GetNextBkEnabled',   'GetNextBkEnabled method on aeRibbonClass'),
    (r'(?i)\bKT_BOOK\b',                    'KT_BOOK',            'KT_BOOK keytip constant in basUIStrings'),
    (r'(?i)\bKT_CHAPTER\b',                 'KT_CHAPTER',         'KT_CHAPTER keytip constant in basUIStrings'),
    (r'(?i)\bKT_VERSE\b',                   'KT_VERSE',           'KT_VERSE keytip constant in basUIStrings'),
    (r'(?i)\bKT_PREV_BOOK\b',               'KT_PREV_BOOK',       'KT_PREV_BOOK keytip constant in basUIStrings'),
    (r'(?i)\bKT_NEXT_BOOK\b',               'KT_NEXT_BOOK',       'KT_NEXT_BOOK keytip constant in basUIStrings'),
    (r'(?i)\bKT_PREV_CHAPTER\b',            'KT_PREV_CHAPTER',    'KT_PREV_CHAPTER keytip constant in basUIStrings'),
    (r'(?i)\bKT_NEXT_CHAPTER\b',            'KT_NEXT_CHAPTER',    'KT_NEXT_CHAPTER keytip constant in basUIStrings'),
    (r'(?i)\bKT_PREV_VERSE\b',              'KT_PREV_VERSE',      'KT_PREV_VERSE keytip constant in basUIStrings'),
    (r'(?i)\bKT_NEXT_VERSE\b',              'KT_NEXT_VERSE',      'KT_NEXT_VERSE keytip constant in basUIStrings'),
    (r'(?i)\bKT_GO\b',                      'KT_GO',               'KT_GO keytip constant in basUIStrings'),
    (r'(?i)\bKT_SEARCH\b',                  'KT_SEARCH',           'KT_SEARCH keytip constant in basUIStrings'),
    (r'(?i)\bKT_ABOUT\b',                   'KT_ABOUT',            'KT_ABOUT keytip constant in basUIStrings'),
    # --- basUIStrings status bar constants and FormatMsg (added 2026-04-19) ---
    (r'(?i)\bFormatMsg\b',                  'FormatMsg',           'FormatMsg helper in basUIStrings'),
    (r'(?i)\bSB_NAVIGATING\b',              'SB_NAVIGATING',       'SB_NAVIGATING status bar constant in basUIStrings'),
    (r'(?i)\bSB_WARM_CACHE\b',              'SB_WARM_CACHE',       'SB_WARM_CACHE status bar constant in basUIStrings'),
    (r'(?i)\bSB_INVALID_BOOK\b',            'SB_INVALID_BOOK',     'SB_INVALID_BOOK status bar constant in basUIStrings'),
    (r'(?i)\bSB_INVALID_CHAPTER\b',         'SB_INVALID_CHAPTER',  'SB_INVALID_CHAPTER status bar constant in basUIStrings'),
    (r'(?i)\bSB_INVALID_VERSE\b',           'SB_INVALID_VERSE',    'SB_INVALID_VERSE status bar constant in basUIStrings'),
    (r'(?i)\bSB_ALREADY_FIRST_BOOK\b',      'SB_ALREADY_FIRST_BOOK',    'SB_ALREADY_FIRST_BOOK status bar constant in basUIStrings'),
    (r'(?i)\bSB_ALREADY_LAST_BOOK\b',       'SB_ALREADY_LAST_BOOK',     'SB_ALREADY_LAST_BOOK status bar constant in basUIStrings'),
    (r'(?i)\bSB_ALREADY_FIRST_CHAPTER\b',   'SB_ALREADY_FIRST_CHAPTER', 'SB_ALREADY_FIRST_CHAPTER status bar constant in basUIStrings'),
    (r'(?i)\bSB_ALREADY_LAST_CHAPTER\b',    'SB_ALREADY_LAST_CHAPTER',  'SB_ALREADY_LAST_CHAPTER status bar constant in basUIStrings'),
    (r'(?i)\bSB_ALREADY_FIRST_VERSE\b',     'SB_ALREADY_FIRST_VERSE',   'SB_ALREADY_FIRST_VERSE status bar constant in basUIStrings'),
    (r'(?i)\bSB_ALREADY_LAST_VERSE\b',      'SB_ALREADY_LAST_VERSE',    'SB_ALREADY_LAST_VERSE status bar constant in basUIStrings'),
    # --- RowCharCountSurvey loop labels (added 2026-05-08) ---
    (r'(?i)\bNextChar\b',                   'NextChar',            'NextChar loop label in RowCharCountSurvey_SinglePage'),
    (r'(?i)\bNextPara\b',                   'NextPara',            'NextPara loop label in RowCharCountSurvey_SinglePage'),
    (r'(?i)\bNextLine\b',                   'NextLine',            'NextLine loop label in BuildRowCharCountHistogram'),
    # --- aeRibbonClass WindowSelectionChange diagnostic (added 2026-09-14) ---
    (r'(?i)\bSel\b',                        'Sel',                 'Sel variable/parameter casing (Selection-typed locals in Module1, basTEST_aeBibleTools; WindowSelectionChange(ByVal Sel As Selection) in aeRibbonClass)'),
    # --- ThisDocument oWordApp_DocumentBeforeSave hookup (added 2026-09-21) ---
    (r'(?i)\bdoc\b',                        'Doc',                 'doc variable/parameter casing (project-wide lowercase "doc" locals recorrected to "Doc" after ThisDocument.oWordApp_DocumentBeforeSave(ByVal Doc As Document, ...) introduced that casing as canonical)'),
]

EXTENSIONS = {'.bas', '.cls', '.frm'}
REM_LINE = re.compile(r'\s*Rem\b', re.IGNORECASE)  # a line that starts with Rem is all comment

def trim_trailing_blank_lines(text: str) -> tuple[str, int]:
    """Collapse a run of 2+ trailing blank lines at EOF down to exactly one.
    Works for either \\n or \\r\\n line endings. Returns (new_text, count of
    blank lines removed); count is 0 if there was nothing to collapse."""
    match = re.search(r'(\r?\n)((?:[ \t]*\r?\n)+)\Z', text)
    if not match:
        return text, 0
    blank_line_count = match.group(2).count('\n')
    if blank_line_count <= 1:
        return text, 0
    new_text = text[:match.start()] + match.group(1) * 2
    return new_text, blank_line_count - 1


def code_spans(line: str) -> list[tuple[int, int]]:
    """The [start, end) spans of one line that are CODE: outside string literals ("" is an escaped quote) and before the
    first apostrophe that is not inside a string (a comment). A line that starts with Rem is all comment."""
    if REM_LINE.match(line):
        return []
    spans = []
    start = 0
    in_string = False
    i = 0
    while i < len(line):
        ch = line[i]
        if in_string:
            if ch == '"':
                if line[i + 1:i + 2] == '"':
                    i += 1
                else:
                    in_string = False
                    start = i + 1
        elif ch == '"':
            if i > start:
                spans.append((start, i))
            in_string = True
        elif ch == "'":
            if i > start:
                spans.append((start, i))
            return spans
        i += 1
    if not in_string and len(line) > start:
        spans.append((start, len(line)))
    return spans


def normalize_code(text: str, pattern: str, replacement: str) -> tuple[str, int]:
    """Apply one rule to the code parts of every line; returns the new text and the number of replacements."""
    out = []
    count = 0
    for line in text.splitlines(keepends=True):
        if "'" not in line and '"' not in line and not REM_LINE.match(line):
            new, n = re.subn(pattern, replacement, line, flags=re.IGNORECASE)
            out.append(new)
            count += n
            continue
        pieces = []
        last = 0
        for start, end in code_spans(line):
            new, n = re.subn(pattern, replacement, line[start:end], flags=re.IGNORECASE)
            pieces.append(line[last:start])
            pieces.append(new)
            last = end
            count += n
        pieces.append(line[last:])
        out.append("".join(pieces))
    return "".join(out), count


def non_ascii_lines(path: Path, shown: int = 5) -> tuple[int, list[str]]:
    """RT-166: the number of non-ASCII bytes of a file and the first lines that hold one (VBA source must be ASCII: use
    ChrW(<named constant>) in code and plain ASCII in comments; tools/check-ascii.mjs refuses a commit that adds one)."""
    data = path.read_bytes()
    count = sum(1 for byte in data if byte > 0x7F)
    lines = [f'line {number}' for number, line in enumerate(data.split(b'\n'), 1) if any(byte > 0x7F for byte in line)]
    return count, lines[:shown]


def normalize_file(path: Path) -> tuple[int, list[str]]:
    """Normalize a single file. Returns (change_count, list_of_change_descriptions)."""
    # RT-166 (2026-12-05): byte-preserving. Word exports modules in the ANSI code page, where a curly quote is one byte (0x93);
    # reading that as UTF-8 with errors='replace' turned it into U+FFFD and the write-back made the damage permanent. Latin-1 maps
    # every byte to one character, so the casing rules (ASCII patterns) work unchanged and no byte is ever replaced.
    with open(path, 'r', encoding='latin-1', newline='') as f:
        original = f.read()
    result = original
    changes = []

    for pattern, replacement, description in NORMALIZATIONS:
        normalized, count = normalize_code(result, pattern, replacement)
        if normalized != result:
            changes.append(f'  {description}: {count} replacement(s)')
            result = normalized

    result, blank_lines_removed = trim_trailing_blank_lines(result)
    if blank_lines_removed > 0:
        changes.append(f'  Trailing blank lines at EOF: collapsed {blank_lines_removed + 1} -> 1')

    if result != original:
        with open(path, 'w', encoding='latin-1', newline='') as f:
            f.write(result)

    return len(changes), changes


def normalize_folder(src_folder: Path) -> None:
    print(f'Normalizing VBA source files in: {src_folder}')
    print('-' * 60)

    total_files = 0
    total_changed = 0
    warnings = []

    for path in sorted(src_folder.rglob('*')):
        if path.suffix.lower() not in EXTENSIONS:
            continue

        total_files += 1
        change_count, changes = normalize_file(path)

        if changes:
            total_changed += 1
            print(f'CHANGED  {path.name}')
            for c in changes:
                print(c)
        else:
            print(f'ok       {path.name}')
        count, lines = non_ascii_lines(path)
        if count:
            warning = f'WARNING  {path.name}: {count} non-ASCII byte(s) ({", ".join(lines)}); kept as they are (RT-166)'
            warnings.append(warning)
            print(warning)

    print('-' * 60)
    # The warnings again at the end (owner 2026-12-06): in the per-file list above they scroll away unseen.
    for warning in warnings:
        print(warning)
    print(f'Done. {total_changed} of {total_files} files updated. Warnings: {len(warnings)}'
          + (' - see the WARNING lines above.' if warnings else '.'))


if __name__ == '__main__':
    # Default to ./src relative to this script, or pass a path as argument
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / 'src'

    if not folder.exists():
        print(f'ERROR: Folder not found: {folder}')
        sys.exit(1)

    normalize_folder(folder)