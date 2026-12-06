#!/usr/bin/env python3
"""K-12 step 2 (2026-12-06): verify the divine-name styling of a SAVED docm against the docm before it, outside Word.

    python3 verify_divine_name_styling.py <before.docm> <after.docm> <divine-name-lord-edits.tsv>

Reads word/document.xml and word/styles.xml of both files and checks, character by character:
  1. the same paragraphs (count, paragraph style, text);
  2. every character keeps its run properties except the character style, and a character style changes ONLY from none (Default
     Paragraph Font) to DivineName, or from EmphasisBlack to DivineNameEmphasis;
  3. every changed stretch reads "Lord" (soft hyphens left out);
  4. the changed stretches are exactly the places of the edit list: book (Heading 1), chapter and verse (the marker character styles),
     the n-th whole word "Lord" of the verse text, counted as aeRWB divine-name-lord.mjs counts it; none missing, none extra;
  5. no DivineName or DivineNameEmphasis run anywhere else.
Prints PASS or FAIL with the details; exit code 0 only on PASS. Read-only.
"""
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
DIVINE = 'DivineName'
DIVINE_EMPH = 'DivineNameEmphasis'
EMPHASIS = 'EmphasisBlack'
ALLOWED_CHANGES = {(None, DIVINE), (EMPHASIS, DIVINE_EMPH)}
CHAPTER_MARKER = 'Chapter Verse marker'
VERSE_MARKER = 'Verse marker'
VERSE_STYLE = 'VerseText'
BOOK_STYLE = 'heading 1'          # the built-in name of Heading 1 in styles.xml
SOFT_HYPHEN = '­'
FOOTNOTE_MARK = '\u0002'
NNBSP = ' '
LORD = re.compile(r'\bLord\b')
BOOK_ALIASES = {'PSALM': 'PSALMS'}
MAX_LISTED = 20


def style_names(z):
    root = ET.fromstring(z.read('word/styles.xml'))
    names = {}
    for st in root.iter(W + 'style'):
        name = st.find(W + 'name')
        names[st.get(W + 'styleId')] = name.get(W + 'val') if name is not None else st.get(W + 'styleId')
    return names


def run_props(r, names):
    """(character style name or None, the other run properties as canonical text)."""
    rpr = r.find(W + 'rPr')
    if rpr is None:
        return None, ''
    style = None
    other = []
    for child in rpr:
        if child.tag == W + 'rStyle':
            style = names.get(child.get(W + 'val'), child.get(W + 'val'))
        elif child.tag == W + 'rPrChange':
            other.append('rPrChange')
        else:
            attrs = sorted((k, v) for k, v in child.attrib.items() if 'rsid' not in k)
            other.append(child.tag.replace(W, '') + str(attrs))
    if style == 'Default Paragraph Font':
        style = None
    return style, '|'.join(sorted(other))


def paragraphs(path):
    """Every w:p of the main body in document order: (paragraph style, text, [char style], [other props])."""
    with zipfile.ZipFile(path) as z:
        names = style_names(z)
        root = ET.fromstring(z.read('word/document.xml'))
    out = []
    for p in root.find(W + 'body').iter(W + 'p'):
        ppr = p.find(W + 'pPr')
        pstyle = None
        if ppr is not None and ppr.find(W + 'pStyle') is not None:
            pstyle = names.get(ppr.find(W + 'pStyle').get(W + 'val'))
        text, cstyles, props = [], [], []
        for r in p.iter(W + 'r'):
            style, other = run_props(r, names)
            for child in r:
                piece = ''
                if child.tag == W + 't':
                    piece = child.text or ''
                elif child.tag == W + 'tab':
                    piece = '\t'
                elif child.tag == W + 'softHyphen':
                    piece = SOFT_HYPHEN
                elif child.tag == W + 'noBreakHyphen':
                    piece = '‑'
                elif child.tag in (W + 'br', W + 'cr'):
                    piece = '\n'
                elif child.tag in (W + 'footnoteReference', W + 'endnoteReference'):
                    piece = FOOTNOTE_MARK
                elif child.tag == W + 'sym':
                    piece = '￼'
                for ch in piece:
                    text.append(ch)
                    cstyles.append(style)
                    props.append(other)
        out.append((pstyle, ''.join(text), cstyles, props))
    return out


def verse_ref(book, text, cstyles):
    """('GENESIS', '27', '20', index where the verse text starts) or None. The U+202F after the verse digits is in the verse
    marker style too, so only the digits are taken."""
    ch, vs, i = '', '', 0
    while i < len(text) and cstyles[i] == CHAPTER_MARKER and text[i].isdigit():
        ch += text[i]
        i += 1
    while i < len(text) and cstyles[i] == VERSE_MARKER and text[i].isdigit():
        vs += text[i]
        i += 1
    if not ch.isdigit() or not vs.isdigit():
        return None
    while i < len(text) and text[i] in (NNBSP, ' '):
        i += 1
    return book, ch, vs, i


def load_list(path):
    want = set()
    with open(path, encoding='utf-8') as f:
        for line in f.read().splitlines()[1:]:
            if not line:
                continue
            ref, nth, _ = line.split('\t')
            book, cv = ref.rsplit(' ', 1)
            ch, vs = cv.split(':')
            book = BOOK_ALIASES.get(book.upper(), book.upper())
            want.add((book, ch, vs, int(nth)))
    return want


def main(before_path, after_path, list_path):
    problems = []
    before = paragraphs(before_path)
    after = paragraphs(after_path)
    if len(before) != len(after):
        print(f'FAIL: paragraph count {len(before)} -> {len(after)}')
        return 1
    found = set()
    n_plain = n_emph = 0
    book = None
    for k, (b, a) in enumerate(zip(before, after)):
        if a[0] and a[0].lower() == BOOK_STYLE:
            book = a[1].strip().upper()
        if b[0] != a[0] or b[1] != a[1]:
            problems.append(f'paragraph {k}: style or text changed ({b[0]} -> {a[0]})')
            continue
        text, bst, ast = a[1], b[2], a[2]
        if b[3] != a[3]:
            problems.append(f'paragraph {k}: run properties other than the character style changed')
        spans = []
        i = 0
        while i < len(text):
            if bst[i] != ast[i]:
                if (bst[i], ast[i]) not in ALLOWED_CHANGES:
                    problems.append(f'paragraph {k} char {i}: character style {bst[i]} -> {ast[i]} not allowed')
                j = i
                while j < len(text) and bst[j] != ast[j]:
                    j += 1
                spans.append((i, j, ast[i]))
                i = j
            else:
                if ast[i] in (DIVINE, DIVINE_EMPH):
                    problems.append(f'paragraph {k} char {i}: {ast[i]} was there before')
                i += 1
        if not spans:
            continue
        ref = verse_ref(book, text, ast) if a[0] == VERSE_STYLE else None
        if ref is None:
            problems.append(f'paragraph {k}: styled outside a verse')
            continue
        start = ref[3]
        clean, cmap = '', []
        for pos in range(start, len(text)):
            if text[pos] not in (SOFT_HYPHEN, FOOTNOTE_MARK):
                clean += text[pos]
                cmap.append(pos)
        lords = [(cmap[m.start()], cmap[m.end() - 1] + 1) for m in LORD.finditer(clean)]
        for s, e, style in spans:
            if text[s:e].replace(SOFT_HYPHEN, '') != 'Lord':
                problems.append(f'{ref[:3]}: styled text {text[s:e]!r} is not Lord')
                continue
            if (s, e) not in lords:
                problems.append(f'{ref[:3]}: styled Lord at {s} is not a whole word Lord of the verse')
                continue
            found.add((ref[0], ref[1], ref[2], lords.index((s, e)) + 1))
            if style == DIVINE:
                n_plain += 1
            else:
                n_emph += 1
    want = load_list(list_path)
    missing = sorted(want - found)
    extra = sorted(found - want)
    for m in missing[:MAX_LISTED]:
        problems.append(f'listed but not styled: {m}')
    for x in extra[:MAX_LISTED]:
        problems.append(f'styled but not listed: {x}')
    print(f'paragraphs {len(after)} | listed {len(want)} | styled {len(found)} ({DIVINE} {n_plain}, {DIVINE_EMPH} {n_emph}) | '
          f'missing {len(missing)} | extra {len(extra)} | problems {len(problems)}')
    for line in problems[:MAX_LISTED]:
        print('  ' + line)
    print('PASS' if not problems else 'FAIL')
    return 0 if not problems else 1


if __name__ == '__main__':
    if len(sys.argv) != 4:
        print(__doc__)
        sys.exit(2)
    sys.exit(main(*sys.argv[1:]))
