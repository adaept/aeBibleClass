# Plan: Kindle first (owner decision 2026-12-05)

Status legend: ✅ done · 🟡 in progress · 🔴 blocked · ⚪ not started. Every Done item gets a commit hash and a date.

**Decision (owner, 2026-12-05).** Kindle publishing comes before print: no ISBN is needed, Amazon puts it in front of readers,
it is a step toward the app, and translations reach many languages with no print cost. The print pipeline stays valid and must
remain available, so the outputs are chosen by flags (print, kindle, epub, html, sqlite). DRY, security, no magic numbers and
readability remain the dev rules.

**What this plan builds on (measured 2026-12-05 on the US pilot 5 set, `C:/adaept/aeTest/pilot-en-us-5/out`).**

| Already there | Where | Why it matters for Kindle and the web |
|---|---|---|
| A verified export set from the docx (docx, rwb.txt, rwb.json, USFM, USX, OSIS, CSV, xlsx, PDF, manifest, SHA256SUMS, signature) | aeRWB `rwb.export` / `rwb.release` | EPUB, HTML and SQLite become more formats of the SAME set: same fingerprint `94b2c69e...`, same manifest, same sums |
| Paragraphs and the words of Jesus (`\p`, `\wj`: 656 `\wj` in Luke alone) | `usfm/*.usfm`, `usx/` | red letter and paragraphing in the EPUB and the website come from the data, not from Word styles |
| Front matter (FRT 6, INT 23 paragraphs) and back matter (BAK 21) with their own fingerprints | `usfm-front`, `usfm-back`, manifest `frontMatter` / `backMatter` | the Foreword, Introduction and Names of God appendix go into the ebook unchanged |
| A verse id per verse (`1001001` = book, chapter, verse) | `rwb.json` | the anchor of every link (EPUB, website, app) and the SQLite primary key |
| No footnotes in the scripture-only text | (count 0) | the ebook needs no pop-up notes now; the generator keeps a place for them |
| A language dimension (en-US, en-GB editions; `text/<language>/*.json`) | aeRWB | a translation adds a folder, not code; Kindle editions per language come from the same generator |
| No runtime dependencies; an own deterministic zip writer (stored and deflate) | aeRWB `zip.mjs`, `zip-format.mjs` | an EPUB is a zip whose first entry `mimetype` must be stored: no new package needed |
| Node 24 with the built-in `node:sqlite` | Windows Node v24.19.0 | the SQLite file is built with no new package |
| The release gate, the train, pilots and rehearsals | aeBibleAddin `release_gate.py`, `rwb.pilot` | a Kindle edition is gated and rehearsed like the print one |
| The web/app model: Angular 22 + Ionic 8 + Capacitor 8, Firebase Hosting, service worker | `C:/adaept/aedh` | the site and the iOS/Android apps follow it (Capacitor wraps the same web app) |

The rights field of the set is `cc0`. That one value decides several Kindle questions (section 5, item 1), so it comes first.

---

## 1. Pros, cons and suggestions (item 5)

**Pros**
- No ISBN (Amazon assigns an ASIN); no print cost, no proof copies, no page layout to fix: the Bible index and Contents page
  numbers (Tests 106/107), hyphenation and mirror margins do not apply to a reflowable ebook.
- Fast feedback: an upload is live in about 72 hours and can be updated at any time (a print run cannot).
- The same generator gives a generic EPUB for Apple Books, Kobo and Google Play Books (wider reach than Amazon alone).
- Builds the shared piece the website and the app need: one "chapter to HTML" renderer (section 3).

**Cons and risks**
- **CC0 and Amazon.** As far as I know KDP treats public-domain content as eligible for the 35 % royalty only, asks for
  public-domain books to be "differentiated", and may ask for proof of rights when the content is freely available on the web
  (it will be: rwb.txt is a free download). CC0 also lets anyone else upload the same text. *Verify the current KDP content
  guidelines before the first upload*; the owner decides whether the ebook is published as CC0 text with original front matter,
  appendix and navigation (the differentiation), or under another licence for the ebook edition.
- **KDP Select is out.** Select requires digital exclusivity; a free rwb.txt on the website and EPUBs at Apple/Kobo break it.
- **Delivery fee.** At 70 % royalty Amazon charges a delivery fee per megabyte (US: $0.15/MB, verify); a whole Bible is a few MB.
- **Less typographic control.** Readers change the font, size and margins; e-ink Kindles show red letter as grey; dark mode may
  change text colours (section 7).
- **Navigation is the product.** A reader must reach any book and chapter in two taps; Kindle has no "go to verse" box. The
  generator's book and chapter grids carry this (section 8).

**Suggestions**
1. Build ONE EPUB 3 generator with a profile flag (`kindle`, `generic`), not two tools.
2. Generate the EPUB from the verified export set, not by converting the docx again (section 8 explains why).
3. Keep one release set per edition with every format; the targets decide which formats are made and which gate rules apply.
4. First ebook = the US edition; the UK edition follows with the same code; translations come later and are content work.

---

## 2. Kindle vs EPUB for the developer (item 1a)

| | Kindle (KDP) | Generic EPUB (Apple Books, Kobo, Google Play) |
|---|---|---|
| What you upload | EPUB 3 (recommended), DOCX or KPF (Kindle Create). MOBI is no longer accepted for reflowable books | EPUB 3 |
| What the reader gets | Amazon converts the upload to its own format (KFX/AZW3); you never ship that file | the EPUB itself |
| Checking tool | Kindle Previewer 3 (Windows/Mac; shows phone, tablet and e-ink views, reports conversion problems) | `epubcheck` (W3C, Java): the store will reject a file that fails it |
| Navigation | the EPUB `nav.xhtml` becomes the Kindle table of contents; internal links work | the same `nav.xhtml` |
| CSS | a subset; no JavaScript; some properties ignored; `@media amzn-kf8` can target Kindle | broader CSS; Apple Books supports more |
| Fonts | embedding allowed, readers can override; the publisher font is an option | embedding allowed |
| Cover | separate upload (KDP recommends 2560 x 1600 px JPEG; verify) plus one in the EPUB | in the EPUB |
| Identifiers | ASIN from Amazon; no ISBN | some stores want an ISBN, some do not |

**For us:** one EPUB 3 file, checked by `epubcheck` (both) and Kindle Previewer (Kindle). The `kindle` profile differs only
in small things: Kindle-friendly CSS, no features Kindle drops, the metadata Amazon reads. The content XHTML is identical.

---

## 3. The website: RWB as HTML (item 2a)

**Approach: static, pre-rendered HTML generated by aeRWB from the export set, hosted on Firebase Hosting (as aedh is).**

- One page per chapter (1,189), one per book (66, with the chapter grid), a home page with the Bible index, the front matter
  and the Names of God appendix. URL scheme: `/genesis/1/` with verse anchors `#v1001001` (the rwb.json id), so every verse has
  a permanent link.
- Pages are plain HTML + one CSS file: readable with JavaScript off, fast, indexable by search engines, no server code.
- The SAME "chapter to XHTML" renderer makes the EPUB chapter files and the website pages (DRY); EPUB needs XHTML, which is
  valid HTML.
- The site is a new output folder `html/` in the set, with its own entry in SHA256SUMS; `rwb.verify` re-renders and compares.
- Domain: RadiantWord.app (`.app` is HTTPS-only, which Firebase Hosting provides).
- The Angular/Ionic app (aedh model) is the signed-in layer on top: tester sign-in, downloads, later bookmarks and search.
  The reading pages stay static.

---

## 4. SQLite in the app with minimal changes (item 3a)

1. **Build `rwb.sqlite` in aeRWB** from rwb.json with `node:sqlite` (built in, no package). Tables:
   - `meta(key, value)`: version, language, text fingerprint, aeRWB commit, schema version
   - `books(id, code, name, testament, position, chapters)`
   - `verses(id INTEGER PRIMARY KEY, book_id, chapter, verse, text, html)`: `id` is the rwb.json id (`1001001`); `html` holds
     the red-letter markup from USX
   - `verses_fts` (FTS5): full-text search
2. **Prove it:** a test recomputes the text fingerprint from the database and compares it with the manifest (the same proof as
   `rwb.verify`). Because a SQLite file's bytes may vary, the check is on the content, and the file goes into SHA256SUMS as made.
3. **In the app:** Capacitor with a native SQLite plugin (for example `@capacitor-community/sqlite`), the database shipped
   read-only in the app bundle; on the web, the static pages (no database needed), or `sql.js` (WASM) if search is wanted offline.
4. **Updates:** a new edition = a new database file with a new fingerprint; the app compares `meta` and replaces the file.
5. **Minimal change to the work so far:** a new format `sqlite` in `config.mjs`, one writer module, its test; no change to the
   docm, the docx export, or the other formats.

---

## 5. Web app, sign-in and downloads (items 4a, 5a)

- **Code and version control: the aedh model.** Angular + Ionic + Capacitor, Firebase Hosting with a prod target and a preview
  channel, `doc/deploy.md`, a session record in `rvw/`, tags for releases. New repository (proposed name `aeRadiantWord`).
- **Sign-in for a limited group of testers:** Firebase Authentication (Google and email link). Access is an allowlist: a custom
  claim `tester: true` set by the owner with an admin script (no self-registration grants access).
- **Downloads:**
  - `rwb.txt` (+ SHA256SUMS and the signature): public, served from Hosting, `/downloads/`.
  - docx, PDF, EPUB, USFM zip, xlsx, SQLite: Cloud Storage, rules `allow read: if request.auth.token.tester == true;`, writes
    closed (aedh's `storage.rules` already starts from deny-all).
- **Security:** CSP as in aeBibleAddin (report-only first, then enforced), no third-party scripts, Dependabot on, the same
  release gate idea (a site deploy only from a tag).

---

## 6. iOS and Android apps: steps and costs (item 6a)

| Step | Tool | Cost (verify current prices) |
|---|---|---|
| Web app (section 5) | Angular + Ionic | development time only |
| Wrap as native apps | Capacitor (aedh already uses it) | free |
| Android build | Android Studio (Windows) | free |
| Google Play account | Play Console | $25 once |
| Android testing | internal testing track (up to 100 testers); a NEW personal account must run a closed test (about 12 testers for 14 days) before production | free |
| iOS build | Xcode, needs a Mac (or a cloud Mac build service, paid per month or minute) | Mac hardware, or a cloud service |
| Apple developer account | Apple Developer Program | $99 per year |
| iOS testing | TestFlight | free |
| Store review risk | Apple rejects apps that are "just a website" (guideline 4.2): offline reading (SQLite), search and bookmarks answer that | development time |
| Hosting | Firebase Spark (free) for testers; Blaze (pay as you go) when Cloud Functions or larger traffic are needed | $0 to a few $ per month at tester scale |
| Domain | RadiantWord.app | about $15 to $20 per year |

**Development estimate (after the website):** 3 to 6 weeks of sessions to TestFlight and Play internal testing. The main cost
is development time and the Mac question for iOS.

---

## 7. Colour on Kindle (item 7a)

- **Kindle Colorsoft** (colour e-ink, 2024) and the Kindle apps on phones, tablets and Fire show CSS colour: red letter works.
- **Black-and-white Kindles** show red as grey. The text must read correctly without colour: red letter is a bonus, never the
  only signal.
- **Dark mode** may override text colours. Use a red that keeps contrast on white and on black; test both in Kindle Previewer.
- **Alternatives with colour:** Apple Books (iPhone, iPad, Mac), Google Play Books, Kobo Libra Colour (colour e-ink), the
  website, and our own app (full control).

---

## 8. Automating docx to Kindle/EPUB with working links (item 8a)

**Recommendation: do not convert the docx a second time. Generate the EPUB from the export set the docx already produced.**

Why: the docx is already turned into verified data by `rwb.export` (fingerprint, verse count, front/back matter fingerprints,
`rwb.verify` byte-for-byte). A second converter (Pandoc, Calibre, Kindle Create) would read the Word layout again and could
silently differ; its links would depend on Word bookmarks and heading styles. Generating from the set means the EPUB is
covered by the same fingerprint chain and the same SHA256SUMS, and the links are made by code, so they cannot break.

**Pipeline (all in aeRWB, Node, no new package):**
1. `rwb.export --targets kindle` (or `epub`) on `RadiantWordBible.docx`: the set as today, plus `rwb-kindle.epub` and/or `rwb.epub`.
2. The generator reads `usfm-front`, `usx/` (paragraphs, red letter), `usfm-back` and the manifest:
   - `mimetype` (stored, first), `META-INF/container.xml`, `content.opf` (metadata, manifest, spine), `nav.xhtml`, CSS, cover
   - front matter files; a Bible index page (66 books, linked, no page numbers)
   - one XHTML per book (split a long book into parts if a file is too large for Kindle): a chapter grid at the top linking to
     `#c1`, `#c2`...; every chapter heading links back to its book's grid; verse anchors `id="v1001001"`
   - the Names of God appendix
3. Checks (a new pass in the export, and a gate rule for the kindle target): `epubcheck` exit 0; every internal link resolves
   (our own check, no tool needed); the text read back from the EPUB gives the same fingerprint; Kindle Previewer converts with
   no errors (batch mode, to be confirmed on this machine; otherwise an owner step with a checklist).
4. **Later the docm:** nothing changes. The docm already makes the docx (`basBibleOnlyExport`), and the docx makes the set.
   RT-118 (docm text compared with the docx) then closes the first link of the chain for every target, print and Kindle alike.

**Flags (item 6 of the decision):** `--targets print,kindle,epub,html,sqlite` (default: all). The manifest records the
targets; the gate applies the rules of each target: `pageSetup`, PDF fonts and the ISBN placeholder (`GATE.G9`) for `print`;
epubcheck and links for `kindle`/`epub`; and so on. The names live in one table in `config.mjs` (no magic strings).

---

## 9. Fitting into the current state (item 9a)

| Current item | Effect of Kindle first |
|---|---|
| Release train (134 of 162, 91 %), pilots 5 (US) and 4 (UK) green | unchanged; the Kindle work is a new carriage, not a rewrite |
| ISBN (`GATE.G9`), RT-31 (second Windows user), NOTICE (`GATE.G8`) | stay for print; not needed for the first Kindle edition (the NOTICE content still goes into the ebook's front matter) |
| RT-125 (no pilot wording in a release) | built 2026-12-05 (aeRWB, uncommitted); applies to every target, so it covers the ebook notes too |
| RT-129 (gate and `pageSetup`) | ✅ 2026-12-05; `pageSetup` becomes a print-target rule |
| RT-118 (docm text vs docx) | moves up: the first link for all targets |
| RT-152, RT-141 follow-up | unchanged, after the first Kindle upload |
| Tests 105 to 107 (back matter, index and Contents page numbers) | print only; the EPUB's index is generated links |
| Divine names, formal voice, quote rules (VBA and JS) | unchanged: they test the text, which every target shares |

Dev/test cycle stays: docm → docx (Word) → `rwb.export` → checks → pilot → owner yes → publish.
A Kindle pilot = the EPUB built and read in Kindle Previewer and on a phone's Kindle app (no public upload).

---

## 10. Kindle track: tasks and time (item 10a)

Estimates are in working sessions at the pace of the release train, not calendar promises.

| ID | Task | Who | Estimate | Depends on |
|---|---|---|---|---|
| K-1 | Decisions: rights for the ebook (CC0 or not, section 1), title and subtitle, price, territories, KDP account and tax interview | owner | 1 to 2 days elapsed | - |
| K-2 | Targets in the export: `--targets`, the format table, manifest `targets`, gate rules per target (pageSetup, PDF fonts, G9 print-only); tests | Claude | 1 to 2 sessions | - |
| K-3 | EPUB 3 generator (shared XHTML renderer, nav, OPF, front/back matter, chapter grids, red letter, verse anchors) with tests and a mutation test per link kind | Claude | 3 to 5 sessions | K-2 |
| K-4 | Checks: link resolver, fingerprint read back from the EPUB, `epubcheck` (Java, installed in WSL, pinned) | Claude | 1 to 2 sessions | K-3 |
| K-5 | Cover (JPEG for KDP and the EPUB) | owner / designer | in parallel | K-1 |
| K-6 | Kindle pilot: Kindle Previewer (phone, tablet, e-ink, dark mode), a real phone's Kindle app; fix findings | owner + Claude | 1 to 2 sessions | K-4, K-5 |
| K-7 | KDP upload (draft, preview, publish); about 72 h review; record the ASIN in the ledger | owner | 3 to 5 days elapsed | K-6 |
| K-8 | Generic EPUB to Apple Books / Kobo / Google (optional, same file family) | owner | after K-7 | K-7 |

**Total to the first Kindle submission: about 2 weeks of sessions, 3 weeks with buffer, if K-1 is decided early.**
After it: the website (1 to 2 weeks), tester sign-in and restricted downloads (about 1 week), SQLite (2 to 3 sessions),
the apps (3 to 6 weeks).

---

## 11. Open questions for the owner

1. **Rights of the ebook:** keep CC0 (35 % royalty likely, anyone may republish) or another licence for the ebook edition?
2. **Price** and whether a free edition exists anywhere else (affects KDP's pricing rules).
3. **Cover:** who designs it?
4. **Which edition first:** US only, or US and UK together?
5. **Website name and repository:** RadiantWord.app; repository name (proposed `aeRadiantWord`).
