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

---

## 12. Owner task list and answers (2026-12-05, later)

Owner's list (the owner's side), with Claude's check of each point:

| # | Owner task | Check |
|---|---|---|
| O-1 | Check with Amazon (KDP) support; the website can get its own email address if needed | ✅ agreed; draft message in section 13. An address on the site's domain helps show that the publisher and the free-text site are the same party |
| O-2 | Tell them a new DPSB version is in preparation using this text | ✅ agreed, with one word changed: say "revised English text" or "edition", not "translation". KDP's "(Translated)" tag means an original translation from another language; the RWB is a revision of an English translation, and the word could be read as a claim it is not. The DPSB, with its own notes, is the edition that plainly qualifies as "(Annotated)" |
| O-3 | International versions are planned | ✅ agreed; the pipeline is language-aware (the en-GB EPUB was built today from the same code). The translations themselves are content work |
| O-4 | Claude prepares the cover and the inside; the owner plugs in the details | ✅ inside: built (section 14). Cover: a placeholder of KDP's ideal size is generated; the owner's image goes in `ebook-settings.json` `coverImage` |
| O-5 | Publishing in about 2 to 3 weeks | ✅ fits section 10; the inside reached a passing draft on day 1 |
| O-6 | The public-domain dedication only AFTER Amazon has cleared it, so the royalty is 70 %, not 35 % | 🟡 agreed as the order of steps, with the facts: KDP gives 35 % to works "in the public domain or consisting primarily of public domain content"; the WEB base is public domain whatever the RWB does. The record of changes (pilot 5, `changes/summary.json`) gives the evidence to put to KDP: 18,481 of 31,102 verses (59 %) differ from the WEB; 10,405 are the RWB's own edits (33 % of all verses), 8,076 come from the WEBU (also public domain); 12,624 verses (41 %) are identical. Many RWB edits are systematic (divine names 5,122, formatting 2,947, decontraction 2,046), and whether KDP counts them as "substantial original content" is exactly the question to ask. Do not tick "I own the copyright" unless KDP confirms it fits: a wrong answer there is a policy breach on the account. **Conflict found:** the docm copyright page ALREADY says the text "is also offered to the public domain under CC0 1.0 Universal" and carries the print line "I.S.B.N. XXXXXXXXXXXXX"; both are in the EPUB now (decision D-K1 below) |
| O-7 | Ask Amazon about colour and about a trial with a few users | ✅ in the draft (section 13). What is known: colour shows on Kindle Colorsoft and in the Kindle apps on phones and tablets; for a private trial before publishing, testers can load the EPUB with Amazon's "Send to Kindle" (ask support to confirm this is the recommended way), and Kindle Previewer shows phone, tablet and e-ink views on this PC |

**Decision D-K1 (owner):** the ebook's copyright page. The docm's print copyright page (CC0 dedication, ISBN placeholder, trademark
line) is copied into the ebook as it is. Options: (a) the owner edits the docm copyright page (SSOT) before the upload; (b) the
ebook leaves out the print copyright paragraphs and uses only the edition block of `ebook-settings.json` (the trademark line moves
into the settings); (c) keep it as it is. Recommended: (b) for the ebook, so the print page stays as it is for print; then (a)
later if the wording changes for both.

**Tools to install (owner OK needed):** Kindle Previewer 3 (Amazon, free, Windows); Java and `epubcheck` (W3C, free; pinned
version, checked hash) for K-4.

## 13. Draft message to KDP support (O-1, O-2, O-3, O-6, O-7) -- CLOSED 2026-12-07, obsolete (owner)

```
Subject: Rights and royalty question before publishing a new Bible edition (no ISBN, eBook first)

Hello KDP Support,

I am preparing to publish the Radiant Word Bible (RWB), First Edition 2026, as a Kindle eBook in about
2 to 3 weeks, and I would like to confirm three things before I upload.

1. Rights and royalty. The RWB is a revised English Bible text. Its base is the World English Bible (WEB),
   which is in the public domain. I have revised it extensively: of 31,102 verses, 18,481 differ from the
   WEB, and 10,405 of those are my own editorial revisions (the others follow the updated WEB text). Only
   12,624 verses are identical to the WEB. Every change is recorded in a published register. The eBook also
   contains original front matter (a Foreword and an Introduction), an original appendix (Names of God) and
   its own navigation (a linked Bible index and chapter links).
   - Should this edition be set up as "I own the copyright" or as "This is a public domain work"?
   - Is it eligible for the 70% royalty option? If not, what original content would make it eligible?
   - If it is treated as public domain content, which differentiation tag applies?

2. Free text on my own website. I plan to offer the plain text (one verse per line) free on the edition's
   website ([WEBSITE]). Does a free download from the publisher's own site cause a problem for the Kindle
   edition? What proof that I am the publisher would you need (for example an email from the website's
   domain, or the public repository where each release is signed)?

3. Later editions. A study edition with original notes (working name DPSB) is in preparation, using this
   revised text, and editions in other languages are planned. Is there anything I should do now so that
   these can be linked to this edition later?

4. Colour and testing. The words of Jesus are in red. Is colour shown on Kindle Colorsoft and in the Kindle
   apps, and what happens on black-and-white Kindles and in dark mode? Before publishing, what is the
   recommended way to let a few testers read the eBook on their own devices (for example Send to Kindle)?

Thank you,
[NAME]
[PUBLISHER]
[CONTACT EMAIL]
```

## 14. Progress

| ID | Status |
|---|---|
| K-1 | 🟡 2026-12-05 owner task list recorded (section 12); waiting on KDP support's answer and on D-K1. 2026-12-07: KDP support questions CLOSED as obsolete (owner: new publishing plan: the book carries a copyright notice, the CC0 dedication of the text follows after publication and the website); D-K1 open, ebook bugs EB-1 to EB-5 in aeBibleAddin `rvw/Code_review 2026-12-04.md` section 0.0 |
| K-3 | 🟡 2026-12-05 BUILT, committed aeRWB `1d58dcc` (not pushed); waits for epubcheck and Kindle Previewer (K-4, K-6): `npm run rwb.epub -- --docx <docx> --out <epub> [--language en-GB] [--version 1.1.1]`. Modules: `epub.mjs` (package, CLI), `epub-xhtml.mjs` (one renderer for the pages, meant for the website too), `epub-check.mjs` (OCF, well-formed XML, the package list against the zip, every link, and the verses read back to the fingerprint), `cover-placeholder.mjs` (PNG with node:zlib), `epub/rwb.css`, `ebook-settings.json` (dummy values in [BRACKETS], listed at every run), `text/<language>/ebook.json`. Small reuse changes: `zip-writer.mjs` per-entry `stored`, `usfm.mjs` exports `displayName`, `plan.mjs` exports `booksOf` and `requireKnownRunStyles`, `verse-json.mjs` `partsOfVerseId`, `templates.mjs` exports `EDITION_LABELS`. No new package. Real runs: US pilot 5 docx -> `C:/adaept/aeTest/epub-spike/rwb.epub` (moved 2026-12-05 with `rwb-en-GB.epub` and Kindle Previewer 4.0.6's `rwb.kpf`, which converted without error, to `C:/adaept/aeRWB/ebook-out/`: git-ignored, backed up by option 2) (1.5 MB, 31,102 verses, fingerprint `94b2c69e...` = the pilot 5 manifest); UK pilot 4 docx -> `rwb-en-GB.epub` (fingerprint `84e54bb0...` = the UK manifest); both PASS. Red letter (646 spans in Matthew), Selah, psalm titles, acrostic letters and speaker labels present. 8 new tests incl. mutation checks; aeRWB `npm test` 799/799, `npm run quality` 0 violations. To look at: Psalms is one page of 381 kB (Kindle Previewer will say whether to split it) |
| K-3a | 🟡 2026-12-05 parts (1) and (2) DONE. Colour: owner looked in Kindle Previewer (colour modes White, Black, Sepia, Green all OK) and at a colour/greyscale preview (`ebook-out/preview-colour-and-greyscale.html`, made by `C:/adaept/aeTest/epub-spike/make-grey-preview.mjs`): OK, **no change, the print colours stay** (computed contrast on white: orange 2.0:1 and green 2.1:1, light grey on e-ink; red letter 7.8:1). **Still to do: confirm on the owner's own black-and-white Kindle** (section 17). Earlier status: the colour waits for the owner's look on a device. (2) Owner accepted the wording; the docm edited with `tools/word-com/docm-text-edit.vbs` (one edit, only the changed words; rehearsed on a copy in `C:/adaept/aeTest/k3a-docm-edit`, backup `before.docm` = the old docm `1e3ab80b...`), then verified on the real docm: `verify_docm_edits.py` PASS (1 paragraph changed, styles unchanged), `py/docm_front_verify.py` 29 of 29 paragraphs 0 mismatches against the updated `frontmatter/rwb-front-matter.txt`, double spaces 0, `docm_quote_check.py` 343 pass, 6 accepted, 0 FAIL (run with `--rwb` pilot 5's rwb.txt: its default still points at the deleted pilot 2 folder, a small fix to make). **New docm SHA-256 `cd33bfea56a32e0450df0cfeaf272f059c7d7c88ee902deeff5fe4944763f50c`** (was `1e3ab80b...`): the next pilot re-pins, and the owner's full Word test run should follow. (1) Built in aeRWB: both marks on every verse with the print sizes, raise and colours (`.cn`, `.vn` in `epub/rwb.css`), a check that every verse paragraph has both marks agreeing with its anchor (mutation-tested), every chapter in the table of contents under its book (1,189 entries). Rebuilt `ebook-out/rwb.epub` and `rwb-en-GB.epub` from the pilot docx files (made BEFORE the docm edit, so their Introduction still has the old sentence until the next export): PASS, same fingerprints, epubcheck 0/0/0/0; aeRWB 800/800, quality 0. Original finding: BUG found by the owner in Kindle Previewer: the ebook shows only the verse number, but the Introduction says "Chapter and verse on every verse. Each verse begins with its own chapter and verse number, and the name of the book runs at the head of every page of the text ..." (`frontmatter/rwb-front-matter.txt` line 16, RWBFrontBody). In print each verse starts with two marks: the chapter number (style Chapter Verse marker: bold, `#FFA500`, 5 pt, raised 3.5 pt) and the verse number (style Verse marker: bold, `#50C878`, 8 pt, raised 1 pt). Fix, two parts. (1) Code, Claude: `epub-xhtml.mjs` writes both marks, `<span class="cn">1</span><span class="vn">1</span>`, with CSS after the print styles (sizes and raise in em); the marks stay outside the verse text, so the fingerprint and the read-back do not change; a test that every verse paragraph has both marks. Owner decision: the print orange has a contrast of about 2:1 on white and turns pale grey on e-ink; a darker orange for the ebook only? (2) Text, owner, in the docm (SSOT): the running-head half cannot be true in a reflowing ebook (no page headers). Suggested wording true for every format: "Each verse begins with its own chapter and verse number, so a verse that is photographed, copied or shared still says where it comes from; in print, the name of the book also runs at the head of every page." Ebook side, Claude: add every chapter to the table of contents under its book, so Kindle's Go To and progress show chapter names (the nearest an ebook comes to a running head) |
| K-4 | 🟡 2026-12-05 tools in place and first run clean: epubcheck 5.4.0 (W3C, `C:/adaept/tools/epubcheck`, zip SHA-256 `33350c61038e71dfb3d45a76aed04bf5481e6d5500cb780f6e98db8bbd15a28c`) on Java 21.0.13.1 (Eclipse Temurin portable JRE, `C:/adaept/tools/jre`, zip SHA-256 `e15ee1e54a5a3b38027a09cedfa87bc3348d7dd3ce50866dd3d9671d7fffc6c1`, checked against Adoptium's published hash): `rwb.epub` and `rwb-en-GB.epub` both "0 fatals / 0 errors / 0 warnings / 0 infos" (EPUB 3.4 rules). Kindle Previewer 4.0.6 converted `rwb.epub` to `rwb.kpf` without error. Still to do: run epubcheck from `rwb.epub` itself (a check step, pinned paths), then the gate rule (K-2) |
| K-4 (step) | ✅ 2026-12-07 aeRWB `9870f8d`: `rwb.epub` runs epubcheck itself (pinned Java 21 and jar SHA-256); any fatal, error or warning, a missing tool or an unpinned jar fails |
| K-2 | ✅ 2026-12-09 built (aeRWB `ae7aa18`, aeBibleAddin `2972584`): `--targets print,epub` on `rwb.export` and `rwb.release`, default `print` (every pilot set keeps its bytes; deviation from "default: all" in section 8, because the default must not change the pilots); epub puts `rwb.epub` into the set (manifest, SHA256SUMS, attached asset), dated by the docx save date (reproducible); manifest `targets`; `rwb.verify` reads the EPUB back and checks targets against files; the release applies the page setup only for print and epubcheck only for epub (a release ebook refuses placeholders and the placeholder cover); train G9 (ISBN) only when the release repository's manifest has print. Pilot 6 docx: EPUB in the set, fingerprint `21d08ca5`, epubcheck 0/0/0/0, re-run unchanged, verify --docx PASS; aeRWB 852/852 |
| K-5 | ✅ 2026-12-09 aeRWB `f4fd659`: `tools/rwb-export/epub/cover.jpg` 1600 x 2560 (KDP 1.6:1, RGB, `277184c7`) from the owner's `Bible/upload-RWB-Kindle-cover-A.pdf` (`95509c86`) with poppler pdftoppm 24.02.0 (WSL), rendered 2560 high and 101 px trimmed each side (recipe in `coverSource` of `ebook-settings.json`); the photo in the PDF is 1371 x 1960 (enlarged about 1.3x); `coverImage` set; pilot 6 EPUB epubcheck 0/0/0/0 |
| K-6 to K-8 | ⚪ not started (K-6 waits for the EB-5 text) |

---

## 15. Reader text: how to read the RWB ebook on your device (draft, owner 2026-12-05)

For the website (RadiantWord.app), the store description and the README of a release. Plain wording for readers; the details in
[BRACKETS] are filled in at publication. Store terms marked *verify* are from memory, not checked on the store's own pages.

```
Reading the Radiant Word Bible on your phone, tablet or e-reader

The ebook is not a picture of the printed page. Its text reflows to fit your screen, so you choose the
font, the size, the spacing and light or dark mode, and a phone shows fewer words on a screen than a
tablet does. Nothing of the text is lost: every verse is there, in the same order as in print.

Finding your way
- Books of the Bible: the index at the front lists all 66 books. Tap a book to open it.
- Chapters: each book opens with a grid of its chapter numbers. Tap a number to go to that chapter;
  tap the chapter heading to come back to the grid. Tap the book's name to go back to the index.
- Contents: your reading app's table of contents (or "Go To" on Kindle) lists every book and every
  chapter.
- Chapter and verse on every verse: each verse begins with its chapter number and its verse number,
  so a verse you copy, quote or share still says where it comes from.
- Words of Jesus are in red. On a black-and-white e-reader they show in grey; the text reads the same.
- There are no page numbers: an ebook makes its pages to fit your screen. Quote by book, chapter and
  verse (for example "Radiant Word Bible (RWB), First Edition 2026, Matt 10:8").

Where to get it and how to read it
- Amazon Kindle: buy the Kindle edition on Amazon [LINK]. Read it on a Kindle e-reader, or in the free
  Kindle app on iPhone, iPad and Android phones and tablets, or in a web browser. The colour of the
  Words of Jesus shows on Kindle Colorsoft and in the apps.
- iPhone, iPad and Mac: [Apple Books link, once listed]. Open it in Apple Books.
- Android: [Google Play Books link, once listed]. Open it in Google Play Books.
- Kobo e-readers and the Kobo app: [Kobo link, once listed].
- The plain text: the whole Bible as plain text (one verse per line) is free at [WEBSITE]. It is not an
  ebook; it is for reading, searching and study software.

Your reading app may change the look
Every app lets you choose your own font and colours, and some apps change colours in dark mode. If
something looks wrong, try the app's default font and the light theme first, then tell us at
[CONTACT EMAIL] with the name of the app and of your device.
```

## 16. How the ebook is sold: Amazon Kindle vs the stores on iOS and Android (owner 2026-12-05)

**Two different routes for the same book.**

| | Amazon Kindle (KDP) | Apple Books, Google Play Books, Kobo (EPUB stores) |
|---|---|---|
| What we upload | `rwb.epub` (Amazon converts it to its own Kindle format) | the same `rwb.epub` as it is |
| Where it is bought | Amazon's store (web, Kindle e-reader, Kindle apps where the platform allows a purchase in the app; on iPhone and iPad the purchase is often made on Amazon's website instead, *verify by country*) | the store of that platform: Apple Books on iPhone, iPad and Mac; Google Play Books on Android and the web; Kobo on Kobo e-readers and apps |
| Where it is read | only in Kindle: Kindle e-readers, the Kindle app on iOS and Android, Kindle for PC and Mac, the web reader | in that store's app (Apple Books, Play Books, Kobo); the Kindle app cannot open a book bought there, and the other way round |
| Account and contract | KDP (already the plan, K-7) | one account per store: Apple Books for Authors, Google Play Books Partner Center, Kobo Writing Life; or one aggregator (for example Draft2Digital) that delivers to several stores for a share of the sales, *verify* |
| ISBN | not needed (Amazon gives an ASIN) | Apple and Kobo do not require one for ebooks; Google Play gives its own ID; some aggregators provide a free one, *verify* (if one is used, it is the ebook's own, not the print ISBN) |
| Royalty (list prices in the usual band) | 70 % or 35 % depending on the public-domain question (sections 12, 13) | about 70 % at Apple, Google and Kobo for most prices, *verify*; an aggregator keeps about 10 % of the price on top, *verify* |
| Exclusivity | none, as long as the book is NOT enrolled in KDP Select (Select requires the ebook to be sold only on Amazon) | none |
| Colour | Kindle Colorsoft and the Kindle apps show it; black-and-white Kindles show grey | the iOS and Android apps show it; e-ink Kobos show grey (Kobo Libra Colour shows it) |
| How the book looks | Kindle's renderer (Amazon's own conversion; Kindle Previewer shows it before upload) | each app's own renderer; Apple Books follows the CSS most closely; Android apps vary more |

**What this means for us**
1. **One file serves every store.** The same EPUB goes to Amazon and to the others; only the store listing differs. Checks:
   epubcheck (the EPUB stores reject a file that fails it) and Kindle Previewer (Amazon).
2. **Amazon first** (owner decision), the EPUB stores after the KDP questions are settled (K-8). Nothing in the file has to change.
3. **Do not enrol in KDP Select**, or the book may not be sold anywhere else for 90 days at a time, and the free text on the
   website may conflict with it.
4. **Testing on iOS and Android before publishing** (owner question O-7, also asked of KDP support): Apple Books opens an EPUB
   from the Files app or an email; Google Play Books accepts an uploaded EPUB (play.google.com/books, Upload); the Kindle app
   receives one through Send to Kindle. All three work with the file in `C:/adaept/aeRWB/ebook-out/` without publishing anything.
   A short tester guide can be made from section 15 once the owner chooses the testers.
5. **The app** (section 6) is a third route: our own reader with offline text, search and bookmarks, sold or given away through
   the App Store and Google Play. It does not replace the stores; it is a different product.

| ID | Task | Who | Status |
|---|---|---|---|
| K-9 | Reader text "how to read the RWB ebook" (section 15): owner review of the wording; links and contact filled in at publication; placed on the website, in the store description and in the release README | owner, Claude | 🟡 2026-12-05 drafted |
| K-10 | EPUB stores (Apple Books, Google Play Books, Kobo): choose direct accounts or one aggregator; check each store's current terms (royalty, ISBN, content rules for public-domain material, the same question as KDP); list the same `rwb.epub` | owner | ⚪ after K-7 (same as K-8, which it details) |
| K-11 | Device tester round on iOS and Android before publishing: Apple Books, Google Play Books, the Kindle app (Send to Kindle); a tester guide from section 15; findings back into K-3a (colour) and K-6 | owner + testers | ⚪ |

## 17. Putting a test copy on your own Kindle, and taking it off again (K-3a, K-11; owner 2026-12-05)

For checking the ebook on a real device before publishing (first use: the verse-mark colours on the owner's black-and-white
Kindle). Nothing is published; the copy is a "personal document" in your own Amazon account. Menus differ a little between Kindle
models and app versions.

**Put it on (Send to Kindle; Amazon converts the EPUB for the device):**
1. On the PC, open `https://www.amazon.com/sendtokindle` in a browser and sign in with the Amazon account the Kindle uses
   (the same service also comes as the "Send to Kindle for PC" program).
2. Drag `C:\adaept\aeRWB\ebook-out\rwb.epub` into the page (or choose the file) and send it. Keep "Add to your Kindle Library"
   switched on if it asks.
3. On the Kindle: connect to Wi-Fi, open the Library and sync (menu, or pull down and choose Sync). The book appears after a minute
   or two, under its title "Radiant Word Bible".
   - Other ways that also work: email the EPUB as an attachment to the Kindle's own `...@kindle.com` address (shown on the Kindle
     under Settings, Your Account, Send-to-Kindle Email; the sending address must be on the approved list in your Amazon account),
     or the Kindle app on a phone (Share the file to Kindle).
   - Copying the `.epub` over USB does NOT work: Kindle e-readers do not open EPUB files directly.

**What to check on the black-and-white Kindle:** Matthew 5 and John 3 (verse marks and red letter); the Books of the Bible index;
tap a book, then a chapter number, then the chapter heading (back to the grid); Go To, which should list books and chapters; the
title page; a long chapter (Psalm 119).

**Take it off again:**
1. On the Kindle: press and hold the book's cover in the Library, then choose "Remove from device" (or "Remove download"). This
   removes the copy from that Kindle only.
2. To delete it from your account too (so it does not come back on sync): Amazon website, Account, "Manage Your Content and
   Devices" (Content Library), "Docs", tick the Radiant Word Bible document, Delete.
3. Before sending a newer build, delete the old one first, so the Library holds only one test copy.

Note: Send to Kindle uses Amazon's personal-documents conversion, which is close to, but not guaranteed identical with, the
conversion of a book published through KDP; Kindle Previewer shows the KDP conversion. Both together are the check.

## 18. LORD for YHWH where the RWB prints "Lord" (owner proposal 2026-12-05; task K-12)

**Proposal (owner).** Follow the convention most English Bibles keep (KJV tradition): **Lord** = the title (Adonai, adon; in the
New Testament kyrios), **LORD** = the divine name YHWH. Today the RWB prints "Lord" for both, so a reader cannot tell them apart.

**What the RWB prints now** (counted in the pilot 5 record `changes/divine-names.md`):

| Hebrew | WEBU prints | RWB prints now | Occurrences | Effect of the proposal |
|---|---|---|---:|---|
| YHWH alone (rule 1) | LORD | God | 5,744 | none (stays "God") |
| YHWH Elohim (rule 2) | LORD God | God | 42 | none |
| YHWH + Elohim with a suffix (rule 3) | LORD your God | Lord your God | 545 | **LORD your God** |
| Adonai YHWH (rule 4) | Lord GOD | Lord God | 288 | **Lord GOD** (here YHWH is the word "God"; KJV prints "Lord GOD") |
| YHWH tsevaot (rule 7) | LORD of Armies | Lord God of Hosts | 259 | **LORD God of Hosts** (owner to confirm which word carries YHWH) |
| Name statements and names given (rule 8; the exceptions list, about 40 verses: Exod 3:15, 6:3, 15:3, Deut 6:4, Ps 83:18, Isa 42:8, Mal 4:5, Gen 22:14 ...) | LORD | the Lord | about 40 verses | **the LORD** |
| Adonai, adon, Aramaic mare; NT kyrios (rule 5) | Lord | Lord | 851 | none (the title stays "Lord"; also the NT quotations of YHWH verses, which render the Greek kyrios) |

**Scope (Claude's reading, owner to confirm).** Only where the RWB ALREADY renders YHWH as "Lord" (and "God" in rule 4). The
owner's general table (YHWH -> LORD, YHWH Elohim -> LORD God) would also reverse rule 1, the RWB's ratified choice of "God" for
YHWH in 5,786 places; that is not assumed here.

**Owner decisions needed**
- K12-a: scope as above (yes / also rule 1).
- K12-b: rule 4, "Lord GOD" (KJV) or leave "Lord God".
- K12-c: rule 7, "LORD God of Hosts" or another form.
- K12-d: the form in the text. Either:
  - (1) **small capitals by a character style** (recommended): the docm text stays "Lord", formatted with a new character
    style (for example `DivineName`, small caps), which prints the traditional L + small ORD. The export maps the style: `rwb.txt`,
    CSV, JSON and xlsx write "LORD" in capitals, so the plain text keeps the difference; USFM and USX use the standard divine-name
    marker `\nd ...\nd*`; OSIS `<divineName>`; the EPUB a span with small caps; or
  - (2) plain capitals "LORD" typed in the text: simpler, but prints as full-size capitals, heavier on the page than small caps.
- K12-e: timing: before the first Kindle publication (adds about a week to the 2 to 3 weeks) or in a later edition. KDP lets a
  published ebook be updated, but every change of the text is a new text fingerprint and a new edition record.

**What implementing it takes** (option (1); the steps follow the docm rules of `tools/word-com/README.md`)
1. **Edit list from the census.** aeRWB's divine-name census already classifies every occurrence by rule; it gives the exact list
   of verses and words to change (expected about 845 places for rules 3, 7, 8 and the exceptions, plus 288 for rule 4 if chosen),
   reviewed by the owner before anything is changed.
2. **The style** in the docm: created by a VBA routine (never the Modify Style dialog, which can hang Word), rehearsed on a copy;
   added to the approved-styles list.
3. **Apply it** on a copy with the existing word-com tools (`set-char-style.vbs` for a style on exact text), verify the saved file
   (every listed word styled, nothing else changed, the character-style sequence of every other paragraph unchanged), then the real
   docm with a backup; `npm run quote.check` after.
4. **A VBA test** (Test 108: every YHWH "Lord" carries the style, no title "Lord" does) and its add-in port (rule: port every Case).
5. **aeRWB:** the export knows the new run style (an unknown style stops the export today, which is the guard); the canonical text
   writes "LORD"; USFM, USX, OSIS, EPUB as above; the divine-names census and its table learn the LORD form; the Names of God
   appendix and the Reader notes say "the LORD"; tests with planted mistakes.
6. **The add-in** (verse window, audits) reads the new style; parity check.
7. **New text fingerprint**: owner approves the re-pin; both pilots re-run (US and UK); the EPUBs rebuilt and checked.

Estimate: 3 to 5 sessions after the decisions, plus the owner's review of the edit list and a Word test run.

| ID | Task | Who | Status |
|---|---|---|---|
| K-12 | LORD for YHWH where the RWB prints "Lord" (section 18) | owner decisions K12-a to e, then Claude | ✅ 2026-12-06 COMPLETE in the docm (B `431b01f`); US pilot 6 `9331570` 2026-12-07 (progress below) |

**Owner decisions 2026-12-05 (K-12):**
- K12-a ✅ the narrow change only: LORD where the RWB already renders YHWH as "Lord"; rule 1 (YHWH = "God") stays.
- K12-d ✅ option (1): small capitals by a character style (docm text "Lord"); the export writes "LORD" in `rwb.txt` and the
  other plain formats, `\nd ...\nd*` in USFM and USX, `<divineName>` in OSIS, small caps in the EPUB.
- K12-b ✅ keep "Lord God" for Adonai YHWH (rule 4): the RWB renders YHWH as plain "God" everywhere (rule 1), so "God" is not
  set apart here either, and "Lord" in it is Adonai, the title. Rule 4 drops out of the change (288 places).
- K12-c ⚪ open, raised by K12-b: rule 7 prints WEBU "LORD of Armies" (YHWH tsevaot) as "Lord God of Hosts". If, as in rule 4,
  "God" is the YHWH word there, "Lord" is a title and stays plain (rule 7 drops out, 259 places); if "Lord" carries YHWH, it
  becomes "LORD God of Hosts". The owner decides which word carries the name.
- K12-e ⚪ open: before the first Kindle publication, or a later edition.
- Scope after K12-b: rule 3 (545 places, "LORD your God") and rule 8 with the exceptions list (about 40 verses, "the LORD");
  plus rule 7 (259) if K12-c says so; the appendix names (Gen 22:14 "The LORD Will Provide" and the five others) follow rule 8.

**Owner decisions 2026-12-05, later (K-12):**
- K12-c ✅ "God" means YHWH consistently: rule 7 stays "Lord God of Hosts" (the "Lord" is a title); rule 7 drops out (259 places).
- K12-e ✅ before the first Kindle release. Started 2026-12-05.
- **Final scope:** rule 3 ("LORD your/our/my God", 545 places) and rule 8 with the ratified exceptions (about 40 verses, "the
  LORD"), and the appendix names that follow rule 8.

**Validation by count against the Hebrew (owner 2026-12-05: "verify the count against Hebrew source for YHWH = God"; the other
name counts should be checkable too).** Tool: aeRWB `tools/web-diff/divine-name-counts.mjs` (OSHB WLC, re-numbered to English with
OSHB's VerseMap.xml, Qere reading; tests in `divine-name-counts.test.mjs`).
- **Layer 1, Hebrew to WEBU (BUILT 2026-12-05, aeRWB, not committed):** in every Old Testament verse, YHWH (H3068, H3069) + Yah
  (H3050) + the YHWH compound names (H3070-H3074; a name over two words counts once) against the WEBU's all-capital LORD/GOD.
  Result: 23,145 verses; Hebrew 6,881, WEBU 6,882; 23,115 verses equal; 11 not comparable (a verse split between two numbers);
  19 differ, every one explained in `LAYER1_EXPLAINED` by kind (8 the English names a subject the Hebrew leaves implied; 3 the WLC reads Adonai where the KJV (LORD), the ASV (Jehovah), the WEBU and the RWB (God) read YHWH: 1 Kgs 3:15, Ezek 21:9, Mal 1:12, a difference of Hebrew editions, found in the owner's review 2026-12-05, first wrongly filed as implied subjects; 4 psalm
  titles counted in verse 1 by the Hebrew; 1 a rendering the KJV, ASV and WEBU share, "the ark of YHWH" as "the ark of God", 1 Chr 15:2; 2 the opposite edition difference, the WLC reads YHWH where the KJV and ASV print the title "Lord" (their Hebrew reads Adonai), Ps 68:26, Dan 9:8, both first filed as other renderings and corrected after the owner asked; 1 a line the
  Masoretic text does not have, Ps 145:13). The kinds are Claude's reading: owner to confirm. A new difference, a changed count or
  a listed verse that now agrees fails the test. aeRWB `npm test` 805/805.
- **Layer 2, WEBU to RWB, "YHWH = God" (next):** per verse, from the census classification of each WEBU name (rules 1 to 8): the
  number of YHWH renderings the RWB must show as "God" (rules 1, 2, 4, 7), "Yah" and "LORD" (rules 3 and 8, after K-12); checked
  as counts against `rwb.txt`. Before the change it pins today's text; after it, the count of LORD in each verse must equal the
  expected count exactly, and no title "Lord" may become LORD. It also produces the edit list for the docm.
- **Layer 3, the other names (after layer 2):** Adonai (H136) and adon (H113) against "Lord"/"lord"; Elohim (H430), El (H410),
  Eloah (H433) and Aramaic elah (H426) against "God"/"god"/"gods". These are reconciliations with an explained-difference list,
  not equalities: a translation renders them less uniformly (Elohim also "gods" and "judges", adon also "master" and "sir").
  The New Testament (kyrios G2962, theos G2316 from Robinson-Pierpont) can be added the same way later.

- K12-f ✅ owner confirmed 2026-12-05 (raised the same day by the review of layer 1): **where Hebrew editions differ, the RWB follows the reading
  behind the KJV and the ASV**, as it already does in all five such verses: Adonai in the WLC but YHWH in the KJV and ASV (1 Kgs 3:15,
  Ezek 21:9, Mal 1:12: RWB "God"), and YHWH in the WLC but Adonai in the KJV and ASV (Ps 68:26, Dan 9:8: RWB "Lord", the title).
  Under the new guidance none of the five changes, and none of them is a LORD place. The count check names each one, so a later
  change of the principle would show exactly where.
- K12-g ✅ owner 2026-12-05: **no God/GOD marking.** "God" renders both Elohim and YHWH (rule 1), so a reader cannot tell them
  apart in the text; marking YHWH as GOD in small caps (about 5,800 places) was considered and declined: for a normal reader it
  would be more confusing than helpful (the convention is unfamiliar outside "Lord GOD", and some ebook readers show small caps as
  full capitals or not at all). The Names of God appendix explains rule 1. The distinction is to be made visible ON DEMAND instead,
  by Original words for the RWB itself (task K-13, a later RWB version).

| ID | Task | Who | Status |
|---|---|---|---|
| K-13 | **Original words for the RWB text (later RWB version):** link each RWB word to the Hebrew, Aramaic or Greek word behind it (a word alignment of the RWB, with Strong's numbers), so the add-in, the website and the app can show, for example, which "God" is YHWH and which is Elohim, without changing the printed text. Today's add-in shows the original words only through the Berean translation (verse window, BSB card, "Original words"), not tied to the RWB's words. Builds on: the count checks (`divine-name-counts.mjs`, layers 1 to 3: how many of each name every verse holds), the WEBU's capitals (where YHWH stands), the OSHB and the Berean interlinear (the words), Robinson-Pierpont for the New Testament. Needs its own plan (alignment method, review of uncertain words, licences of the data), after the first Kindle release | Claude, owner review | ⚪ 2026-12-05 recorded |

**Layer 2 (occurrence level), first runs 2026-12-05 (spike in `C:/adaept/aeTest/epub-spike/layer2-align-spike.mjs`; the tool follows).**
From the WEBU's names in order, the sequence of RWB name words is predicted (Lord for YHWH, Lord the title, God or Yah) and compared
with the RWB's own (pilot 5 `rwb.txt`). 8,751 of the 8,798 verses with names agree occurrence by occurrence (99.5 %); in them 635
"Lord" stand for YHWH (the LORD places). **Rule 3 is wider than the census counted:** the RWB prints "Lord my/your/our/his/their God"
621 times; the census pattern knew only my/your/our (545) and its presence check let "his" and "their" (62) pass. The remaining 47
verses go to a review list (patterns still to teach the check: "the LORD, the God of Armies" with the comma, about 15 verses; the
two inscriptions "HOLY TO GOD"; editorial differences).

**DEFECTS FOUND in the docm text by the count check (2026-12-05; the docm is the source, rwb.txt shows them):**

| ID | Verse | RWB now | Proposed fix | Status |
|---|---|---|---|---|
| K12-D1 | Ruth 1:16 | "... Your people will be my people, and your the Lord my God." (a broken sentence, likely a faulty automated replacement) | "... and your God my God." (WEBU; KJV "thy God my God") | ✅ APPLIED 2026-12-05 (docm a9de8ddb) |
| K12-D2 | Numbers 15:41 | "... I am the lord your God." (lowercase lord for YHWH) | "Lord" (then LORD by K-12) | ✅ APPLIED 2026-12-05 (docm a9de8ddb) |
| K12-D3 | Deuteronomy 30:6 | "The lord your God will circumcise ..." | "Lord" | ✅ APPLIED 2026-12-05 (docm a9de8ddb) |
| K12-D4 | Joshua 23:5 | "The lord your God will thrust them out ..." | "Lord" | ✅ APPLIED 2026-12-05 (docm a9de8ddb) |
| K12-D5 | Psalm 80:7, 80:14 (corrected 2026-12-05: first listed as 80:7 and 80:19) | 80:7 "Turn us again, the Lord God of Hosts."; 80:14 "Turn again, we beg you, the Lord God of Hosts." The Hebrew is Elohim tsevaot, no YHWH (KJV "O God of hosts", WEBU "God of Armies"): "the Lord" was added | 80:7 "Turn us again, God of Hosts."; 80:14 "Turn again, we beg you, God of Hosts." Not an exception (owner asked 2026-12-05): "God" here is Elohim, its ordinary use (rule 6); K-13 will show it as Elohim like every other | ✅ APPLIED 2026-12-05 (docm a9de8ddb) |
| K12-D6 | Psalm 80:4, 80:19 | 80:4 "The Lord God of Hosts, how long ..."; 80:19 "Turn us again, the Lord God of Hosts." (Hebrew YHWH Elohim tsevaot, KJV "O LORD God of hosts": the words are right; only "the" in a direct address) | without "the", as Psalm 84:8 and 89:8 already read: "Lord God of Hosts, how long ...", "Turn us again, Lord God of Hosts." (Psalm 59:5 "You, the Lord God of Hosts" stays: ordinary apposition) | ✅ APPLIED 2026-12-05 (docm a9de8ddb) |

Order (test before fix): the layer 2 tool fails on each of these first; then the docm edits with `docm-text-edit.vbs` (copy first,
verified, backup), then the tool passes; plus a docm test for the lowercase and broken forms (part of Test 108).

**K12-D1 to D6 APPLIED 2026-12-05** (owner approved; test before fix): the layer 2 tool (aeRWB `tools/web-diff/divine-name-lord.mjs`,
5 tests) first FAILED on exactly the 8 verses; the 8 edits were made with `docm-text-edit.vbs` on a copy, verified, then on the real
docm (backup `C:/adaept/aeTest/k12-docm-edit/before.docm` = docm `cd33bfea...`; edit file and results in the same folder; the
verse-number context uses the narrow no-break space U+202F that follows the verse number). Proof on the real docm: 8 edits, 0 skipped;
`verify_docm_edits.py` PASS (8 paragraphs changed, styles unchanged); layer 2 PASS; exactly 8 verses changed; double spaces 0;
`docm_front_verify.py` 29 of 29; quote check 343 pass, 6 accepted, 0 FAIL (also run against the docm's own verses). **New docm
SHA-256 `a9de8ddb039b5ce6dd5bc324276723cd3227717768b44febd354ad7ae2c27cd7`; new verse fingerprint
`49ea88511f4fe4e78dd59cb7ab473fb23c1e930a5dd70712dd6c21548bbb5bb8`** (was `94b2c69e...`): the next pilots re-pin; the owner's Word
test run should follow; the ebooks in `aeRWB/ebook-out` still carry the old text until the next export.

**Layer 2 after the fixes (real docm):** 8,798 verses with names; 8,774 agree occurrence by occurrence; **640 "Lord" stand for YHWH**
(the LORD places; edit list `aeRWB/census/divine-name-lord-edits.tsv`: the verse and the n-th "Lord" of the verse, with context);
1,392 "Lord" are the title; **24 verses for review** (`aeRWB/census/divine-name-lord-review.md`, WEBU and RWB side by side). Most are
deliberate RWB wordings (names merged or reworded: Gen 16:13, Josh 22:22, Ps 84:8, 89:8, Acts 8:37, Jude 1:4 and others). Three more
candidate defects for the owner:

| ID | Verse | RWB now | Proposed | Status |
|---|---|---|---|---|
| K12-D7 | Zechariah 1:12 | "... replied, 'O the Lord God of Hosts, how long ..." (the only "O the Lord" in the RWB) | "O Lord God of Hosts" | ✅ APPLIED 2026-12-05 (docm a7e624b1) |
| K12-D8 | Haggai 1:12 | "... obeyed God, their God's voice, ... as God, their God, had sent him ..." (WEBU "the LORD their God", rule 3) | "... obeyed the Lord their God's voice, ... as the Lord their God had sent him ..." (then LORD by K-12) | ✅ APPLIED 2026-12-05 (docm a7e624b1) |
| K12-D9 | Amos 9:5 | "For the Lord God of Hosts, is he who touches the land ..." (a comma left from the WEBU's "the Lord, the GOD of Armies, is he") | "For the Lord God of Hosts is he who touches the land ..." | ✅ APPLIED 2026-12-05 (docm a7e624b1) |

**K12-D7 to D9 APPLIED 2026-12-05** (owner approved): the same order. The layer 2 tool first failed on exactly the 3 verses (the pins
now take several required phrases: Haggai 1:12 has two changes); 4 edits with `docm-text-edit.vbs` on a copy, then on the real docm
(backup `C:/adaept/aeTest/k12-docm-edit-2/before.docm` = docm `a9de8ddb...`; Zechariah 1:12 needed a shorter context: the owner's
hand hyphenation puts a soft hyphen inside "Ho-sts"). Proof on the real docm: 4 edits, 0 skipped; `verify_docm_edits.py` PASS
(3 paragraphs changed, styles unchanged); layer 2 PASS; exactly 3 verses changed; double spaces 0; front matter 29 of 29; quote check
343 pass, 6 accepted, 0 FAIL against the docm's own verses. **Docm SHA-256 now
`a7e624b1a1848bbd073099aca627e3e5eda1c2e99d3080f7436338b841764f96`; verse fingerprint now
`386f11c9c5d1e3a59a33070b472c2af0d13b6f39a40c37f685b483d91f676465`** (replaces `a9de8ddb...` and `49ea8851...` above).
**Layer 2 now:** 8,775 of 8,798 verses agree; **642 "Lord" stand for YHWH** (Haggai 1:12 now follows rule 3: two more); 1,392 titles;
23 verses for review. aeRWB `npm test` 810/810, quality 0.

**K12-d refined 2026-12-05 (owner asked why small caps were called unreliable in ebooks):** that remark was about God/GOD (K12-g),
where the small capitals alone would carry the difference. For LORD the EPUB does not depend on them: it carries the capital letters
themselves and only makes the last three smaller, `L<span class="sc">ORD</span>` with `.sc { font-size: 0.75em; }`. A reader
app that follows the stylesheet shows the traditional L + small ORD; one that ignores it shows LORD in full capitals, still distinct
from "Lord"; search, copy and text-to-speech get "LORD", the same as `rwb.txt` (so the EPUB read-back still proves the fingerprint).
The website uses the same markup. Print (the docm) keeps the character style with Word's small caps on the text "Lord". To check on
devices with K-3a: Kindle Previewer (colour and e-ink views) and the owner's black-and-white Kindle.

**The 23 review verses ACCEPTED by the owner 2026-12-05** (deliberate RWB wordings). They are now a reviewed list in the tool
(`REVIEWED` in `divine-name-lord.mjs`), each with its name signature, so a new verse that needs review, or a reviewed verse whose names
change, fails the check. Their "Lord" words were labelled from the KJV's capitals and the owner's rules:
- **YHWH (to become LORD), 3:** 1 Chronicles 29:10 ("You are blessed, Lord, the God of Israel"; KJV "LORD God of Israel"),
  2 Chronicles 33:13 ("Manasseh knew that the Lord is God"; KJV "the LORD he was God"), Psalm 18:31 ("who is God, except the Lord?";
  KJV "save the LORD").
- **The title, 8:** "Lord God of Hosts" in Psalm 84:8, 89:8, Jeremiah 15:16, Amos 5:27, Amos 9:5 (K12-c); "The Lord God says"
  Ezekiel 28:2 (rule 4); "you are great, Lord God" 2 Samuel 7:22 (read as rule 4's "Lord God"; KJV "O LORD God", the closest call of
  the list); Jude 1:4 (New Testament kyrios).
**K-12 scope now: 645 "Lord" stand for YHWH** (642 predicted + 3 labelled); 1,400 are the title. The edit list for the docm style is
`aeRWB/census/divine-name-lord-edits.tsv`. aeRWB `npm test` 810/810, quality 0.

**Next (K-12):** the owner's Word test run on the docm (edited three times on 2026-12-05: K-3a, D1 to D6, D7 to D9); then the
character style for the divine name in the docm (created by a VBA routine, never the Modify Style dialog), applied to the 645 places
by a tool that styles the n-th "Lord" of a verse (rehearsed on a copy, verified: every listed word styled, no other word, text
unchanged); Test 108 and its add-in port; the export (`LORD` in the plain formats, `\nd` in USFM and USX, `<divineName>` in OSIS,
`L<span class="sc">ORD</span>` in the EPUB); the appendix and Reader notes; the re-pin.

**K-12 step 1 BUILT 2026-12-06 (🟡 rehearsed on a copy; waiting for the owner's import into the docm).** `src/basDivineNameStyle.bas`:
the character style `DivineName` (constant `STYLE_DIVINE_NAME`), small capitals only, based on Default Paragraph Font, so a styled
"Lord" keeps the font, size, colour and language of its paragraph. Entry points: `CreateDivineNameStyle` (1 = created, 0 = already
there, -1 = failed; the text length is compared before and after), `CountDivineNameStyleOutsideSpec` (expected 0),
`DescribeDivineNameStyle`. The style is in the approved-styles SSOT (`GetApprovedStyles`, after "Words of Jesus"), in the taxonomy
audit (`AuditOneStyle` row) and in the export's KEEP list (`GetScriptureOnlyStyles`).
- Rehearsal (`tools/word-com/run-counts.vbs`, a read-only copy of docm `e0ac6dad`, never saved): count 1 (missing), create 1, count 0,
  create again 0, count 0. The saved style XML is `<w:basedOn w:val="DefaultParagraphFont"/>` + `<w:rPr><w:caps w:val="0"/><w:smallCaps/></w:rPr>`
  (Word adds the caps-off itself; small caps and all caps exclude each other). A probe styled the "Lord" of Gen 27:20 "Lord your God"
  in memory: Carlito 9 pt, automatic colour, en-US before and after, small caps on, text length unchanged.
- Found by the rehearsal: `BaseStyle = "<name>"` fails with error 5170 when another document is active (the name is resolved in the
  ACTIVE document, as `NextParagraphStyle` in rule 8 of `tools/word-com/README.md`); the routine now sets the base only when it differs,
  as the style object. Bold, italic and all caps are checked, not set: setting them False would write an explicit "off" into the style,
  and a "Lord" inside italic or bold text would lose it.
- For step 2: a run has one character style, so the styling tool must refuse a listed "Lord" that already carries another character
  style (and report it), not overwrite it.
- **Imported into the docm 2026-12-06 (owner):** `CreateDivineNameStyle` = 1 (text length 4,252,840 unchanged), `WordEditingConfig`
  (DivineName priority 46, UnhideWhenUsed False), `DescribeDivineNameStyle` "matches the specification", count 0. The export showed a
  VBE casing clash (the helper `BaseName` re-cased a local `baseName` in `basBiblePalette.bas`); the helper is now `StyleBaseName`
  (version `2026-12-06 c`), re-imported, `basBiblePalette.bas` unchanged. Docm saved 04:44 (12,713,269 bytes).
- **Test run 2026-12-06 05:12: 106 of 107, Test 81 FAIL 1 (expected 0), ACCEPTED by the owner as expected until step 2.** Test 81
  (`CountAuditCharacterStyles_ToFile`) looks for at least one RUN in each approved character style, not only for the style: `DivineName:
  ABSENT` until step 2 styles the 645 places. Step 2 must bring it back to 0 (a free check that the tool styled something).
- **Next: K-12 step 2** (the tool that styles the n-th "Lord" of each listed verse, on a copy first). The RT-166 clean-up (six `src`
  files with old non-ASCII bytes: U+FFFD from lost quotes and dashes, `§`, the arrow; six report strings print U+FFFD) rides with the
  step 2 import, and the ceiling file is emptied then.

**K-12 step 2, Q&A 2026-12-06 (owner):**
- **Q (Claude, from the dry run):** `ListDivineNamePlaces` on a read-only copy found all 645 places (book, verse, n-th "Lord", the
  40-character context exact) and 629 ready; **16 stand inside the Study Bible emphasis `EmphasisBlack`** (bold; Exodus 6:3, Deuteronomy
  4:29, 4:31, 11:27, 11:28, 18:15, 28:1 (two), 28:2, 28:15, 1 Samuel 13:13, Isaiah 60:9, Jeremiah 23:6, Ezekiel 39:22, Amos 9:15,
  Malachi 4:5). A run carries one character style. Options: (1) a second style `DivineNameEmphasis` = EmphasisBlack + small caps on those
  16; (2) replace the emphasis with `DivineName` on the 16 words; (3) leave them for later.
- **Q (owner):** the scripture-only export already removes EmphasisBlack; if option 1, `DivineNameEmphasis` must also be removed, an
  additional task: confirm.
- **A (Claude):** confirmed, with one correction: the export must CONVERT `DivineNameEmphasis` to `DivineName`, not remove it (removing
  it like EmphasisBlack would turn those 16 back into plain "Lord"); only the bold goes. The extra tasks: the second style (created by
  `CreateDivineNameStyle`, own spec check); approved list, taxonomy row, KEEP list; the styling tool picks the style by the word's current
  style; Pass 4c converts `DivineNameEmphasis` -> `DivineName` FIRST and counts that none is left; `DivineNameEmphasis` on the purge list
  (`GetPurgeStyles`, before EmphasisBlack, its base); Test 108 accepts both styles; Test 81 sees both once applied. The export changes are
  proved only by the full export run of K-12 step 5.
- **Decision (owner): option 1, "yes".** Built 2026-12-06: `basDivineNameStyle` version `2026-12-06 e`; `GetApprovedStyles` gets
  `"DivineName", "DivineNameEmphasis"`; `AuditOneStyle "DivineNameEmphasis"` (base EmphasisBlack, bold -1, italic 0); `GetScriptureOnlyStyles`
  and `GetPurgeStyles` updated; `Pass4c_ReplaceEmphasisStyles` converts and counts. New harness `tools/word-com/run-and-save.vbs`
  (writable twin of `run-counts.vbs`: saves the copy only when every function returned a number >= 0; refuses a path outside
  `C:\adaept\aeTest\`).
- **Rule (owner 2026-12-06), after a near-miss in the rehearsal command:** in shell commands, absolute paths in every file operation, no
  `rm`, no wildcards; a new empty scratch folder instead of emptying an old one (`cd X; rm rpt/*` would have emptied
  `C:\adaept\aeBibleClass\rpt\` had the `cd` failed; the command was stopped before it ran).
- **K-12 step 2 rehearsed 2026-12-06 (🟡 waiting for the owner's run on the docm).** On copies of docm `cf7332f9` with
  `tools/word-com/run-and-save.vbs`: create 1 (DivineNameEmphasis), spec 0, list 0 problems, apply **645**, apply again **0**, list 645
  of 645 done, **645** runs (DivineName 629, DivineNameEmphasis 16), text length 4,252,840 unchanged, saved. Independent check of the
  saved file outside Word, `py/verify_divine_name_styling.py <before> <after> <edit list>`: **PASS** (33,976 paragraphs, same styles
  and text; every character keeps its run properties except the character style; only none -> DivineName and EmphasisBlack ->
  DivineNameEmphasis; every styled stretch is a whole-word "Lord" of the listed verse and n-th place; missing 0, extra 0).
- Found and fixed by the rehearsal: (1) `BaseStyle` fails with 5170 even when given a Style OBJECT while another document is active:
  `CreateDivineNameStyle` now activates the target document while setting the styles (as `CreateBackMatterStyles` does); (2) applying a
  character style cleared the direct `w:noProof` of the word (all 645 had it): `StyleKeepingNoProofing` puts it back per character; the
  verifier's property comparison caught it; (3) the verifier first read the U+202F after the verse digits (it is in the verse marker
  style) as part of the verse number: digits only now.
- Word wrote the base's properties into DivineNameEmphasis explicitly (Carlito, East Asian theme slot, bold, 9 pt), identical to
  EmphasisBlack's own definition.
- Backup of the docm before step 2: `C:\adaept\aeTest\k12-step2-backup\Blank Bible Copy before K-12 step 2.docm` (`cf7332f9`).
- **K-12 step 2 DONE on the docm 2026-12-06 (✅, owner's run):** `CreateDivineNameStyle` 1 (DivineNameEmphasis), `WordEditingConfig`
  (DivineName 46, DivineNameEmphasis 47), both styles match the specification, `ListDivineNamePlaces` 0 problems (645 to do),
  `ApplyDivineNameStyle` **645**, `CountDivineNameRuns` 645 (DivineName 629, DivineNameEmphasis 16), text length 4,252,840 unchanged.
  Docm saved 06:08 (`d535a797...`, 12,759,449 bytes). `py/verify_divine_name_styling.py` against the backup (`cf7332f9`): **PASS**
  (missing 0, extra 0, problems 0). **RUN_THE_TESTS 06:22: 107 of 107 PASS**; Test 81 back to 0 (both styles present).
  The verse text is unchanged, so the verse fingerprint `386f11c9` stays; the docm hash moved.
- **Next: K-12 step 3**, Test 108 (every listed place carries DivineName or DivineNameEmphasis, no other "Lord" does) and its add-in
  port; then step 5, the export (`LORD` in the plain formats, `\nd` in USFM/USX, `<divineName>` in OSIS, small caps in the EPUB; the
  first full export run also proves the Pass 4c conversion and the purge); the RT-166 clean-up rides with the next import.
- **K-12 step 3, Test 108 BUILT 2026-12-06 (🟡 waiting for the owner's import and test run).** `CountDivineNamePlaceMismatches`
  (`basDivineNameStyle` `2026-12-06 h`): listed places not found or not styled + styled runs that are not a listed place + runs that do
  not read "Lord"; expected 0. The list is PINNED beside the docm, `census/divine-name-lord-places.tsv` (tracked; a copy of aeRWB
  `census/divine-name-lord-edits.tsv`, which aeRWB keeps git-ignored; `279ea2cd...`), the way Test 105 keeps its approved text in
  `frontmatter/`; the step-2 routines read it by default too. When aeRWB's list changes, copy it on purpose; Test 108 shows the difference.
  The nine steps of `md/Adding_To_Bible_Test_Class.md` (MaxTests 108, 108 expected values, Case 108 in the four Select Case blocks with
  a hint, RunTest (108)). Compiles (`compile-check.vbs`). **Test before fix, on copies:** the docm before step 2 gives **645**, the docm
  now **0**, the docm now with one unlisted "Lord" styled in memory (Gen 15:2, the title) **1**. Parity: 108 NOT PORTED (the only one);
  the add-in port follows once Test 108 is live.
- **RT-166 clean-up DONE in the same change:** the six `src` files are pure ASCII (U+FFFD from lost curly quotes, apostrophes and dashes
  replaced by context; the six report strings now print `'` and `-`; `§` -> `section`; the arrow -> `->`; `O(n²)` -> `O(n^2)`);
  `tools/check-ascii-baseline.json` ceilings emptied (`--update`), so any non-ASCII byte in `src` is refused; `normalize_vba.py` on a
  copy of `src`: 0 warnings.
- **Test 108 LIVE 2026-12-06 (✅):** owner's import; `? CountDivineNamePlaceMismatches` 0; **RUN_THE_TESTS 108 of 108 PASS** (session
  20261206-102817, 824 s; docm saved 10:11:45, `9a603b25...`). The export left `src` as committed (no casing churn, ASCII guard OK).
  `normalize_vba.py` now repeats its WARNING lines after the per-file list and ends with "Warnings: N" (owner 2026-12-06: the
  RT-166 warnings had scrolled away unseen); its 21 tests pass.
- **Next:** the add-in port of Test 108 (aeBibleAddin; parity shows 108 NOT PORTED; ask before every commit there); then K-12 step 5,
  the export (`LORD` in the plain formats, `\nd` in USFM/USX, `<divineName>` in OSIS, small caps in the EPUB; the first full export
  run also proves the Pass 4c conversion and the purge); the appendix and Reader notes; the re-pin and the pilots.
- **Add-in port of Test 108 (✅ A `f6723d0`, 2026-12-06)**; Tests 105/108 ports learn `{dn}` and count verse runs only (✅ A `516435d`).
- **K-12 step 5, the export (✅ B `7a57514`, R `dba9306`, 2026-12-06):** Pass 4c converts `DivineNameEmphasis` -> `DivineName`, Pass 9
  (`py/verify_char_style_change.py`) accepts it; aeRWB writes `LORD` / `\nd` / `<char style="nd">` / `<divineName>` /
  `L<span class="sc">ORD</span>` (818 tests). Reader notes 2 and 6 (✅ R `8fd5940`, `f78ae5e`).
- **The Names of God appendix (✅ B `431b01f`, 2026-12-06):** 18 LORD places in `DivineName` (`{dn}` spans in
  `frontmatter/rwb-back-matter.txt`; Test 105 compares them; `ApplyBackMatterDivineNames`); the owner's edits (five names, draft A, the
  "later edition" paragraph deleted) and soft hyphens; baselines Test 16 33877, Test 102 7556; **108 of 108** (docm `d03c17d7`).
- **K-12 COMPLETE in the docm (✅ 2026-12-06):** 645 verse places + 18 appendix places.
- **US pilot 6 published (✅ 2026-12-07, `pilot-v1.1.1-6`, RadiantWordBible `9331570`):** steps 0 to 11 OK; docx `b7dd6b21`, PDF
  `b9546283`, text fingerprint `21d08ca5` (574 verses only Lord -> LORD + the 11 K12-D verses); the owner-approved re-pin (R `5f7c716`)
  and the `rwb.txt` promote (R `2c605d0`). Offline docx inspection clean (645 verse runs all "Lord", 18 appendix runs, no unknown style,
  `DivineNameEmphasis` and `EmphasisBlack` gone). Q&A in aeBibleAddin `rvw/Code_review 2026-12-04.md` (A `8132910`).
- **FU-149 (✅ R `78799ee`, 2026-12-07):** the re-pin had not promoted `rwb.txt` (step 9 refused, nothing published): a US re-pin now
  always promotes and step 5 checks the aeRWB copy against the set; 821/821.
- **Next (Kindle):** ⚪ the EPUB rebuilt from the pilot 6 docx (`npm run rwb.epub`); ⚪ K-4 epubcheck as a step; ⚪ K-2 `--targets`;
  ⚪ K-6; ⚪ K-7. Before the v1.2.6 add-in release: ⚪ the add-in style lists gain `DivineName`/`DivineNameEmphasis`, ⚪ a check test
  against VBA `GetApprovedStyles`, ⚪ an automatic docx inspection as a pilot step. The live list: aeBibleAddin
  `rvw/Code_review 2026-12-04.md` section 0.0.
