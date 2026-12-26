# aeRibbon — Build Instructions

> Production build steps for the Radiant Word Bible navigation ribbon
> template (`aeRibbon.dotm`). See `md/aeProductionRibbonPlan.md` for
> background.

## Prerequisites

- Microsoft Word 365 (Windows).
- Macro-enabled file format (`.dotm`).
- VBA editor (Alt+F11) accessible.
- WSL + Python 3 (for the trim + ribbon-XML injection scripts).
- A fresh dev export: run `wsl python3 py/ribbon_export_trim.py` from the
  repo root. This must complete successfully and produce
  `aeRibbon/src/` + `aeRibbon/RoutineLog.md` with no warnings.
  Afterwards `wsl python3 -I py/ribbon_export_trim.py --check` must end with
  `CHECK OK` (it writes nothing and lists each file that would change).
- **Known drift to carry into the next ribbon release (aeRibbon `1.0.1`, task
  V-1 of aeBibleAddin `rvw/Code_review 2026-10-20.md`; FU-180, owner
  2026-12-26: kept until then).** Until 2026-12-26 `--check` did not check (it
  rewrote `aeRibbon/src` and exited 0). The fixed check finds `aeRibbon/src`
  (the 1.0.0 record, `8c61334`) behind `src/` in two files, with no change in
  behaviour: `aeRibbonClass.cls` (`para.style` and `r.Find.style` re-cased to
  `Style`, which VBA ignores; three comments now ASCII: the arrow written as
  `->`, the section sign as `section`, `end-of-doc` as `end-of-Doc`) and
  `basSBL_VerseCountsGenerator.bas` (2 blank lines removed). The trim of the
  next release regenerates both; import them with the rest of `aeRibbon/src`.
  The pre-commit hook warns (does not refuse) while the drift is there.

## Files going into the template

From `aeRibbon/src/`:

| File | Origin | Trim status |
|---|---|---|
| `basBibleRibbonSetup.bas`        | dev `src/` | trimmed via call-graph (see RoutineLog) |
| `basRibbonDeferred.bas`          | dev `src/` | as-is (all-public, all reachable) |
| `basSBL_VerseCountsGenerator.bas`| dev `src/` | trimmed (keeps `GetVerseCounts` + helper; drops generators) |
| `basUIStrings.bas`               | dev `src/` | as-is |
| `aeBibleCitationClass.cls`       | dev `src/` | trimmed |
| `aeRibbonClass.cls`              | dev `src/` | trimmed |
| `basImportWordRibbonGitFiles.bas`| hand-authored directly in `aeRibbon/src/` (not routed through the dev-src trim pipeline — it isn't reachable from any ribbon callback, so the trim would drop it anyway) | build tool, ships in the template but is not part of the ribbon's own callback surface |

`basImportWordRibbonGitFiles.bas` is the template's own build-bootstrap module —
see "Step 3" below. It is imported **once**, manually; every rebuild after that
is a single macro call, not a file-by-file re-import.

Files intentionally **not** included:

- `aeBibleClass.cls` — test-runner class; 0/85 routines reachable from
  any ribbon callback. Confirmed by call-graph trim.
- `ThisDocument.cls` — Word manages the template's own `ThisDocument`
  (decision §7.2 in `md/aeProductionRibbonPlan.md`).
- All other modules in `src/` — author/maintainer tooling, tests,
  generators (full list in §2.2 of the plan).

The production document model lives in `aeRibbonClass` +
`aeBibleCitationClass` (+ `GetVerseCounts` for verse counts data).

From `aeRibbon/template/`:

- `customUI14.xml` — copy of `customUI14backupRWB.xml`.

`ThisDocument.cls` is **not** in `aeRibbon/src/`. The template's own
`ThisDocument` is created by Word; if a `Document_Open` body is ever needed
in future versions, paste it into the template's `ThisDocument` manually
during build.

**Add the SPDX dual-license header to the template's `ThisDocument`.**
Because Word creates the template's `ThisDocument` fresh, it does **not**
carry the dual-license header that every other module ships with. To keep
the built `.dotm` source uniformly licensed, paste this block (from
`src/ThisDocument.cls`) below the `Option Explicit` line in the template's
`ThisDocument` during build:

```vb
'Copyright (c) 2025-2026 Peter F. Ennis
'SPDX-License-Identifier: LGPL-3.0-or-later OR LicenseRef-adaept-Commercial
'DUAL-LICENSED. You may use this file under EITHER of:
'  (1) the GNU Lesser General Public License, version 3.0 or (at your option)
'      any later version  -  https://www.gnu.org/licenses/lgpl-3.0.txt ; OR
'  (2) a commercial / proprietary license available from adaept (Peter Ennis),
'      permitting use in closed-source / proprietary works WITHOUT the LGPL
'      copyleft obligations. Contact the copyright holder for commercial terms.
'As the sole copyright holder, adaept may license this file under either option.
'This library is distributed WITHOUT ANY WARRANTY; without even the implied
'warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
```

**Caveat — the header is stripped on re-export.** `ThisDocument` is a
build-step paste, not a clean import, so exporting it from Word (e.g. to
refresh `src/ThisDocument.cls`) drops this comment block. After any such
round-trip, re-add the header to `src/ThisDocument.cls` (and to the
template's `ThisDocument`) before committing — it is the only `.cls` that
does not survive a Word export with its header intact.

## Build steps

### Fast path — start from step 3 when preconditions hold

On a rebuild (anything after the very first build), steps 1–2 are usually
already done. Skip them and start at **step 3 (Import VBA modules)** when
**all three** of these are true:

- `aeRibbon/src/` contains exactly the **4 `.bas` + 2 `.cls`** files the
  trim pipeline produces, plus the hand-authored
  `basImportWordRibbonGitFiles.bas` (5 `.bas` + 2 `.cls`, 7 files total) —
  listed in "Files going into the template" above (no more, no less).
- `aeRibbon/template/aeRibbon.dotm` already exists.
- `aeRibbon/template/customUI14.xml` is byte-identical to the repo-root
  `customUI14backupRWB.xml` — i.e. no ribbon-XML change since the last
  build. Quick check from the repo root:

  ```bash
  wsl diff -q aeRibbon/template/customUI14.xml customUI14backupRWB.xml
  ```

  Silent output = identical; skip step 2. Any diff = run step 2.

If any precondition fails, run the full sequence from step 1. In
particular: if `aeRibbon.dotm` is missing, do step 1; if the ribbon XML
has changed, do step 2.

1. **Create the template.** In Word 365: File → New → Blank document →
   File → Save As → choose **Word Macro-Enabled Template (`*.dotm`)** →
   save as `aeRibbon/template/aeRibbon.dotm`. Close Word.

   **Important — re-opening the template for editing.** Once the
   `.dotm` exists, do **not** double-click it in Explorer to edit it.
   Double-clicking a `.dotm` tells Word to create a *new transient
   document from the template* (the title bar reads "Document1"); your
   edits will be saved by the VBA editor into the template anyway, but
   the workflow is confusing and the main Word "Save" prompts for
   Document1 (the wrong file). Instead:
   - **Right-click** `aeRibbon.dotm` in Explorer → **Open** (capital O,
     the option above "New"). This opens the template itself for editing
     — title bar reads `aeRibbon.dotm`.
   - Or, in Word: File → Open → navigate to `aeRibbon.dotm`. Same
     result.

2. **Inject ribbon XML.** From repo root:

   ```bash
   wsl python3 py/inject_ribbon.py aeRibbon/template/aeRibbon.dotm
   ```

   The script always reads `customUI14backupRWB.xml` at the repo root.
   `aeRibbon/template/customUI14.xml` is a tracked snapshot of that file;
   keep them in sync (the trim/release pipeline copies one to the other).
   (Per `[[feedback_ribbon_injector]]` — never use RibbonX Editor for this
   project; it has a known load bug.)

3. **Import VBA modules.**

   **One-time bootstrap (first build only, or if the importer module is ever
   missing/deleted).** Open `aeRibbon.dotm` in Word, then Alt+F11. In the VBA
   editor: File → Import File... → select
   `aeRibbon/src/basImportWordRibbonGitFiles.bas` only. This is the only file
   you ever import by hand.

   **Every rebuild after that (including this one, if the bootstrap module is
   already present):** in the VBA editor's Immediate window (Ctrl+G), run:

   ```vb
   ImportAllRibbonVBAFiles
   ```

   **Verified working (2026-09-18), first live run:** stamped
   `RIBBON_VERSION = "1.0.0+9689917"` correctly, confirmed via
   `? RIBBON_VERSION` and `? ThisDocument.CustomDocumentProperties("aeRibbonVersion").Value`
   in the Immediate window — both printed the expected string; compiled clean.

   This single macro call:
   - **Deletes every other module/class** currently in the template (asks
     for confirmation first, lists what will be removed) — closes the gap
     this doc used to leave implicit: previous builds relied on the
     operator remembering to clear stale modules before re-importing.
   - **Re-imports every `*.bas`/`*.cls`/`*.frm` found in `aeRibbon/src/`** —
     whatever `py/ribbon_export_trim.py` most recently produced, no
     hand-picked file list to keep in sync with the table above. Adding a
     new file to the trim output later needs no change to this module.
   - **Auto-stamps `RIBBON_VERSION`** (in `basBibleRibbonSetup`'s live
     `CodeModule`) **and the `aeRibbonVersion` custom document property**,
     both read straight from `aeRibbon/VERSION` — replaces the manual
     find-the-line-and-retype-it step and the manual Immediate-window
     property-add step below (kept as a documented fallback in case the
     importer itself needs debugging).

   After it finishes, verify in Project Explorer that the two `.cls` files
   landed under **Class Modules** and the `.bas` files under **Modules**. If
   a `.cls` lands under Modules, the file has LF-only line endings — re-run
   `py/ribbon_export_trim.py` (it forces CRLF) and re-run
   `ImportAllRibbonVBAFiles`.

   Do **not** import `ThisDocument.cls` (it isn't present, and
   `ImportAllRibbonVBAFiles` does not touch it either — see the module's own
   header comment). If you add a `Document_Open` body to the template's
   `ThisDocument`, paste the SPDX dual-license header into it by hand — see
   "Files going into the template" above.

   **Manual fallback (only if the importer macro is unavailable or you need
   to diagnose it), unchanged from the pre-automation process:**
   - In the VBA editor: File → Import File... — multi-select supported.
     Import order does **not** matter (VBA resolves references at compile
     time, not import time).
   - The current `aeRibbon/src/` set is **4 `.bas` + 2 `.cls`** (6 files, plus
     the importer module itself): `basBibleRibbonSetup.bas`,
     `basRibbonDeferred.bas`, `basSBL_VerseCountsGenerator.bas`,
     `basUIStrings.bas`, `aeBibleCitationClass.cls`, `aeRibbonClass.cls`.
     Match against the "Files going into the template" table above.

4. **Stamp the version.** Already done — `ImportAllRibbonVBAFiles` (step 3
   above) stamps both `RIBBON_VERSION` and the `aeRibbonVersion` custom
   document property automatically from `aeRibbon/VERSION`. Nothing to do
   here on the normal path. If you used the manual fallback in step 3
   instead, do the manual stamp now — see G6's "manual fallback" below.

5. **Compile.** In the VBA editor: Debug → Compile VBAProject. Resolve
   any errors before proceeding. There must be zero compile errors.

6. **Save and close.** File → Save in Word.

7. **Smoke-check load.** This is Gate G7 — see "G7 — empty host docx
   smoke" under "Gate procedures" below for the full, current procedure
   (Startup-folder attach method, what to do after, and the G8 handoff
   warning). Not repeated here to avoid the two copies drifting out of
   sync with each other again.

8. **Release record.** Append a row to `aeRibbon/RELEASES.md` with:
   version, build date, dev SHA (from `git rev-parse --short HEAD`),
   QA gate results, and SHA-256 of the `.dotm`:

   ```bash
   sha256sum aeRibbon/template/aeRibbon.dotm
   ```

   Copy the built `.dotm` and the `RoutineLog.md` snapshot into
   `aeRibbon/releases/<version>/`.

## Gate procedures — finishing v1.0.0

These steps pick up after the build (steps 1–8 above) and walk through
the remaining gates in order: **G6 finish → G7 → G8**.

### Attaching the template — choose one method

The ribbon tab only appears when `aeRibbon.dotm` is **loaded by Word**.
Two options:

- **Global template via Startup folder (recommended for the
  Editor/Developer's test loop).** Copy `aeRibbon.dotm` to
  `%APPDATA%\Microsoft\Word\STARTUP\` and restart Word. The template
  loads automatically in every Word session; the **Radiant Word Bible**
  ribbon tab appears whenever any Word document is open. No per-document
  attachment needed.
- **Per-document attachment (use this later when shipping to the
  author).** Open the target `.docx`, then File → Options → Add-ins →
  Manage: **Templates** → Go → in the "Templates and Add-ins" dialog,
  click **Attach...** next to "Document template" → select
  `aeRibbon.dotm` → OK. The ribbon appears only when that specific
  document is open.

The Startup-folder method is recommended below; both produce the same
runtime behaviour.

### G6 finish — version constants

The compile sub-check is already green from the build steps. Two
artefacts still need to land for G6 to close — **both are now stamped
automatically by `ImportAllRibbonVBAFiles`** (step 3 above) as part of the
normal rebuild. Re-run **Debug → Compile VBAProject** after it finishes —
must stay green — then spot-check via the Immediate window:

```vb
? RIBBON_VERSION
? ThisDocument.CustomDocumentProperties("aeRibbonVersion").Value
```

Both should print the current `aeRibbon/VERSION` string. The manual steps
below are the pre-automation process — kept as a documented fallback for
diagnosing the importer itself, not the normal path anymore. Wherever
`<version>` appears below, substitute the current contents of
`aeRibbon/VERSION` — deliberately not hardcoded here, since a literal
example value goes stale the moment `VERSION` next bumps (as happened to
this section before).

1. **`RIBBON_VERSION` constant — set the value for this release (manual
   fallback).**

   The declaration line is **already present** at the top of
   `basBibleRibbonSetup` (carried from `src/` through the trim
   pipeline):

   ```vb
   Public Const RIBBON_VERSION As String = ""
   ```

   In the VBA editor, open `basBibleRibbonSetup`, find that line, and
   set the value to match `aeRibbon/VERSION` for this build:

   ```vb
   Public Const RIBBON_VERSION As String = "<version>"
   ```

   Re-run **Debug → Compile VBAProject** — must stay green.

   Note: this is a per-build edit of the **template's** copy of the
   module. Do not commit a populated value back into `src/` — that
   line stays as the empty-string sentinel, ready to be set by the
   next release's build. `aeRibbon/VERSION` is the source-of-truth
   for which string to paste.

2. **Custom document property `aeRibbonVersion` (manual fallback).**

   The "Advanced Properties" entry under File → Info → Properties has
   been removed in current Word 365 builds. Use the VBA Immediate
   window instead — it's version-independent and writes the same
   underlying property.

   - With `aeRibbon.dotm` open, press Alt+F11 → Ctrl+G (Immediate
     window).
   - Paste this single line and press Enter (silent success - the
     Immediate window shows no output on a successful Add):

     ```vb
     ThisDocument.CustomDocumentProperties.Add Name:="aeRibbonVersion", LinkToContent:=False, Type:=msoPropertyTypeString, Value:="<version>"
     ```

   - Verify by pasting:

     ```vb
     ?ThisDocument.CustomDocumentProperties("aeRibbonVersion").Value
     ```

     The Immediate window should print `<version>`. If it raises
     **runtime error 5** the property was never added - re-run the
     `Add` line above, then re-run the `?` query.
   - **Save from the VBA editor**, not from Word: in the VBE, File →
     Save (or Ctrl+S). This saves the **template** that owns the VBA
     project — i.e. `aeRibbon.dotm`. Word's main File → Save would
     prompt to save the visible document, which (if you opened the
     `.dotm` by double-click) is a transient "Document1" you don't want
     to keep.
   - If you opened the `.dotm` correctly (right-click → Open or File →
     Open), Word's title bar reads `aeRibbon.dotm` and main File →
     Save also works — both routes write to the same template.
   - Close VBE, then close Word. If Word prompts to save Document1
     (only when you opened via double-click), click **Don't Save** —
     Document1 is the transient new-doc-from-template and isn't part
     of the build.

   Re-running the `Add` line on the same template raises error 5
   ("property already exists") - that's expected on a rebuild. To
   replace an existing value:

   ```vb
   ThisDocument.CustomDocumentProperties("aeRibbonVersion").Value = "<version>"
   ```

3. **Stage the template for Word to load.**
   - Copy `C:\adaept\aeBibleClass\aeRibbon\template\aeRibbon.dotm` to
     `%APPDATA%\Microsoft\Word\STARTUP\` (open Explorer, paste
     `%APPDATA%\Microsoft\Word\STARTUP\` into the address bar, then
     paste the file). Or use the per-document method described above.
   - **Critical workflow rule:** the STARTUP-folder copy is a
     **deployment artefact**, not an editing target. The canonical
     source-of-truth is always `aeRibbon\template\aeRibbon.dotm`. If
     both copies are present and you right-click → Open the canonical,
     Word loads both at once and you will see **two "Radiant Word
     Bible" tabs**. They look identical, but each is bound to a
     different VBA instance - a real footgun for testing.
   - **Before any further template edit:** delete the STARTUP-folder
     copy, then open the canonical. **After saving:** close Word,
     re-copy the freshly-saved canonical back into STARTUP if you want
     it auto-loaded for the next docx smoke test. Never have both
     copies present at the same time.

G6 closes when steps 1–3 are done and the next Word session loads the
template without error.

### Note: `LogHeadingData` Path-not-found at template load

If the template-load ever raises `Error 76 (Path not found) in procedure
LogHeadingData of Class aeRibbonClass`, the `.dotm` is carrying a
pre-2026-05-12 copy of `aeRibbonClass`. Cause: `LogHeadingData` writes a
diagnostic CSV at `ActiveDocument.Path & "\rpt\HeadingLog.txt"`; any host
folder without an `rpt\` subfolder hit a hard error 76. Fixed in
`src/aeRibbonClass.cls` 2026-05-12 with a one-line guard. Resolution: in
the VBA editor, **Remove `aeRibbonClass`** (don't export) and re-import
`aeRibbon/src/aeRibbonClass.cls`, Compile, Ctrl+S, close, re-open.

The same fix benefits any dev `.docm` hosted in a folder without `rpt\`.
Re-import `src/aeRibbonClass.cls` into the dev `.docm` files per
`sync/session_manifest.txt`.

### G7 — empty host docx smoke

Verifies the template loads and the ribbon tab renders. **No
navigation is tested here** — the host docx has no Bible content.

1. **Create `aeRibbon-host.docx`** (one-time) per
   `aeRibbon/docx/README_host_docx.md`:
   - Word → File → New → Blank document.
   - Paste this single paragraph as the only content — deliberately
     generic, no specific filename (the production docx's name may
     change; this fixture shouldn't need re-authoring when it does):
     > Attach `aeRibbon.dotm` (see `aeRibbon/BUILD.md`'s "Attaching the
     > template"), then open the current production Bible `.docx` to
     > see the **Radiant Word Bible** ribbon tab in context.
   - File → Save As → Word Document (`*.docx`) →
     `C:\adaept\aeBibleClass\aeRibbon\docx\aeRibbon-host.docx`.
   - Close Word.

2. **Attach the template.** Use the **Startup-folder method** (see
   "Attaching the template" above) — not the per-document
   Templates-dialog method the paragraph above might otherwise suggest.
   Reason: Startup-folder attachment is global (applies to every
   document in the session, including G8's production docx, with no
   re-attaching), whereas per-document attachment only affects the one
   `.docx` it was set on and — if saved — permanently embeds a
   machine-specific template path into that file. Copy `aeRibbon.dotm`
   to `%APPDATA%\Microsoft\Word\STARTUP\` before continuing.

3. **Run the smoke check.**
   - Start a fresh Word session (so the Startup-folder template
     re-loads cleanly).
   - Open `aeRibbon-host.docx`.
   - **Expected:**
     - No error dialog.
     - **Radiant Word Bible** tab appears in the ribbon.
     - Pressing **Alt** shows the tab keytip `Y2`.
     - Pressing `Alt, Y2` switches to the tab; controls render
       (selectors visible but disabled — no Bible structure in the docx
       to navigate).
   - Open the VBA editor (Alt+F11) → Immediate window (Ctrl+G). Confirm
     load messages from `RibbonOnLoad` and `AutoExec` appear (these are
     `Debug.Print` statements in the source).
   - **Close `aeRibbon-host.docx` without saving.** With the
     Startup-folder method, nothing document-specific changed — there's
     nothing worth keeping. (If you used per-document Attach instead,
     saving would bake a machine-specific template path into this
     fixture — another reason not to.)

4. **Record the result** in
   `aeRibbon/releases/<version>/BUILD_RECORD.txt` (per the current
   `aeRibbon/VERSION` — create the folder/file if this version hasn't
   been recorded before; do not append new results into an older
   version's file):
   - Tab appeared: yes/no
   - RibbonOnLoad printed: yes/no
   - AutoExec printed: yes/no
   - Any error dialogs: paste verbatim or "none"

G7 closes when all three "expected" items are met and there are no
error dialogs.

**Before moving on to G8:** G8 uses a *different* file (the production
Bible `.docx`), and that file is not safe to open straight after a
Save-As. Every fresh Save-As from the dev `.docm` carries an orphaned
`customUI/customUI14.xml` with no macros behind it — opening it directly
triggers "the macro can't be found" **six times** and the ribbon fails to
load (a known, expected artifact of Save-As, not a bug — see step 4a
below). Run the full "Producing the production Bible `.docx`" procedure
(Save-As → `py/strip_ribbon.py` → guard must return nothing) **before**
opening it, every time, even if a same-named file already exists from an
earlier session.

### G8 — production Bible docx navigation smoke

This is the **real navigation test** against an actual Bible `.docx`
produced for this release.

1. **Produce the production Bible `.docx`** (per the next section,
   "Producing the production Bible `.docx`"). This is a manual
   Save-As from the dev `.docm`. Drop the result at
   `C:\adaept\aeBibleClass\aeRibbon\docx\Word-Bible.docx`.

2. **Open the docx in a fresh Word session.**
   - **Expected: no macro-security warning.** This is the architectural
     claim of the dotm/docx split — the docx must be code-free. If a
     macro warning appears, the docx is not actually code-free and G8
     fails immediately; fix the Save-As step (Word may have offered
     "macro-enabled" by mistake) before continuing.
   - The **Radiant Word Bible** tab appears (template loaded via
     Startup folder).
   - Book selector is enabled.

3. **Run the navigation checklist** from `aeRibbon/QA_CHECKLIST.md`
   §G8. Highlights:
   - **Mouse path:** click Book, type `Jn`, click Chapter, type `3`,
     click Verse, type `16`, click **Go**. Cursor must land at
     John 3:16.
   - **Keyboard path:** `Alt, Y2, B`, `Jn`, Tab, `3`, Tab, `16`, Tab,
     Enter. Cursor must land at John 3:16.
   - **Next Book:** `Alt, Y2, ]` — advances one book and navigates.
   - **Next Chapter:** `Alt, Y2, .` — advances within current book.
   - **Boundary at Revelation 22:21:** `Alt, Y2, >` shows last-verse
     message in status bar (no nav).
   - **Boundary at Genesis 1:1:** `Alt, Y2, [` shows first-book
     message.
   - **New Search:** `Alt, Y2, S` resets to NoSelection state;
     Chapter/Verse rows disable.
   - **About:** `Alt, Y2, A` opens the About dialog showing
     `RIBBON_VERSION`.

4. **Record results** in
   `aeRibbon/releases/<version>/BUILD_RECORD.txt` (per the current
   `aeRibbon/VERSION` — same file G7 step 4 wrote to, so G7 and G8
   results for this build land in one place) — one line per
   QA_CHECKLIST item, plus the SHA-256 of `aeRibbon.dotm` (`wsl
   sha256sum aeRibbon/template/aeRibbon.dotm`).

5. **Append the release row** to `aeRibbon/RELEASES.md` and tag:

   ```cmd
   git tag v<version>
   ```

G8 closes when every navigation item passes and the BUILD_RECORD +
RELEASES row + tag are committed.

6. **Clean up the Startup-folder copy.** Delete
   `%APPDATA%\Microsoft\Word\STARTUP\aeRibbon.dotm` now that G7/G8 are
   done — it is a disposable deployment artefact regenerated by this
   build procedure (steps 1-3 above), not something that should persist
   for day-to-day VBA dev work on the SSOT `.docm`. Leaving it installed
   causes a duplicate "Radiant Word Bible" tab the next time a dev
   `.docm` (which carries its own embedded ribbon per the dotm/docx
   split) is opened — confirmed 2026-09-19. `ThisDocument.cls`'s
   `CheckForConflictingRibbonAddIn` (added 2026-09-19) catches this and
   offers to delete it automatically if it's ever left behind anyway.

## Producing the production Bible `.docx`

Per plan §7 decision 5, this is a **manual step** owned by the
Editor/Developer (Option 1).

1. Open the current dev `Peter-USE REFINED English Bible CONTENTS.docm`
   in Word 365.
2. File → Save As → choose **Word Document (`*.docx`)** as the format.
   Word will warn that VBA will be removed — that is the desired outcome:
   the production document must be code-free so the author can open it
   for comments-only review without macro-security prompts.
3. Save as `aeRibbon/docx/Word-Bible.docx` (deliberately generic — the "Radiant
   Word Bible" name/content is owned by the separate `aeRWB` repo; this
   ribbon-testing fixture should not reuse that name until the relationship
   between the two projects is fully resolved).
4. Verify by reopening: no macro-security banner appears; the Bible
   content is intact.
4a. **Guard (added 2026-09-12, do not skip):** the "no macro-security
    banner" check above only catches a `.docx` that still carries
    `vbaProject.bin`. It does **not** catch a `.docx` that has the VBA
    project correctly stripped but still carries a document-embedded
    Ribbon customization with no code behind it — a real failure hit in
    the `aeBibleAddin` JS-port project's own test fixture (a `.docx`
    derived this same way popped "the macro can't be found" 6 times on
    every open). Run:

    ```bash
    unzip -l "aeRibbon/docx/Word-Bible.docx" | grep -i customUI
    ```

    Must return nothing. If it matches, **do not ship this `.docx`.**
    This is expected on every Save-As, not a one-off mistake to reset:
    `py/inject_ribbon.py` deliberately embeds `customUI/customUI14.xml`
    directly into the dev `.docm` (its own docstring: *"this is the
    dev-side flow used for the existing Bible .docm files"*), as a
    convenience so the ribbon shows without attaching `aeRibbon.dotm` as
    a global template during development. There is no Word setting that
    controls this (the Customize Ribbon dialog only manages Word's own
    built-in ribbon, not a document's embedded RibbonX part) — Save-As
    strips `vbaProject.bin` because that's what "remove macros" means,
    but has no reason to touch an unrelated OOXML part like `customUI/`.
    **Fix: run `py/strip_ribbon.py`** (the inverse of `inject_ribbon.py`,
    added 2026-09-12) on the produced `.docx`, then re-run the guard
    above — it should return nothing on the second pass:

    ```bash
    wsl python3 py/strip_ribbon.py aeRibbon/docx/Word-Bible.docx
    ```
5. The Editor/Developer attaches `aeRibbon.dotm` once on their machine
   (File → Options → Add-ins → Templates) and runs Gate G8 against this
   `.docx`. The same template can be shipped to the author later for
   their own attach step.

See `adaept5tudio/docs/aeBibleClass-word-addin-conversion-plan.md` §10 for
the fuller version-tracking procedure tying this artifact to a specific
`aeBibleAddin` (JS taskpane) release and an archived copy of the source
`.docm` — this section covers only the docx-production step itself.

This is expected to be re-run for every release until the
build/test loop stabilises. If/when the manual step becomes a release
pain point, revisit plan §7 decision 5 to consider automating via Word
COM (Option 2).

## Re-building after a dev-source change

The export gateway is **idempotent**:

1. `git pull` / sync dev changes into `src/`.
2. `wsl python3 py/ribbon_export_trim.py` — regenerates `aeRibbon/src/`
   and `aeRibbon/RoutineLog.md`.
3. `git diff aeRibbon/` shows the actual production-surface impact of
   the dev change.
4. Re-run steps 1–8 above for a fresh `.dotm`.

## Code signing

Deferred for v1.0.0 (per plan §7 decision 3). Users enable macros via the
Word Trust Center on first open. Candidate for a later MINOR release if a
cert becomes available.
