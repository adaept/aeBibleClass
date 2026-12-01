Attribute VB_Name = "basBibleOnlyExport"
Option Explicit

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

' ============================================================================
' basBibleOnlyExport
' ----------------------------------------------------------------------------
' DRAFT - 2026-10-07. Written against
' adaept5tudio/rvw/Plan_radiant_word_bible_fork_2026-10-06.md (Passes 1-8).
' This is hand-written VBA source that has never been compiled - I cannot
' run the VBE's compiler. Per this codebase's manual-cycle convention
' (see EDSG and [[feedback_docm_manual_vba_import_convention]] in memory),
' the only valid path from here is: import via ImportAllVBAFiles, Debug ->
' Compile Project, fix anything that doesn't compile, export the
' now-compiling project back out (that export - not this file - becomes
' the authoritative source), then run against a DISPOSABLE DUPLICATE of
' the production docm, never the original directly.
'
' Produces a scripture-only fork of the full Study Bible manuscript:
' strips footnotes, front matter, and per-book author commentary; keeps
' the Bible text itself plus the Bible Index (regenerated with corrected
' page numbers). See the plan Doc's "Iteration methodology: break / pause
' / add-test" section - this WILL halt on its first run or two; that is
' expected, not a bug to route around.
'
' Halt discipline: every pass checks a specific condition and, on failure,
' calls HaltExport (sets m_haltFired = True, Debug.Prints the reason) and
' returns immediately. ExportScriptureOnlyDocx checks m_haltFired after
' every pass and stops the whole run without closing or saving the
' working duplicate, so it stays open mid-state for inspection - never
' catch-and-continue, per the plan's explicit methodology.
'
' KEEP / STRIP taxonomy (GetScriptureOnlyStyles / GetIndexRegenStyles /
' GetScriptureStripStyles below) is deliberately NOT sourced from
' basTEST_aeBibleConfig.GetApprovedStyles() - that array is the
' project-wide taxonomy and contains most of the STRIP targets; reusing
' it here would conflate "approved somewhere in aeBibleClass" with
' "survives this fork," which are different questions.
'
' Bible Index handling (Task A/B, 2026-10-07 - see the plan Doc): both
' Bible Index tables (Old Testament, New Testament; 66 BibleIndexList
' rows total) live inside Section 5 of the original docm, alongside
' ~170 OTHER paragraphs of legitimately-STRIP Introduction/Author*/
' Topical-Index content sharing that same section. So this does NOT
' simply keep-or-strip Section 5 wholesale - Pass 3 keeps
' BibleIndexEyebrow/BibleIndex/BibleIndexList by style name, plus (via a
' table-membership rule) any OTHER paragraph that happens to sit inside
' a Table containing at least one BibleIndexList row (that table's own
' structural BodyText spacer paragraphs - BodyText is legitimately STRIP
' everywhere else in the document, so this has to be membership-based,
' not a blanket style exception). Section 5 survives Pass 5's section
' collapse, shrunk down to just the two tables - no new section or
' Table.Add is needed; Pass 6 patches the 66 existing rows' page numbers
' in place.
'
' DocVariable audit (Task C, 2026-10-07): confirmed via direct read-only
' inspection of the live docm's OOXML parts that there is no DocVariable
' usage anywhere in it (zero w:docVar entries, zero DOCVARIABLE field
' codes, across all 160 XML parts). Nothing to migrate or remove here;
' this module's own page-number patching (Pass 6/8) does not read or
' write ActiveDocument.Variables at all.
' ============================================================================

Private m_haltFired As Boolean
Private m_report As String          ' accumulated run log, written to rpt\ at exit
Private m_issues As Long            ' Count of halts/errors/failed post-save steps
Private m_reportFolder As String    ' folder whose rpt\ receives the report
Private m_docxOutputFolderError As String  ' RT-146e: why ScriptureDocxOutputFolderFor refused the setting
Private m_exportRunning As Boolean     ' RT-146e: True between the start and the exit of ExportScriptureOnlyDocx
Private m_runStart As Double        ' Timer at run start (seconds since midnight)
Private m_lapStart As Double        ' Timer at the end of the previous lap
Private m_timings As String         ' per-pass timing table, appended to the report
Private m_lastPagesIn As Double     ' cumulative OS pages-read-from-disk at the previous lap
Private m_totalPagesIn As Double    ' pages read from disk during this run
Private m_minFreeMB As Double       ' lowest free physical memory seen at a lap (MB)
Private m_rsidWas As Boolean        ' RT-40: Options.StoreRSIDOnSave before the export changed it
Private m_rsidChanged As Boolean    ' RT-40: True while the export holds Options.StoreRSIDOnSave off
Private m_snapshotPath As String    ' RT-98 (FU-62): the "before" snapshot Pass 9 compares with; "" when none was made

Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

' ==========================================================================
' GetScriptureOnlyStyles
' ==========================================================================
' The actual scripture-text KEEP list - the styles that make this a Bible
' at all. Does not include the Bible Index styles (see
' GetIndexRegenStyles) - those are front matter, not scripture, kept for
' a different reason (regenerated page numbers, not narrative content).
' BookHyperlink is deliberately NOT listed (v1.1, 2026-10-21): it is a
' character style, so it never classifies a paragraph here, and it is purged
' from the export by design (GetPurgeStyles); the Lock Hyperlinks "style not
' found" message on the RWB is expected. (EmphasisBlack and EmphasisRed are in
' both lists on purpose: kept for the sweep, then replaced and purged.)
' ==========================================================================
Public Function GetScriptureOnlyStyles() As Variant
    GetScriptureOnlyStyles = Array( _
        "Heading 1", "Heading 2", "VerseText", _
        "Chapter Verse marker", "Verse marker", _
        "Words of Jesus", "EmphasisBlack", "EmphasisRed", _
        "Psalms BOOK", "PsalmSuperscription", _
        "Selah", "PsalmAcrostic", "SpeakerLabel", _
        "RWBFrontTitle", "RWBFrontEpigraph", "RWBFrontHeading", "RWBFrontBody", _
        "RWBFrontSignature", "RWBFrontCopyright")
End Function

' ==========================================================================
' GetIndexRegenStyles
' ==========================================================================
' Front-matter content that survives Pass 3 not because it's scripture,
' but because Pass 6 regenerates it in place. See the plan Doc's Task
' A/B (2026-10-07): both Bible Index tables live in Section 5 alongside
' ~170 paragraphs of legitimately-STRIP content; these three style names
' are the only Section-5 survivors by name - everything else in that
' section strips normally. The tables' own structural BodyText spacer
' paragraphs are handled separately, by table membership, not by name
' (BodyText is legitimately STRIP everywhere else) - see
' BuildIndexTableRanges / Pass3_ParagraphSweep.
' ==========================================================================
Public Function GetIndexRegenStyles() As Variant
    GetIndexRegenStyles = Array("BibleIndexEyebrow", "BibleIndex", "BibleIndexList")
End Function

' ==========================================================================
' GetScriptureStripStyles
' ==========================================================================
' Explicit STRIP list, matching the plan Doc's scope item 1 verbatim
' (minus BibleIndexEyebrow/BibleIndex/BibleIndexList, moved to
' GetIndexRegenStyles per Task A/B). Deliberately an explicit list, not
' "everything not in KEEP" - Pass 3 halts on any paragraph style in
' neither this list nor the KEEP lists, which is the point: an
' unclassified style (drift in the taxonomy, or a genuine new defect -
' see the "Plain Text" precedent that blocked this plan before Pass 1
' could even be written) must stop the run, not get silently deleted or
' silently kept.
' ==========================================================================
Public Function GetScriptureStripStyles() As Variant
    GetScriptureStripStyles = Array( _
        "FrontPageTopLine", "TitleEyebrow", "Title", "TitleVersion", "FrontPageBodyText", _
        "BodyTextTopLineCPBB", "Acknowledgments", "AuthorBodyText", "Contents", "ContentsRef", _
        "Introduction", "TitleOnePage", _
        "AuthorListItem", "AuthorListItemBody", "AuthorListItemTab", _
        "AuthorBookRefHeader", "AuthorBookRef", "AuthorBookSections", "AuthorSectionHead", _
        "CenterSubText", "CustomParaAfterH1", "DatAuthRef", "Brief", "BodyText", _
        "Footnote Text", "Footnote Reference")
End Function

Public Sub ExportPreflight()
    Dim oShell As Object
    Dim oExec As Object
    Dim nodeVersion As String

    Debug.Print "Active document : " & ActiveDocument.FullName
    Debug.Print "Expected        : C:\adaept\aeBibleClass\Blank Bible Copy.docm"
    Debug.Print "Open documents  : " & Documents.Count & " (should be 1)"

    Set oShell = CreateObject("WScript.Shell")
    Set oExec = oShell.Exec("cmd.exe /c node --version")
    nodeVersion = Trim$(oExec.StdOut.ReadAll)
    Debug.Print "Node on PATH    : " & IIf(Len(nodeVersion) > 0, nodeVersion, "NOT FOUND - Pass 7d would fail")
    Set oExec = oShell.Exec("cmd.exe /c where node")
    Debug.Print "Node resolved to: " & Replace(Trim$(oExec.StdOut.ReadAll), vbCrLf, " | ") & " (the first one runs; check it is the install you expect)"

    Debug.Print "Missing fonts   : [" & basFontRunAudit.MissingAllowedFonts() & "] (empty is good)"
    Debug.Print "Options.StoreRSIDOnSave now: " & Options.StoreRSIDOnSave & " (the export restores this)"
End Sub

' ==========================================================================
' ExportScriptureOnlyDocx
' ==========================================================================
' Orchestrates Passes 1-8 end to end, in auto mode (no prompts). Halts
' immediately at the first failed check, leaving the working duplicate
' open and unsaved for inspection - see the plan Doc's break/pause/
' add-test methodology. Never run against the production docm directly;
' always against a disposable duplicate (sourcePath defaults to
' ActiveDocument.FullName - make that duplicate the active document
' before running this with no arguments). This Sub then makes its OWN
' internal working copy of whatever sourcePath is, so even that
' operator-made duplicate is never touched - only the internal working
' copy is mutated.
'
' Usage:
'   ExportScriptureOnlyDocx                    ' uses ActiveDocument as source
'   ExportScriptureOnlyDocx "C:\...\dup.docm"   ' explicit source
' ==========================================================================
Public Sub ExportScriptureOnlyDocx(Optional ByVal sourcePath As String, _
                                    Optional ByVal workingPath As String, _
                                    Optional ByVal destPath As String)
    On Error GoTo PROC_ERR

    m_haltFired = False
    m_snapshotPath = ""
    m_report = ""
    m_issues = 0
    m_reportFolder = ""
    m_timings = ""
    m_runStart = Timer
    m_lapStart = m_runStart
    m_totalPagesIn = 0
    m_minFreeMB = 0
    m_lastPagesIn = 0
    ' Keep Windows awake for the whole export; released at PROC_EXIT (see basKeepAwake).
    Dim keepAwakeOn As Boolean
    keepAwakeOn = StartKeepAwake
    ExportLog "  [memory] start: " & MemSnapshot()
    ExportLog "  keep-awake: " & IIf(keepAwakeOn, "ON", "FAILED (the machine may sleep on its idle timer)")

    If sourcePath = "" Then sourcePath = ActiveDocument.FullName
    Dim SourceFolder As String
    SourceFolder = Left$(sourcePath, InStrRev(sourcePath, "\"))
    m_reportFolder = Left$(SourceFolder, Len(SourceFolder) - 1)
    m_exportRunning = True

    Dim oSettings As Object
    Set oSettings = GetExportSettings()
    ' RT-146e (PB-2): the docx, the work copy and the Pass 9 snapshot go to the export folder (the setting
    ' ScriptureDocxOutputFolder; empty = the folder of the source docm, as before). The report stays in rpt\ of the source folder;
    ' the py\ steps run from the source folder.
    Dim outFolder As String
    outFolder = ScriptureDocxOutputFolderFor(SourceFolder, CStr(oSettings("ScriptureDocxOutputFolder")))
    If Len(outFolder) = 0 Then
        ExportLog "HALT: " & m_docxOutputFolderError
        GoTo PROC_EXIT
    End If
    If workingPath = "" Then workingPath = outFolder & "RadiantWordBible_work.docm"
    If destPath = "" Then destPath = outFolder & "RadiantWordBible.docx"
    ExportLog "---- RadiantWordBible export " & Format(Now, "yyyy-mm-dd hh:nn:ss") & _
        " | ExportVersion " & oSettings("ExportVersion") & " ----"
    Dim sKey As Variant
    For Each sKey In oSettings.Keys
        ExportLog "  setting " & sKey & " = " & oSettings(sKey)
    Next sKey

    ExportLog "ExportScriptureOnlyDocx: source=" & sourcePath
    ExportLog "  working copy=" & workingPath & _
        " (disposable: deleted after a clean run, kept if a run halts or has issues)"
    ExportLog "  destination=" & destPath

    ' Pass 0 - RT-35 preflight: the three allowed font families must be installed on this machine. Without them Word
    ' substitutes silently and cannot embed them (RT-31), so the export would be wrong without any error.
    Dim fontsNotInstalled As String
    fontsNotInstalled = MissingAllowedFonts()
    If Len(fontsNotInstalled) > 0 Then
        m_issues = m_issues + 1
        ExportLog "Pass0_FontsInstalled: STOPPED - not installed on this machine: " & fontsNotInstalled & ". Install them (aeRWB " & _
            "tools\rwb-export\check-fonts.ps1 explains how) and run the export again. Nothing was exported."
        GoTo PROC_EXIT
    End If
    ExportLog "Pass0_FontsInstalled: Carlito, Noto Sans and Liberation Serif are installed."

    ' Pass 1 - duplicate and open. All following passes operate on oDoc
    ' only; sourcePath is never touched.
    If Dir(workingPath) <> "" Then
        On Error Resume Next
        Kill workingPath
        On Error GoTo PROC_ERR
        If Dir(workingPath) <> "" Then
            ExportLog "ExportScriptureOnlyDocx: could not remove stale working copy at " & _
                workingPath & " - likely still open in Word from a previous halted run. " & _
                "Close it first, inspect/fix per the manual cycle, then re-run."
            GoTo PROC_EXIT
        End If
    End If

    ' Word's Document object has no SaveCopyAs method at all (that's an
    ' Excel/PowerPoint-only method - calling it on a Word Document raises
    ' "That method is not available on that object", Err 5892, confirmed
    ' 2026-10-07). VBA's native FileCopy statement is documented to refuse
    ' to copy a file that is currently open (the real cause of the earlier
    ' Err 70 "Permission denied" - sourcePath is the active document this
    ' very macro is running from). Scripting.FileSystemObject.CopyFile
    ' goes through the OS copy API directly and tolerates copying a file
    ' Word has open under its normal (non-exclusive) share mode - use that
    ' unconditionally instead of branching on whether the source is open.
    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")

    Dim diagErrNum As Long
    Dim diagErrDesc As String

    On Error Resume Next
    oFSO.CopyFile sourcePath, workingPath, True
    diagErrNum = Err.Number
    diagErrDesc = Err.Description
    Err.Clear
    On Error GoTo PROC_ERR
    If diagErrNum <> 0 Then
        ExportLog "ExportScriptureOnlyDocx: FileSystemObject.CopyFile failed - Err " & _
            diagErrNum & ": " & diagErrDesc
        GoTo PROC_EXIT
    End If

    Dim oDoc As Object
    On Error Resume Next
    Set oDoc = Documents.Open(workingPath)
    diagErrNum = Err.Number
    diagErrDesc = Err.Description
    Err.Clear
    On Error GoTo PROC_ERR
    If diagErrNum <> 0 Or oDoc Is Nothing Then
        ExportLog "ExportScriptureOnlyDocx: Documents.Open failed - Err " & diagErrNum & _
            ": " & diagErrDesc
        GoTo PROC_EXIT
    End If
    ExportLog "Pass1_DuplicateAndOpen: opened working copy."
    LapTimer "Pass1_DuplicateAndOpen"

    Dim screenWas As Boolean
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False

    ' Pass 2 - footnote sweep
    Pass2_FootnoteSweep oDoc
    LapTimer "Pass2_FootnoteSweep"
    If m_haltFired Then GoTo PROC_HALT

    ' Pass 3 - paragraph sweep (captures the pre-deletion section Count,
    ' used by Pass 5 to confirm the expected section collapse happened)
    Dim preDeleteSectionCount As Long
    preDeleteSectionCount = oDoc.Sections.Count
    Pass3_ParagraphSweep oDoc
    LapTimer "Pass3_ParagraphSweep"
    If m_haltFired Then GoTo PROC_HALT

    ' Pass 4 - verify strip (intermediate state)
    Dim violations As Long
    violations = VerifyScriptureOnlyStrip(oDoc)
    LapTimer "Pass4_VerifyScriptureOnlyStrip"
    If violations <> 0 Then
        HaltExport "Pass4_VerifyScriptureOnlyStrip", _
            violations & " violation(s) found - see rpt\VerifyScriptureOnlyStrip.txt"
        GoTo PROC_HALT
    End If

    ' Pass 4b - settings-driven cleanup (v1.0: manual hyphen removal)
    If oSettings("StripOptionalHyphens") Then
        Dim hyphensLeft As Long
        hyphensLeft = Pass4b_StripOptionalHyphens(oDoc)
        LapTimer "Pass4b_StripOptionalHyphens"
        If hyphensLeft <> 0 Then
            HaltExport "Pass4b_StripOptionalHyphens", _
                hyphensLeft & " optional hyphen(s) remain after removal"
            GoTo PROC_HALT
        End If
    End If

    ' Pass 4b2 - RT-98 (FU-62): snapshot of the working copy as the "before" of Pass 9. It is taken after the strip and the hyphen
    ' removal (the last passes that change text or paragraphs) and before the emphasis conversion, so it always holds the CURRENT
    ' verse text: a text edit can no longer make Pass 9 fail, while the emphasis, alignment, style, section and header checks still
    ' compare a true before with a true after. BaselineDocxRelPath, when set, names a stored docx instead (the old behaviour).
    If Len(oSettings("BaselineDocxRelPath")) = 0 And oSettings("ReplaceEmphasisStyles") Then
        m_snapshotPath = Pass4b2_SaveBaselineSnapshot(oDoc, outFolder)
        LapTimer "Pass4b2_SaveBaselineSnapshot"
        If Len(m_snapshotPath) = 0 Then
            HaltExport "Pass4b2_SaveBaselineSnapshot", "the baseline snapshot could not be saved - see the Immediate window"
            GoTo PROC_HALT
        End If
    End If

    ' Pass 4c - emphasis character styles (B2/B3): EmphasisBlack removed so
    ' the text takes VerseText, EmphasisRed -> Words of Jesus
    If oSettings("ReplaceEmphasisStyles") Then
        Dim emphViolations As Long
        emphViolations = Pass4c_ReplaceEmphasisStyles(oDoc)
        LapTimer "Pass4c_ReplaceEmphasisStyles"
        If emphViolations <> 0 Then
            HaltExport "Pass4c_ReplaceEmphasisStyles", _
                emphViolations & " violation(s) - see Immediate window"
            GoTo PROC_HALT
        End If
    End If

    ' Pass 4d - VerseText alignment (v1.0: left; the docm is Justified)
    If oSettings("VerseTextAlignment") <> "" Then
        Dim alignViolations As Long
        alignViolations = Pass4d_SetVerseTextAlignment(oDoc, CStr(oSettings("VerseTextAlignment")))
        LapTimer "Pass4d_SetVerseTextAlignment"
        If alignViolations <> 0 Then
            HaltExport "Pass4d_SetVerseTextAlignment", _
                alignViolations & " violation(s) - see the report"
            GoTo PROC_HALT
        End If
    End If

    ' Pass 5 - section surgery
    Pass5_SectionSurgery oDoc, preDeleteSectionCount
    LapTimer "Pass5_SectionSurgery"
    If m_haltFired Then GoTo PROC_HALT

    ' Pass 4e - style purge (finding 9). Runs after Pass 5 so the doomed
    ' sections are gone and "in use" means in use in the final document.
    If oSettings("PurgeUnusedStyles") Then
        Dim purgeViolations As Long
        purgeViolations = Pass4e_PurgeUnusedStyles(oDoc)
        LapTimer "Pass4e_PurgeUnusedStyles"
        If purgeViolations <> 0 Then
            HaltExport "Pass4e_PurgeUnusedStyles", _
                purgeViolations & " violation(s) - see the report"
            GoTo PROC_HALT
        End If
    End If

    ' Pass 6 - Bible Index page-number regeneration
    Pass6_RegenerateBibleIndex oDoc
    LapTimer "Pass6_RegenerateBibleIndex"
    If m_haltFired Then GoTo PROC_HALT

    ' Pass 6b - RT-40 (F8): the font audit on the work copy; a Microsoft font cannot reach the docx even if Test 95 was skipped.
    If oSettings("FontAuditHalt") Then
        Dim fontRuns As Long
        fontRuns = basFontRunAudit.CountFontRunsOutsideAllowlist(oDoc.Name)
        LapTimer "Pass6b_FontAudit"
        If fontRuns <> 0 Then
            HaltExport "Pass6b_FontAudit", fontRuns & " run(s) in a font outside the allowlist (-1 means the audit itself failed: " & _
                basFontRunAudit.FontRunAuditLastError & ")"
            GoTo PROC_HALT
        End If
        ExportLog "Pass6b_FontAudit: 0 runs outside Carlito, Noto Sans and Liberation Serif."
    End If

    ' Pass 7 - save
    Application.ScreenUpdating = screenWas
    If oSettings("SetDocumentProperties") Then SetExportDocumentProperties oDoc, CStr(oSettings("ExportVersion"))
    m_rsidWas = Options.StoreRSIDOnSave
    If oSettings("StripRsids") Then
        Options.StoreRSIDOnSave = False
        m_rsidChanged = True
    End If
    Dim embedWas As Boolean
    Dim subsetWas As Boolean
    embedWas = oDoc.EmbedTrueTypeFonts
    subsetWas = oDoc.SaveSubsetFonts
    If oSettings("EmbedFonts") Then
        ' Order matters: SaveSubsetFonts after EmbedTrueTypeFonts (the other order raises error 9099). Word does NOT subset a
        ' document of more than about 30 distinct characters (RT-31 plan section 10; the real subsets are made after the export
        ' by aeRWB rwb.fontsubset, RT-40), but with this flag on it embeds only fonts that have characters in the text; with it
        ' off it also embedded the Microsoft Calibri named by unused styles (found 2026-11-12, 2.85 MB).
        oDoc.EmbedTrueTypeFonts = True
        oDoc.SaveSubsetFonts = True
    End If
    oDoc.SaveAs2 fileName:=destPath, FileFormat:=wdFormatXMLDocument
    ExportLog "Pass7_Save: saved " & destPath & " (EmbedTrueTypeFonts=" & oDoc.EmbedTrueTypeFonts & _
        ", SaveSubsetFonts=" & oDoc.SaveSubsetFonts & ")"
    oDoc.SaveSubsetFonts = subsetWas
    oDoc.EmbedTrueTypeFonts = embedWas
    RestoreRsidOption
    oDoc.Close SaveChanges:=False
    Set oDoc = Nothing
    LapTimer "Pass7_SaveAndClose"

    ' Pass 7b - strip the orphaned ribbon part (py\strip_ribbon.py via WSL).
    ' The document is closed in Word at this point, as the script requires.
    If oSettings("StripRibbonAfterSave") Then
        Dim ribbonRc As Long
        ribbonRc = RunPythonStep("Pass7b_StripRibbon", SourceFolder & "py\strip_ribbon.py", _
            Array(destPath))
        If ribbonRc <> 0 Then
            m_issues = m_issues + 1
            ExportLog "Pass7b_StripRibbon: FAILED (exit code " & ribbonRc & "). " & _
                "Artefact saved but still carries the ribbon part."
        End If
        LapTimer "Pass7b_StripRibbon"
    End If

    ' Pass 7c - RT-31 halting check of the embedded fonts (py\check_embedded_fonts.py via WSL): at least one face is
    ' embedded, every embedded family is allowed (Carlito, Noto Sans, Liberation Serif), no part or entry is orphaned.
    ' A failure makes the run not CLEAN (the artefact is already saved; the working copy is kept).
    If oSettings("EmbedFonts") Then
        Dim fontsRc As Long
        fontsRc = RunPythonStep("Pass7c_CheckEmbeddedFonts", SourceFolder & "py\check_embedded_fonts.py", _
            Array(destPath))
        If fontsRc <> 0 Then
            m_issues = m_issues + 1
            ExportLog "Pass7c_CheckEmbeddedFonts: FAILED (exit code " & fontsRc & "). " & _
                "Artefact saved but its embedded fonts are not the allowed set."
        End If
        LapTimer "Pass7c_CheckEmbeddedFonts"
    End If

    ' Pass 7d - RT-40: the font finish (aeRWB docx-finish-cli.mjs): six real subsets, no Microsoft font name, verse text and every text
    ' part unchanged. It writes a new file and replaces the docx only when every check passed; otherwise the run is NOT CLEAN.
    If oSettings("FinishFontsInNode") Then
        Dim finishRc As Long
        Dim finishedPath As String
        finishedPath = destPath & "." & Format$(Now, "yyyymmddhhnnss") & "-" & CStr(Int(Rnd * 100000)) & ".finished.tmp"  ' RT-146c S-3: unique, not predictable
        If Dir(finishedPath) <> "" Then Kill finishedPath
        finishRc = RunNodeStep("Pass7d_FinishFonts", oSettings("RwbToolsFolder") & "\tools\rwb-export\docx-finish-cli.mjs", _
            Array(destPath, finishedPath))
        If finishRc = 0 And Dir(finishedPath) <> "" Then
            Kill destPath
            Name finishedPath As destPath
            ExportLog "Pass7d_FinishFonts: the finished docx replaced " & destPath
        Else
            m_issues = m_issues + 1
            ExportLog "Pass7d_FinishFonts: FAILED (exit code " & finishRc & "). The docx still has Word's full fonts and the " & _
                "Microsoft font names: do not use it."
            If Dir(finishedPath) <> "" Then Kill finishedPath
        End If
        LapTimer "Pass7d_FinishFonts"
    End If

    ' Pass 8 - final verification, fresh open, independent of Pass 6's
    ' in-memory state
    Dim mismatches As Long
    mismatches = VerifyBibleIndexPageNumbers(destPath)
    If mismatches <> 0 Then
        m_issues = m_issues + 1
        ExportLog "Pass8: " & mismatches & " mismatch(es) - see rpt\VerifyBibleIndexPageNumbers.txt."
    Else
        ExportLog "Pass8: Bible Index page numbers verified, 0 mismatches."
    End If
    LapTimer "Pass8_VerifyBibleIndexPageNumbers"

    ' Pass 9 - character-style change verifier vs. the baseline .docx
    ' (py\verify_char_style_change.py): nothing but the two emphasis
    ' styles may have changed.
    If oSettings("ReplaceEmphasisStyles") Then
        Dim baselinePath As String
        If Len(oSettings("BaselineDocxRelPath")) = 0 Then
            baselinePath = m_snapshotPath
        Else
            baselinePath = SourceFolder & oSettings("BaselineDocxRelPath")
        End If
        If Len(baselinePath) = 0 Then
            ExportLog "Pass9_VerifyCharStyles: SKIPPED - no baseline snapshot was made"
        ElseIf Dir(baselinePath) = "" Then
            ExportLog "Pass9_VerifyCharStyles: SKIPPED - no baseline at " & baselinePath
        Else
            Dim verifyRc As Long
            If oSettings("VerseTextAlignment") <> "" Then
                verifyRc = RunPythonStep("Pass9_VerifyCharStyles", _
                    SourceFolder & "py\verify_char_style_change.py", _
                    Array(baselinePath, destPath, "--verse-align", oSettings("VerseTextAlignment")))
            Else
                verifyRc = RunPythonStep("Pass9_VerifyCharStyles", _
                    SourceFolder & "py\verify_char_style_change.py", Array(baselinePath, destPath))
            End If
            If verifyRc <> 0 Then m_issues = m_issues + 1
            LapTimer "Pass9_VerifyCharStyles"
        End If
    End If

    If m_issues = 0 Then
        ExportLog "ExportScriptureOnlyDocx: COMPLETE. " & destPath & " - all checks passed."
        ' Clean run: the working copy (already closed in Pass 7) is disposable.
        On Error Resume Next
        Kill workingPath
        If Err.Number = 0 Then
            ExportLog "  working copy deleted: " & workingPath
        Else
            ExportLog "  working copy NOT deleted (Err " & Err.Number & "): " & workingPath
        End If
        Err.Clear
        If Len(m_snapshotPath) > 0 Then
            Kill m_snapshotPath
            If Err.Number = 0 Then
                ExportLog "  baseline snapshot deleted: " & m_snapshotPath
            Else
                ExportLog "  baseline snapshot NOT deleted (Err " & Err.Number & "): " & m_snapshotPath
            End If
            Err.Clear
        End If
        On Error GoTo PROC_ERR
    Else
        ExportLog "ExportScriptureOnlyDocx: FINISHED WITH " & m_issues & " ISSUE(S). " & _
            "Artefact saved but NOT clean - do not treat as done. See the report."
    End If

    GoTo PROC_EXIT

PROC_HALT:
    Application.ScreenUpdating = screenWas
    ExportLog "ExportScriptureOnlyDocx: HALTED. Working copy left open and unsaved " & _
        "for inspection: " & workingPath
    m_haltFired = False

PROC_EXIT:
    RestoreRsidOption
    StopKeepAwake
    LogTimingSummary
    WriteExportReport
    m_exportRunning = False
    Exit Sub
PROC_ERR:
    Application.ScreenUpdating = True
    m_issues = m_issues + 1
    ExportLog "ERROR in basBibleOnlyExport.ExportScriptureOnlyDocx | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    ExportLog "  Working copy (if open) left as-is for inspection: " & workingPath
    Resume PROC_EXIT
End Sub

' ==========================================================================
' Pass2_FootnoteSweep
' ==========================================================================
' Reverse-iterate Footnotes and delete each - matches this codebase's
' existing reverse-delete precedent (Hyperlinks.Count To 1 Step -1 in
' basTEST_aeBibleTools.bas). Removes the reference mark and footnote-story
' text together.
'
' Halt condition: Footnotes.Count <> 0 after the loop.
' ==========================================================================
Private Sub Pass2_FootnoteSweep(ByVal oDoc As Object)
    Dim i As Long
    For i = oDoc.Footnotes.Count To 1 Step -1
        oDoc.Footnotes(i).Delete
    Next i

    If oDoc.Footnotes.Count <> 0 Then
        HaltExport "Pass2_FootnoteSweep", _
            "Footnotes.Count = " & oDoc.Footnotes.Count & " after sweep, expected 0."
        Exit Sub
    End If

    ExportLog "Pass2_FootnoteSweep: all footnotes removed."
End Sub

' ==========================================================================
' Pass3_ParagraphSweep
' ==========================================================================
' Single forward walk of ActiveDocument.Paragraphs (main body only -
' matches the "proven fast, seconds" idiom documented in
' basVerseStructureAudit.GetMarkerTotals, not the per-style Range.Find
' approach documented elsewhere as 300-2700s on this document's size).
'
' Classification per paragraph, in order:
'   1. KEEP (GetScriptureOnlyStyles + GetIndexRegenStyles) - never deleted.
'   2. Index-table membership (BuildIndexTableRanges) - a paragraph of ANY
'      style sitting inside a Table that contains at least one
'      BibleIndexList row is preserved. This is what correctly keeps each
'      Index table's own structural BodyText spacer paragraphs without
'      blanket-keeping BodyText, which is legitimately STRIP everywhere
'      else in the document (Task A/B, 2026-10-07).
'   3. STRIP (GetScriptureStripStyles) - marked for deletion.
'   4. Anything else - HALT. An unclassified style is the single most
'      likely place for the taxonomy to drift out from under this tool;
'      the cheapest point to catch it is here, not after deletion.
'
' Deletion is a SECOND, reverse-order pass. deleteStarts/deleteEnds are
' collected during the forward walk, so they are already in ascending
' document order - no sort needed, just iterate backwards (highest Start
' first) so earlier offsets never go stale from a later deletion.
'
' Halt condition: any unclassified paragraph style.
' ==========================================================================
Private Sub Pass3_ParagraphSweep(ByVal oDoc As Object)
    Dim keepDict As Object
    Set keepDict = BuildKeepDict()
    Dim stripDict As Object
    Set stripDict = BuildStripDict()

    Dim tblStarts() As Long
    Dim tblEnds() As Long
    Dim nTbl As Long
    BuildIndexTableRanges oDoc, tblStarts, tblEnds, nTbl

    Dim cap As Long
    cap = oDoc.Paragraphs.Count
    Dim deleteStarts() As Long
    Dim deleteEnds() As Long
    ReDim deleteStarts(1 To cap)
    ReDim deleteEnds(1 To cap)
    Dim nDelete As Long
    nDelete = 0

    Dim oPara As Object
    Dim StyleName As String
    Dim k As Long
    Dim inIndexTable As Boolean

    For Each oPara In oDoc.Paragraphs
        StyleName = oPara.Style.NameLocal

        If keepDict.Exists(StyleName) Then
            ' KEEP - scripture style, or Bible-Index-regeneration style.
        Else
            inIndexTable = False
            For k = 1 To nTbl
                If oPara.Range.Start >= tblStarts(k) And oPara.Range.Start < tblEnds(k) Then
                    inIndexTable = True
                    Exit For
                End If
            Next k

            If inIndexTable Then
                ' Table-membership rule - preserved regardless of style name.
            ElseIf stripDict.Exists(StyleName) Then
                nDelete = nDelete + 1
                deleteStarts(nDelete) = oPara.Range.Start
                deleteEnds(nDelete) = oPara.Range.End
            Else
                HaltExport "Pass3_ParagraphSweep", _
                    "Unclassified paragraph style """ & StyleName & """ at Range.Start=" & _
                    oPara.Range.Start & " - not in the KEEP, STRIP, or Index-table " & _
                    "taxonomy. Excerpt: """ & _
                    Left$(Replace(oPara.Range.Text, vbCr, ""), 80) & """"
                Exit Sub
            End If
        End If
    Next oPara

    Dim i As Long
    Dim oRng As Object
    Dim nCarriers As Long
    For i = nDelete To 1 Step -1
        Set oRng = oDoc.Range(deleteStarts(i), deleteEnds(i))
        ' A paragraph that carries a section break ends in Chr(12), not a
        ' paragraph mark. Deleting it would merge the section into its
        ' neighbour (v1.0 review: 144 of 145 breaks sit in BodyText
        ' paragraphs). Delete the text only and keep the break; Pass 5
        ' removes the 12 STRIP-only sections explicitly.
        If Right$(oRng.Text, 1) = Chr(12) Then
            nCarriers = nCarriers + 1
            oRng.End = oRng.End - 1
            If oRng.End > oRng.Start Then oRng.Delete
        Else
            oRng.Delete
        End If
    Next i

    ' Word never lets the final paragraph mark be deleted, so an empty STRIP-style
    ' final paragraph survives the sweep. It is not scripture: give it BodyText,
    ' the default outside scripture (operator decision, 2026-10-07).
    Dim oLast As Object
    Set oLast = oDoc.Paragraphs.Last
    If oLast.Range.Text = vbCr Then
        If stripDict.Exists(oLast.Style.NameLocal) And oLast.Style.NameLocal <> "BodyText" Then
            oLast.Style = oDoc.Styles("BodyText")
        End If
    End If

    ExportLog "Pass3_ParagraphSweep: deleted " & nDelete & " STRIP-style paragraph(s) (" & _
        nCarriers & " section-break carriers kept as break-only); " & _
        nTbl & " Index table(s) and their contents preserved."
End Sub

' ==========================================================================
' VerifyScriptureOnlyStrip  (Pass 4)
' ==========================================================================
' Walks every StoryRanges entry via its NextStoryRange chain (same shape
' as aeBibleClass.CountAuditStyles_ToFile, which is Private to that class
' so its walk pattern is copied here, not called directly). Asserts:
'   - Count is 0 for every STRIP style, across all story ranges.
'   - Footnotes.Count = 0.
'   - BibleIndexList Count still equals the full canonical book Count -
'     confirms Pass 3's table-membership rule preserved every row, not
'     just most of them.
'
' Returns the violation Count (0 = clean). Writes
' rpt\VerifyScriptureOnlyStrip.txt. Public so it can also be run
' standalone from the Immediate window against an already-swept document.
' ==========================================================================
Public Function VerifyScriptureOnlyStrip(ByVal oDoc As Object) As Long
    On Error GoTo PROC_ERR

    Dim stripDict As Object
    Set stripDict = BuildStripDict()

    ' Same table-membership exemption as Pass3_ParagraphSweep: the Bible Index
    ' tables' structural spacer paragraphs may legitimately keep a STRIP style.
    Dim tblStarts() As Long
    Dim tblEnds() As Long
    Dim nTbl As Long
    Dim k As Long
    Dim inIndexTable As Boolean
    BuildIndexTableRanges oDoc, tblStarts, tblEnds, nTbl

    Dim violations As Long
    Dim rng As Object
    Dim para As Object
    Dim StyleName As String
    Dim sOut As String
    Const NL As String = vbCrLf
    sOut = "---- VerifyScriptureOnlyStrip: " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " ----" & NL & NL

    For Each rng In oDoc.StoryRanges
        Do
            For Each para In rng.Paragraphs
                StyleName = para.Style.NameLocal
                inIndexTable = False
                If rng.StoryType = wdMainTextStory Then
                    For k = 1 To nTbl
                        If para.Range.Start >= tblStarts(k) And para.Range.Start < tblEnds(k) Then
                            inIndexTable = True
                            Exit For
                        End If
                    Next k
                End If
                ' The final empty paragraph mark cannot be deleted; Pass 3 sets it to
                ' BodyText, so exempt exactly that one paragraph here.
                If rng.StoryType = wdMainTextStory And StyleName = "BodyText" Then
                    If para.Range.End = oDoc.Content.End And para.Range.Text = vbCr Then inIndexTable = True
                End If
                ' Break-only carrier paragraphs (Pass 3 keeps the section break) are
                ' exempt; Pass 5 removes the ones in STRIP-only sections.
                If para.Range.End - para.Range.Start = 1 Then
                    If Right$(para.Range.Text, 1) = Chr(12) Then inIndexTable = True
                End If
                If stripDict.Exists(StyleName) And Not inIndexTable Then
                    violations = violations + 1
                    sOut = sOut & "STRIP-style survivor: """ & StyleName & """ at Range.Start=" & _
                        para.Range.Start & " | Excerpt: """ & _
                        Left$(Replace(para.Range.Text, vbCr, ""), 80) & """" & NL
                End If
            Next para
            Set rng = rng.NextStoryRange
        Loop Until rng Is Nothing
    Next rng

    If oDoc.Footnotes.Count <> 0 Then
        violations = violations + 1
        sOut = sOut & "Footnotes.Count = " & oDoc.Footnotes.Count & ", expected 0." & NL
    End If

    Dim expectedBooks As Long
    expectedBooks = aeBibleCitationClass.GetCanonicalBookTable().Count
    Dim idxCount As Long
    idxCount = 0
    Dim oPara As Object
    For Each oPara In oDoc.Paragraphs
        If oPara.Style.NameLocal = "BibleIndexList" Then idxCount = idxCount + 1
    Next oPara
    If idxCount <> expectedBooks Then
        violations = violations + 1
        sOut = sOut & "BibleIndexList Count = " & idxCount & ", expected " & expectedBooks & "." & NL
    End If

    sOut = sOut & NL & "TOTAL violations: " & violations & NL
    ExportLog sOut
    WriteReportFileTo ReportFolderFor(oDoc), "VerifyScriptureOnlyStrip.txt", sOut
    VerifyScriptureOnlyStrip = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.VerifyScriptureOnlyStrip | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    Resume PROC_EXIT
End Function

' ==========================================================================
' Pass5_SectionSurgery
' ==========================================================================
' Confirmed by code search: nothing in this codebase deletes or merges a
' Section today - this is genuinely new, unproven mechanics (see the plan
' Doc). REVISED 2026-10-07: the original design relied on Pass 3 collapsing
' the STRIP-only sections as a side effect. That was wrong - 144 of the 145
' section breaks sit in BodyText (STRIP) paragraphs, so Pass 3 collapsed
' 145 sections to 1. Pass 3 now keeps every section break (break-only
' paragraphs) and this pass deletes the 12 STRIP-only sections explicitly.
'
' Per Task A/B (2026-10-07): the removable blocks are sections 1-4 (front
' matter MINUS Section 5, which survives because it also hosts the Bible
' Index tables), 84-85 (Historical Parallels Chart), and 140-145 (back
' matter after Revelation) - 4 + 2 + 6 = 12 sections removed, not the
' originally-assumed 13.
'
' Halt condition: post-Pass-3 section Count does not equal
' preDeleteSectionCount - EXPECTED_SECTIONS_REMOVED.
'
' RT-22a (2026-11-11): the docm may carry the RWB front-matter section (the six
' RWBFront styles, basRwbFrontMatter) as a NEW section 1, before the Study
' Bible's own front matter. Then the Count is 146 and every section number
' below moves up by `shift` = 1; that section is kept (its styles are KEEP).
' Without it (Count 145, shift 0) the pass behaves exactly as before.
'
' Reassertion is deliberately minimal - only clears a LinkToPrevious
' reference on the new Section(1) that would otherwise dangle (its
' original "previous" section no longer exists). Deeper front-matter
' page-numbering cosmetics are out of scope here; the plan's own "manual
' visual QA pass" step covers that, and Pass 8's verification does not
' depend on where page-number restarts happen - it compares whatever
' Range.Information(wdActiveEndPageNumber) actually reports against
' whatever Pass 6 wrote from that same call, so the comparison holds
' regardless of the restart scheme in effect.
' ==========================================================================
Private Sub Pass5_SectionSurgery(ByVal oDoc As Object, ByVal preDeleteSectionCount As Long)
    ' Pass 3 now keeps every section break (break-only carrier paragraphs),
    ' so the Count must be unchanged. The 12 STRIP-only sections are then
    ' removed explicitly, last block first so earlier indexes stay valid.
    ' Section numbers come from the Pass 0b map of this docm (145 sections).
    Const SECTIONS_WITHOUT_FRONT As Long = 145
    Const EXPECTED_SECTIONS_REMOVED As Long = 12

    ' The RWB front matter is `shift` leading sections (RT-22a: three, title page | Introduction | copyright page); every section
    ' number below moves up by `shift`. `shift` comes from the CONTENT (the leading sections that hold an RWBFront paragraph) and the
    ' section Count must agree with it: two independent signals, as in the document profile detection.
    Dim shift As Long
    shift = basRwbFrontMatter.CountLeadingFrontSections(oDoc)
    If oDoc.Sections.Count <> preDeleteSectionCount Then
        HaltExport "Pass5_SectionSurgery", _
            "Section Count is " & preDeleteSectionCount & " before / " & oDoc.Sections.Count & _
            " after Pass 3, expected the same both times."
        Exit Sub
    End If
    If preDeleteSectionCount <> SECTIONS_WITHOUT_FRONT + shift Then
        HaltExport "Pass5_SectionSurgery", _
            "Section Count is " & preDeleteSectionCount & " before Pass 5, expected " & SECTIONS_WITHOUT_FRONT & " plus the " & shift & _
            " leading front-matter section(s) = " & (SECTIONS_WITHOUT_FRONT + shift) & ". The section map " & _
            "(1-4, 84-85, 140-145, moved up by the number of front sections) no longer applies - re-map before proceeding."
        Exit Sub
    End If
    ExportLog "Pass5: " & shift & " front-matter section(s) " & IIf(shift = 0, "(map unshifted)", "kept (map shifted by " & shift & ")")

    ' Safety: none of the target sections may hold a KEEP-style paragraph.
    Dim keepDict As Object
    Set keepDict = BuildKeepDict()
    Dim blkFirst As Variant
    Dim blkLast As Variant
    blkFirst = Array(1 + shift, 84 + shift, 140 + shift)
    blkLast = Array(4 + shift, 85 + shift, 145 + shift)
    Dim b As Long
    Dim s As Long
    Dim oPara As Object
    For b = 0 To 2
        For s = blkFirst(b) To blkLast(b)
            For Each oPara In oDoc.Sections(s).Range.Paragraphs
                If keepDict.Exists(oPara.Style.NameLocal) Then
                    HaltExport "Pass5_SectionSurgery", _
                        "Section " & s & " (slated for removal) holds a KEEP-style paragraph """ & _
                        oPara.Style.NameLocal & """ at Range.Start=" & oPara.Range.Start
                    Exit Sub
                End If
            Next oPara
        Next s
    Next b

    ' Back matter 140-145. The document's last paragraph mark and final
    ' sectPr cannot be deleted, so delete from the section-139 break
    ' through the end; 139 then takes the final section's setup, which is
    ' first overwritten with 139's own page setup.
    basSectionPageSetup.CopySectionPageSetup oDoc.Sections(139 + shift), oDoc.Sections(145 + shift)
    ' B4 (2026-10-08): the surviving final section would otherwise keep
    ' section 145's empty header, leaving Revelation without its running
    ' header. Headers are static per-book text, so copy 139's header(s)
    ' onto 145 while both still exist. Footers are inherited from section
    ' 1 (PAGE field) and need no copy.
    Dim hdrIdx As Long
    Dim revHeaderText As String
    revHeaderText = oDoc.Sections(139 + shift).Headers(wdHeaderFooterPrimary).Range.Text
    Dim revHeaderParas As Long
    revHeaderParas = oDoc.Sections(139 + shift).Headers(wdHeaderFooterPrimary).Range.Paragraphs.Count
    For hdrIdx = wdHeaderFooterPrimary To wdHeaderFooterEvenPages
        If oDoc.Sections(139 + shift).Headers(hdrIdx).Exists Then
            oDoc.Sections(145 + shift).Headers(hdrIdx).LinkToPrevious = False
            oDoc.Sections(145 + shift).Headers(hdrIdx).Range.FormattedText = _
                oDoc.Sections(139 + shift).Headers(hdrIdx).Range.FormattedText
        End If
    Next hdrIdx
    Dim oRng As Object
    Set oRng = oDoc.Range(oDoc.Sections(139 + shift).Range.End - 1, oDoc.Content.End - 1)
    oRng.Delete
    ' Historical Parallels Chart 84-85
    Set oRng = oDoc.Range(oDoc.Sections(84 + shift).Range.Start, oDoc.Sections(85 + shift).Range.End)
    oRng.Delete
    ' Front matter 1-4 (Section 5 survives: it hosts the Bible Index tables)
    Set oRng = oDoc.Range(oDoc.Sections(1 + shift).Range.Start, oDoc.Sections(4 + shift).Range.End)
    oRng.Delete

    Dim postCount As Long
    postCount = oDoc.Sections.Count
    If preDeleteSectionCount - postCount <> EXPECTED_SECTIONS_REMOVED Then
        HaltExport "Pass5_SectionSurgery", _
            "Section Count went " & preDeleteSectionCount & " -> " & postCount & _
            ", expected exactly " & EXPECTED_SECTIONS_REMOVED & " removed. Inspect the duplicate."
        Exit Sub
    End If

    ' B4 check: the final section (Revelation body) must carry 139's header
    ' Assigning FormattedText over a header story leaves the target's own
    ' final paragraph mark behind (an extra empty paragraph, 2026-10-08
    ' halt: texts matched but not exactly). Remove extras by deleting the
    ' penultimate paragraph mark; the surviving final mark keeps TheHeaders.
    Dim oHdrRng As Object
    Dim oDel As Object
    Dim trimGuard As Long
    Set oHdrRng = oDoc.Sections(postCount).Headers(wdHeaderFooterPrimary).Range
    Do While oHdrRng.Paragraphs.Count > revHeaderParas And trimGuard < 5
        trimGuard = trimGuard + 1
        Set oDel = oHdrRng.Duplicate
        oDel.SetRange oHdrRng.End - 2, oHdrRng.End - 1
        oDel.Delete
        Set oHdrRng = oDoc.Sections(postCount).Headers(wdHeaderFooterPrimary).Range
    Loop
    Dim gotHeader As String
    gotHeader = oDoc.Sections(postCount).Headers(wdHeaderFooterPrimary).Range.Text
    ExportLog "Pass5 B4: header paragraphs source=" & revHeaderParas & ", final=" & _
        oHdrRng.Paragraphs.Count & ", trimmed=" & trimGuard & ", Len(source)=" & _
        Len(revHeaderText) & ", Len(final)=" & Len(gotHeader)
    Dim gotHeaderStyle As String
    gotHeaderStyle = oDoc.Sections(postCount).Headers(wdHeaderFooterPrimary).Range.Paragraphs(1).Style.NameLocal
    If gotHeaderStyle <> "TheHeaders" Then
        HaltExport "Pass5_SectionSurgery", _
            "Final section header paragraph style is """ & gotHeaderStyle & """, expected ""TheHeaders"" (B4)."
        Exit Sub
    End If
    ' L-5 finding (2026-10-12): the front-matter deletion above leaves the
    ' new Section(1) (old section 5, the Bible Index host) with a built-in
    ' "Header" paragraph in its Primary header - the only active story in
    ' the export not styled TheHeaders/TheFooters, which makes the Case 50
    ' audit return -1 on the docx. Restyle it and verify.
    FixLeadingSectionsHeaderFooterStyles oDoc, 1 + shift
    If m_haltFired Then Exit Sub
    If shift > 0 Then
        CheckFrontSectionsAgainstIndexSection oDoc, shift
        If m_haltFired Then Exit Sub
    End If

    ' Word appends extra control characters to a range's Text (Chr(13),
    ' Chr(7) in tables, and the like), so compare the normalised text.
    If Len(NormHeaderText(revHeaderText)) = 0 Or _
       NormHeaderText(gotHeader) <> NormHeaderText(revHeaderText) Then
        HaltExport "Pass5_SectionSurgery", _
            "Final section header is """ & Replace(gotHeader, vbCr, "") & """, expected """ & _
            Replace(revHeaderText, vbCr, "") & """ (B4)."
        Exit Sub
    End If

    ExportLog "Pass5_SectionSurgery: " & EXPECTED_SECTIONS_REMOVED & " sections removed (" & _
        preDeleteSectionCount & " -> " & postCount & "); final section header """ & _
        Replace(gotHeader, vbCr, "") & """."
End Sub

' ==========================================================================
' CheckFrontSectionsAgainstIndexSection
' ==========================================================================
' With the RWB front matter present, section nFront + 1 is the Bible Index section (old section 5). In the docm it starts continuous,
' behind the Study Bible Contents; in the export it follows the copyright page, so it is set to start on a New Page here, on the export
' copy only (FU-35). Every front section must have the page layout of the index section (FU-34: a section break gives the new section the
' layout of the Study Bible title page, US Letter) and no PAGE field in its primary footer (the front pages carry no page number).
' ==========================================================================
Private Sub CheckFrontSectionsAgainstIndexSection(ByVal oDoc As Object, ByVal nFront As Long)
    Dim oHost As Object
    Dim i As Long

    Set oHost = oDoc.Sections(nFront + 1)
    oHost.PageSetup.SectionStart = wdSectionNewPage
    For i = 1 To nFront
        If Not basSectionPageSetup.SamePageLayout(oDoc.Sections(i), oHost) Then
            HaltExport "Pass5_SectionSurgery", _
                "Front section " & i & " has a different page layout than the Bible Index section (page size, margins or header/footer distance): " & _
                oDoc.Sections(i).PageSetup.pageWidth & " x " & oDoc.Sections(i).PageSetup.PageHeight & " pt against " & _
                oHost.PageSetup.pageWidth & " x " & oHost.PageSetup.PageHeight & " pt (FU-34)."
            Exit Sub
        End If
        If oDoc.Sections(i).Footers(wdHeaderFooterPrimary).Range.Fields.Count <> 0 Then
            HaltExport "Pass5_SectionSurgery", "Front section " & i & " has a field (a page number) in its primary footer; the front pages carry none."
            Exit Sub
        End If
    Next i
    ExportLog "Pass5: " & nFront & " front section(s) have the page layout of the Bible Index section, no page number; the index section starts on a New Page."
End Sub

' ==========================================================================
' FixLeadingSectionsHeaderFooterStyles
' ==========================================================================
' Restyles every existing header/footer story paragraph of the first
' nLeading sections (1, or 2 with the RWB front-matter section: the front
' section and the Bible Index host) to TheHeaders / TheFooters, then halts
' if a Primary header is still not TheHeaders. Added 2026-10-12 after the JS port's L-5 run on the exported
' docx found Section(1)'s Primary header in the built-in Header style.
' ==========================================================================
Private Sub FixLeadingSectionsHeaderFooterStyles(ByVal oDoc As Object, ByVal nLeading As Long)
    Dim idx As Long
    Dim oPara As Object
    Dim fixedCount As Long
    Dim sec As Long
    ' No .Exists test (2026-10-16): the First/Even stories of Section(1) are inactive (Exists = False) but are
    ' still saved as header*/footer* parts, and were left in the built-in Header/Footer styles. Restyle all
    ' three story types so no inert story keeps a non-palette style (checked by verify_char_style_change.py).
    For sec = 1 To nLeading
    For idx = wdHeaderFooterPrimary To wdHeaderFooterEvenPages
        For Each oPara In oDoc.Sections(sec).Headers(idx).Range.Paragraphs
            If oPara.Style.NameLocal <> "TheHeaders" Then
                oPara.Style = oDoc.Styles("TheHeaders")
                fixedCount = fixedCount + 1
            End If
        Next oPara
        For Each oPara In oDoc.Sections(sec).Footers(idx).Range.Paragraphs
            If oPara.Style.NameLocal <> "TheFooters" Then
                oPara.Style = oDoc.Styles("TheFooters")
                fixedCount = fixedCount + 1
            End If
        Next oPara
    Next idx
    Next sec
    ExportLog "Pass5: Section(1) header/footer paragraphs restyled=" & fixedCount

    Dim gotStyle As String
    For sec = 1 To nLeading
        gotStyle = oDoc.Sections(sec).Headers(wdHeaderFooterPrimary).Range.Paragraphs(1).Style.NameLocal
        If gotStyle <> "TheHeaders" Then
            HaltExport "Pass5_SectionSurgery", _
                "Section(" & sec & ") Primary header style is """ & gotStyle & """, expected ""TheHeaders""."
        End If
    Next sec
End Sub

' ==========================================================================
' Pass6_RegenerateBibleIndex
' ==========================================================================
' Self-verifying loop (up to 3 iterations), since there is no
' Repaginate-before-reading precedent anywhere in this codebase to lean
' on: Repaginate, walk Heading 1 (expect exactly the canonical book
' Count) and BibleIndexList (same Count, same positional order per Pass
' 0's confirmed finding that BibleIndexList order matches
' GetCanonicalBookTable order - no name-matching needed), patch every
' row's trailing page-number text to its book's real page, then re-walk
' Heading 1 once more. If any page number changed from the previous
' iteration's reading, repeat; otherwise stable.
'
' Patching happens on every iteration, including the first - a stale or
' placeholder value (e.g. the historical "xxxxxxx" DocVariable-testing
' marker - see the plan Doc's Task A/B correction) must never survive
' untouched into the regenerated artefact.
'
' Halt conditions: Heading 1 Count, or BibleIndexList Count, does not
' equal the canonical book Count; or the patch loop fails to stabilize
' within 3 iterations.
' ==========================================================================
Private Sub Pass6_RegenerateBibleIndex(ByVal oDoc As Object)
    On Error GoTo PROC_ERR

    Dim expectedBooks As Long
    expectedBooks = aeBibleCitationClass.GetCanonicalBookTable().Count

    Dim prevH1Pages() As Long
    ReDim prevH1Pages(1 To expectedBooks)

    Dim iteration As Long
    Dim stable As Boolean
    stable = False

    Dim tSub As Double
    For iteration = 1 To 3
        tSub = Timer
        oDoc.Repaginate
        SubTimer "Pass6 iter " & iteration & " Repaginate", tSub

        Dim h1Paras() As Object
        Dim idxParas() As Object
        ReDim h1Paras(1 To expectedBooks)
        ReDim idxParas(1 To expectedBooks)
        Dim nH1 As Long
        Dim nIdx As Long
        nH1 = 0
        nIdx = 0

        Dim oPara As Object
        For Each oPara In oDoc.Paragraphs
            Select Case oPara.Style.NameLocal
                Case "Heading 1"
                    nH1 = nH1 + 1
                    If nH1 <= expectedBooks Then Set h1Paras(nH1) = oPara
                Case "BibleIndexList"
                    nIdx = nIdx + 1
                    If nIdx <= expectedBooks Then Set idxParas(nIdx) = oPara
            End Select
        Next oPara
        SubTimer "Pass6 iter " & iteration & " paragraph walk", tSub

        If nH1 <> expectedBooks Then
            HaltExport "Pass6_RegenerateBibleIndex", _
                "Heading 1 Count = " & nH1 & ", expected " & expectedBooks & _
                " (canonical book Count)."
            Exit Sub
        End If
        If nIdx <> expectedBooks Then
            HaltExport "Pass6_RegenerateBibleIndex", _
                "BibleIndexList Count = " & nIdx & ", expected " & expectedBooks & "."
            Exit Sub
        End If

        Dim h1Pages() As Long
        ReDim h1Pages(1 To expectedBooks)
        Dim i As Long
        Dim changed As Boolean
        changed = False
        For i = 1 To expectedBooks
            h1Pages(i) = h1Paras(i).Range.Information(wdActiveEndPageNumber)
            If iteration > 1 Then
                If h1Pages(i) <> prevH1Pages(i) Then changed = True
            End If
        Next i
        SubTimer "Pass6 iter " & iteration & " Information(page) x" & expectedBooks, tSub

        For i = 1 To expectedBooks
            PatchIndexRowPageNumber idxParas(i), h1Pages(i)
            If m_haltFired Then Exit Sub
        Next i
        SubTimer "Pass6 iter " & iteration & " patch rows", tSub

        If iteration > 1 And Not changed Then
            stable = True
            Exit For
        End If

        For i = 1 To expectedBooks
            prevH1Pages(i) = h1Pages(i)
        Next i
    Next iteration

    If Not stable Then
        HaltExport "Pass6_RegenerateBibleIndex", _
            "Page numbers did not stabilize within 3 Repaginate/patch iterations."
        Exit Sub
    End If

    ExportLog "Pass6_RegenerateBibleIndex: " & expectedBooks & _
        " Index row(s) patched, stable after " & iteration & " iteration(s)."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.Pass6_RegenerateBibleIndex | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    HaltExport "Pass6_RegenerateBibleIndex", "Unhandled error " & Err.Number & ": " & Err.Description
    Resume PROC_EXIT
End Sub

' --------------------------------------------------------------------------
' PatchIndexRowPageNumber - replace a BibleIndexList paragraph's trailing
' page-number text (everything after its last Tab, before the terminating
' paragraph mark) with pageNum. Leaves the leading "Book (Abbrev)" text
' and the dot-leader tab stop itself untouched - only the tab's own
' trailing content changes. This also normalizes away any pre-existing
' "page " prefix inconsistency in the raw text (some rows have it, some
' don't) to a bare number, as a side effect of a clean regeneration.
' --------------------------------------------------------------------------
Private Sub PatchIndexRowPageNumber(ByVal oPara As Object, ByVal pageNum As Long)
    Dim fullText As String
    fullText = oPara.Range.Text

    Dim tabPos As Long
    tabPos = InStrRev(fullText, vbTab)
    If tabPos = 0 Then
        HaltExport "Pass6_RegenerateBibleIndex", _
            "BibleIndexList row at Range.Start=" & oPara.Range.Start & _
            " has no tab character to anchor the page-number replacement. Text: """ & _
            Replace(fullText, vbCr, "") & """"
        Exit Sub
    End If

    Dim oRepl As Object
    Set oRepl = oPara.Range.Document.Range(oPara.Range.Start + tabPos, oPara.Range.End - 1)
    oRepl.Text = CStr(pageNum)
End Sub

' ==========================================================================
' RegenerateBibleIndexInDocx  (RT-153, FU-135, owner 2026-11-30)
' ==========================================================================
' The Bible index of a LANGUAGE edition after its conversion. A language edition is not made by this export: the owner converts
' a copy of the US docx in Word (the add-in's Convert button), which changes the text length and adds the edition label, so the
' book headings move and the index page numbers (plain text) go stale: UK pilot 2 had 37 of 66 entries wrong. This runs the
' export's own Pass 6 on that docx (repaginate, patch the BibleIndexList page numbers until stable), saves it with
' Options.StoreRSIDOnSave off (no w:rsid marks, as the export saves) and then Pass 8 on the saved file.
' Returns the Pass 8 mismatch count (0 = the index is right) or -1 when it could not run (the report says why). Writes
' rpt\RegenerateBibleIndex.txt and Pass 8's rpt\VerifyBibleIndexPageNumbers.txt beside the docx.
' Run it on a COPY in a hidden Word (tools\word-com\run-index.vbs); rwb.pilot step 2 does that for a language edition.
' ==========================================================================
Public Function RegenerateBibleIndexInDocx(ByVal docxPath As String) As Long
    On Error GoTo PROC_ERR
    Dim oDoc As Object
    Dim docxFolder As String
    RegenerateBibleIndexInDocx = -1
    m_report = ""
    m_issues = 0
    m_haltFired = False
    docxPath = Replace(docxPath, "/", Chr(92))   ' a path with forward slashes is accepted too (the folder is found by the last separator)
    If LCase$(Right$(docxPath, 5)) <> ".docx" Or Len(Dir(docxPath)) = 0 Then
        ExportLog "RegenerateBibleIndexInDocx: not an existing .docx: " & docxPath
        m_issues = m_issues + 1
        Exit Function
    End If
    docxFolder = Left$(docxPath, InStrRev(docxPath, "\") - 1)
    ExportLog "---- RegenerateBibleIndexInDocx " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " ----"
    ExportLog "docx=" & docxPath
    m_rsidWas = Options.StoreRSIDOnSave
    Options.StoreRSIDOnSave = False
    m_rsidChanged = True
    Set oDoc = Documents.Open(fileName:=docxPath, ReadOnly:=False, AddToRecentFiles:=False, Visible:=False, _
        ConfirmConversions:=False)
    Pass6_RegenerateBibleIndex oDoc
    If m_haltFired Then
        oDoc.Close SaveChanges:=wdDoNotSaveChanges
        Set oDoc = Nothing
        ExportLog "RegenerateBibleIndexInDocx: Pass 6 halted; the docx was NOT saved."
        GoTo PROC_EXIT
    End If
    oDoc.Save
    oDoc.Close SaveChanges:=wdDoNotSaveChanges
    Set oDoc = Nothing
    RestoreRsidOption
    RegenerateBibleIndexInDocx = VerifyBibleIndexPageNumbers(docxPath)
    If RegenerateBibleIndexInDocx <> 0 Then m_issues = m_issues + 1
    ExportLog "Pass8: " & RegenerateBibleIndexInDocx & " mismatch(es) after the regeneration (see VerifyBibleIndexPageNumbers.txt)."
PROC_EXIT:
    RestoreRsidOption
    WriteReportFileTo docxFolder, "RegenerateBibleIndex.txt", m_report & "Result: " & _
        IIf(m_issues = 0, "CLEAN (0 issues)", "NOT CLEAN (" & m_issues & " issue(s))") & vbCrLf
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.RegenerateBibleIndexInDocx | Err: " & Err.Number & " | " & Err.Description
    m_issues = m_issues + 1
    RegenerateBibleIndexInDocx = -1
    On Error Resume Next
    If Not oDoc Is Nothing Then oDoc.Close SaveChanges:=wdDoNotSaveChanges
    Resume PROC_EXIT
End Function

' ==========================================================================
' VerifyBibleIndexPageNumbers  (Pass 8)
' ==========================================================================
' Opens the saved artefact FRESH (read-only, not added to recent files) -
' deliberately independent of Pass 6's in-memory state, per the plan.
' Walks Heading 1 and BibleIndexList in document order (same positional
' correspondence as Pass 6), compares each pair's page number. Reports
' mismatches by book name. Returns the mismatch Count (0 = clean).
' Writes rpt\VerifyBibleIndexPageNumbers.txt next to the opened file.
' ==========================================================================
Public Function VerifyBibleIndexPageNumbers(ByVal docPath As String) As Long
    On Error GoTo PROC_ERR

    Dim oDoc As Object
    Set oDoc = Documents.Open(fileName:=docPath, ReadOnly:=True, AddToRecentFiles:=False)
    oDoc.Repaginate

    Dim canonBooks As Object
    Set canonBooks = aeBibleCitationClass.GetCanonicalBookTable()
    Dim expectedBooks As Long
    expectedBooks = canonBooks.Count

    Dim h1Pages() As Long
    Dim idxPages() As Long
    ReDim h1Pages(1 To expectedBooks)
    ReDim idxPages(1 To expectedBooks)
    Dim nH1 As Long
    Dim nIdx As Long
    nH1 = 0
    nIdx = 0

    Dim oPara As Object
    For Each oPara In oDoc.Paragraphs
        Select Case oPara.Style.NameLocal
            Case "Heading 1"
                nH1 = nH1 + 1
                If nH1 <= expectedBooks Then
                    h1Pages(nH1) = oPara.Range.Information(wdActiveEndPageNumber)
                End If
            Case "BibleIndexList"
                nIdx = nIdx + 1
                If nIdx <= expectedBooks Then
                    Dim fullText As String
                    Dim tabPos As Long
                    Dim trailing As String
                    fullText = Replace(oPara.Range.Text, vbCr, "")
                    tabPos = InStrRev(fullText, vbTab)
                    If tabPos > 0 Then
                        trailing = Trim$(Mid$(fullText, tabPos + 1))
                    Else
                        trailing = ""
                    End If
                    If IsNumeric(trailing) Then
                        idxPages(nIdx) = CLng(trailing)
                    Else
                        idxPages(nIdx) = -1
                    End If
                End If
        End Select
    Next oPara

    Dim mismatches As Long
    Dim sOut As String
    Const NL As String = vbCrLf
    sOut = "---- VerifyBibleIndexPageNumbers: " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " ----" & NL & NL
    sOut = sOut & "Checked against: " & docPath & NL & NL

    If nH1 <> expectedBooks Or nIdx <> expectedBooks Then
        mismatches = mismatches + 1
        sOut = sOut & "Count MISMATCH: Heading 1 Count=" & nH1 & "  BibleIndexList Count=" & _
            nIdx & "  expected=" & expectedBooks & NL
    End If

    Dim n As Long
    n = expectedBooks
    If nH1 < n Then n = nH1
    If nIdx < n Then n = nIdx

    Dim i As Long
    Dim bookName As String
    For i = 1 To n
        If h1Pages(i) <> idxPages(i) Then
            mismatches = mismatches + 1
            bookName = "?"
            If canonBooks.Exists(i) Then bookName = canonBooks.Item(i)(1)
            sOut = sOut & "MISMATCH book #" & i & " (" & bookName & "): Heading 1 page=" & _
                h1Pages(i) & "  Index row page=" & idxPages(i) & NL
        End If
    Next i

    sOut = sOut & NL & "TOTAL mismatches: " & mismatches & NL
    ExportLog sOut
    WriteReportFileTo ReportFolderFor(oDoc), "VerifyBibleIndexPageNumbers.txt", sOut

    oDoc.Close SaveChanges:=False
    VerifyBibleIndexPageNumbers = mismatches

PROC_EXIT:
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.VerifyBibleIndexPageNumbers | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    If Not oDoc Is Nothing Then
        On Error Resume Next
        oDoc.Close SaveChanges:=False
        On Error GoTo 0
    End If
    Resume PROC_EXIT
End Function

' --------------------------------------------------------------------------
' BuildKeepDict - union of GetScriptureOnlyStyles and GetIndexRegenStyles,
' as a Scripting.Dictionary (TextCompare) for O(1) membership tests.
' --------------------------------------------------------------------------
Private Function BuildKeepDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1 ' TextCompare

    Dim arr As Variant
    Dim i As Long

    arr = GetScriptureOnlyStyles()
    For i = LBound(arr) To UBound(arr)
        d(arr(i)) = True
    Next i

    arr = GetIndexRegenStyles()
    For i = LBound(arr) To UBound(arr)
        d(arr(i)) = True
    Next i

    Set BuildKeepDict = d
End Function

' --------------------------------------------------------------------------
' BuildStripDict - GetScriptureStripStyles as a Scripting.Dictionary
' (TextCompare) for O(1) membership tests.
' --------------------------------------------------------------------------
Private Function BuildStripDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1 ' TextCompare

    Dim arr As Variant
    Dim i As Long

    arr = GetScriptureStripStyles()
    For i = LBound(arr) To UBound(arr)
        d(arr(i)) = True
    Next i

    Set BuildStripDict = d
End Function

' --------------------------------------------------------------------------
' BuildIndexTableRanges - walk ActiveDocument.Tables once; record the
' [Start, End) Range bounds of every table that contains at least one
' BibleIndexList-styled paragraph. Used by Pass3_ParagraphSweep's
' table-membership rule. Expected to find exactly 2 (Old Testament, New
' Testament) in the current production docm, but written generally.
' --------------------------------------------------------------------------
Private Sub BuildIndexTableRanges(ByVal oDoc As Object, ByRef tblStarts() As Long, _
                                   ByRef tblEnds() As Long, ByRef nTbl As Long)
    Dim tblCount As Long
    tblCount = oDoc.Tables.Count
    nTbl = 0

    If tblCount = 0 Then
        ReDim tblStarts(1 To 1)
        ReDim tblEnds(1 To 1)
        Exit Sub
    End If

    ReDim tblStarts(1 To tblCount)
    ReDim tblEnds(1 To tblCount)

    Dim oTbl As Object
    Dim oPara As Object
    Dim isIndexTable As Boolean

    For Each oTbl In oDoc.Tables
        isIndexTable = False
        For Each oPara In oTbl.Range.Paragraphs
            If oPara.Style.NameLocal = "BibleIndexList" Then
                isIndexTable = True
                Exit For
            End If
        Next oPara

        If isIndexTable Then
            nTbl = nTbl + 1
            tblStarts(nTbl) = oTbl.Range.Start
            tblEnds(nTbl) = oTbl.Range.End
        End If
    Next oTbl
End Sub

' --------------------------------------------------------------------------
' WriteReportFileTo - write a report file to <docFolderPath>\rpt\<fileName>,
' creating the rpt folder if needed. Matches this codebase's established
' FSO.CreateTextFile convention for re-runnable report writers (avoids
' Err 55/70 from leaked handles - see [[feedback_fso_file_writes]]).
' --------------------------------------------------------------------------
Private Sub WriteReportFileTo(ByVal docFolderPath As String, ByVal fileName As String, _
                               ByVal sContent As String)
    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")

    If Dir(docFolderPath & "\rpt", vbDirectory) = "" Then
        oFSO.CreateFolder docFolderPath & "\rpt"
    End If

    Dim oStream As Object
    Set oStream = oFSO.CreateTextFile(docFolderPath & "\rpt\" & fileName, True, False)
    oStream.Write sContent
    oStream.Close
End Sub

' --------------------------------------------------------------------------
' HaltExport - the single halt mechanism every pass uses. Sets
' m_haltFired so ExportScriptureOnlyDocx's orchestration loop stops
' immediately without closing or saving the working duplicate (per the
' plan's "halt immediately, never catch-and-continue" methodology).
' Deliberately Debug.Print, not MsgBox - see [[feedback_vba_errors_to_immediate]].
' --------------------------------------------------------------------------
Private Sub HaltExport(ByVal passName As String, ByVal reason As String)
    ExportLog "=== HALT in " & passName & " ==="
    ExportLog reason
    m_haltFired = True
    m_issues = m_issues + 1
End Sub

' ==========================================================================
' GetExportSettings
' ==========================================================================
' Single parameter table for the export (plan Doc, v1.0 review finding 8).
' Late-bound Scripting.Dictionary. Defaults reproduce the v1.0 baseline.
' Only keys that a pass actually reads are defined - add a key in the same
' change that adds the pass that uses it.
' ==========================================================================
Public Function GetExportSettings() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    d("ExportVersion") = "1.1.1"
    ' Remove manual (optional) hyphens and turn off automatic hyphenation.
    d("StripOptionalHyphens") = True
    ' EmphasisBlack character style removed (text takes VerseText);
    ' EmphasisRed character style replaced by Words of Jesus.
    d("ReplaceEmphasisStyles") = True
    ' VerseText paragraph alignment: "left" (v1.0), "justify" (the docm),
    ' "center", "right"; "" leaves the style as it is.
    d("VerseTextAlignment") = "left"
    ' Delete the fixed list in GetPurgeStyles (unused custom styles, per
    ' rpt\RadiantWordBibleStyleInventory.txt); halts if any is still in use.
    d("PurgeUnusedStyles") = True
    ' Post-save automation (python via WSL, no manual py calls):
    ' strip the orphaned customUI ribbon part from the saved .docx, then
    ' verify against a baseline .docx (path relative to the source folder;
    ' the verify step is skipped, and logged, if the file is absent).
    d("StripRibbonAfterSave") = True
    ' RT-98 (FU-62): "" = Pass 9 compares with a snapshot of the working copy taken after Pass 4b (the current text). A path
    ' relative to the source folder names a stored docx instead; the old one, Bible\v0.0.RadiantWordBible.docx, holds the v1.1
    ' text and fails after any verse edit (rvw\RWB Export Pass 9 Baseline Issue 2026-11-15.md in aeBibleAddin).
    d("BaselineDocxRelPath") = ""
    ' RT-31: embed the three free fonts in the saved .docx (Word's "Embed fonts in the file") and halt-check the
    ' embedded set after the save (py\check_embedded_fonts.py). On in the export copy only; the dev docm is untouched.
    d("EmbedFonts") = True
    ' RT-40 (R111-6 a): Word's Options.StoreRSIDOnSave is switched off for the export save only (the docx then has no w:rsid attributes
    ' and no split runs; proven on a copy 2026-11-07) and restored right after, and again on every exit path.
    d("StripRsids") = True
    ' RT-40 (R111-6 c, F8): a halting audit of the work copy: a run in a font outside Carlito, Noto Sans, Liberation Serif stops the export.
    d("FontAuditHalt") = True
    ' RT-40 (R111-6 d, F6): Title and a custom RWB_Version property in the exported docx (optional, owner decision S-2; the title also
    ' becomes the title of the PDFs, which otherwise show the first heading).
    d("SetDocumentProperties") = True
    ' RT-40: after the save and the checks, aeRWB npm run rwb.fontsfinish subsets the embedded fonts to the six faces the Bible uses,
    ' rewrites every Microsoft font name, checks the result independently and replaces the docx. Needs Node on the PATH of this Word.
    d("FinishFontsInNode") = True
    d("RwbToolsFolder") = "C:\adaept\aeRWB"
    ' RT-146e (PB-2, owner 2026-11-28: no change to src and no docm move): the folder for the docx, the work copy and the Pass 9
    ' snapshot. Empty = the folder of the source docm (the behaviour before RT-146e). Refused: a missing folder, a folder under
    ' OneDrive (backup only), the src folder. A full path, for example C:\adaept\aeTest\export\.
    d("ScriptureDocxOutputFolder") = ""
    Set GetExportSettings = d
End Function

' ==========================================================================
' ScriptureDocxOutputFolderFor (RT-146e, PB-2)
' --------------------------------------------------------------------------
' The folder (with a trailing backslash) for the export outputs: the setting ScriptureDocxOutputFolder, or the source folder when it
' is empty. Returns "" and sets m_docxOutputFolderError (see ScriptureDocxOutputFolderError) when the folder does not exist, is
' under OneDrive, or is the src folder of the project. Public so a test can call it.
' ==========================================================================
Public Function ScriptureDocxOutputFolderFor(ByVal sourceFolderPath As String, ByVal wantedFolder As String) As String
    Dim fso As Object
    Dim folderPath As String
    m_docxOutputFolderError = ""
    folderPath = Trim$(wantedFolder)
    If Len(folderPath) = 0 Then folderPath = sourceFolderPath
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        m_docxOutputFolderError = "ScriptureDocxOutputFolder does not exist: " & folderPath
    ElseIf InStr(1, folderPath, "\OneDrive", vbTextCompare) > 0 Then
        m_docxOutputFolderError = "ScriptureDocxOutputFolder is under OneDrive (backup only, never a work folder): " & folderPath
    ElseIf StrComp(folderPath, sourceFolderPath & "src\", vbTextCompare) = 0 Then
        m_docxOutputFolderError = "ScriptureDocxOutputFolder is the src folder of the project: " & folderPath
    Else
        ScriptureDocxOutputFolderFor = folderPath
    End If
End Function

' RT-146e: during an export the verify reports go to rpt\ of the source folder (they are tracked there), also when the work copy
' sits in another export folder; a verify routine run on its own writes beside its document, as before.
Private Function ReportFolderFor(ByVal oDoc As Object) As String
    If m_exportRunning And Len(m_reportFolder) > 0 Then
        ReportFolderFor = m_reportFolder
    Else
        ReportFolderFor = oDoc.Path
    End If
End Function

Public Function ScriptureDocxOutputFolderError() As String
    ScriptureDocxOutputFolderError = m_docxOutputFolderError
End Function

' ==========================================================================
' ScriptureRangeAfterFront
' ==========================================================================
' The range from the start of the first section after the leading RWBFront sections to the end of the document (the whole document
' when there is no front matter). Used by the passes that must leave the front matter exactly as the owner typed it.
' ==========================================================================
Private Function ScriptureRangeAfterFront(ByVal oDoc As Object) As Object
    Dim nFront As Long
    Dim oRng As Object

    nFront = basRwbFrontMatter.CountLeadingFrontSections(oDoc)
    Set oRng = oDoc.Content
    If nFront > 0 And nFront < oDoc.Sections.Count Then oRng.Start = oDoc.Sections(nFront + 1).Range.Start
    Set ScriptureRangeAfterFront = oRng
End Function

' ==========================================================================
' Pass4b_StripOptionalHyphens
' ==========================================================================
' Deletes every manual optional hyphen (Word "^-", Chr(31)) from the main
' story and turns off automatic hyphenation. Real hyphens and non-breaking
' hyphens are left alone. The leading RWB front-matter sections (basRwbFrontMatter) are NOT touched: their optional hyphens are the
' owner's own line-break choices and must reach the export (2026-11-12; the docm uses <w:softHyphen/>, Range.Text shows Chr(31)). Returns the number of optional hyphens still
' present afterwards (expected 0). Must run before any pagination-dependent
' pass (Pass 6/8): removal changes line breaks.
' ==========================================================================
Private Function Pass4b_StripOptionalHyphens(ByVal oDoc As Object) As Long
    On Error GoTo PROC_ERR

    Dim oRng As Object
    Dim removed As Long

    Set oRng = ScriptureRangeAfterFront(oDoc)
    With oRng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = "^-"
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
    End With

    oDoc.AutoHyphenation = False

    ' Verify: Count survivors
    Dim remaining As Long
    Set oRng = ScriptureRangeAfterFront(oDoc)
    With oRng.Find
        .ClearFormatting
        .Text = "^-"
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        Do While .Execute
            remaining = remaining + 1
            oRng.Collapse wdCollapseEnd
        Loop
    End With

    ExportLog "Pass4b_StripOptionalHyphens: remaining=" & remaining & _
        ", AutoHyphenation=" & oDoc.AutoHyphenation
    Pass4b_StripOptionalHyphens = remaining

PROC_EXIT:
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.Pass4b_StripOptionalHyphens | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    Pass4b_StripOptionalHyphens = -1
    Resume PROC_EXIT
End Function

' ==========================================================================
' Pass4b2_SaveBaselineSnapshot (RT-98, FU-62)
' --------------------------------------------------------------------------
' Saves the working copy, as it is after the strip passes and the hyphen removal, as RadiantWordBible_baseline.docx next to it.
' Pass 9 compares the final docx with this file. SaveAs2 renames the document in memory; the later SaveAs2 to the destination
' is unaffected (the export already converts the docm to a docx there). `sourceFolderPath` is the folder of the source (with the
' trailing backslash); SourceFolder is a local of ExportScriptureOnlyDocx, not visible here. Returns the path, or "" on failure.
' ==========================================================================
Private Function Pass4b2_SaveBaselineSnapshot(ByVal oDoc As Object, ByVal sourceFolderPath As String) As String
    On Error GoTo PROC_ERR
    Dim snapshotPath As String
    snapshotPath = sourceFolderPath & "RadiantWordBible_baseline.docx"
    If Dir(snapshotPath) <> "" Then Kill snapshotPath
    oDoc.SaveAs2 fileName:=snapshotPath, FileFormat:=wdFormatXMLDocument
    ExportLog "Pass4b2_SaveBaselineSnapshot: saved " & snapshotPath
    Pass4b2_SaveBaselineSnapshot = snapshotPath
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.Pass4b2_SaveBaselineSnapshot | Erl: " & Erl & " | Err " & Err.Number & ": " & Err.Description
    Pass4b2_SaveBaselineSnapshot = ""
End Function

' ==========================================================================
' Pass4c_ReplaceEmphasisStyles
' ==========================================================================
' B2/B3 (plan Doc, 2026-10-08). Both styles are CHARACTER styles and every
' run sits inside a VerseText paragraph (OOXML check of v0.0), so:
'   EmphasisBlack -> Default Paragraph Font (run takes VerseText formatting)
'   EmphasisRed   -> Words of Jesus
' Format-only Find/Replace on the style, no per-run iteration.
'
' In-Word checks (cheap): full text identical, paragraph Count identical,
' zero remaining Find hits for either style. The exact "nothing else
' changed" check is offline: py\verify_char_style_change.py on the saved
' .docx against a baseline.
'
' Returns the number of violations (expected 0).
' ==========================================================================
Private Function Pass4c_ReplaceEmphasisStyles(ByVal oDoc As Object) As Long
    On Error GoTo PROC_ERR

    Dim violations As Long
    Dim textBefore As String
    Dim parasBefore As Long
    textBefore = oDoc.Content.Text
    parasBefore = oDoc.Paragraphs.Count

    ReplaceCharStyle oDoc, "EmphasisBlack", oDoc.Styles(wdStyleDefaultParagraphFont)
    ReplaceCharStyle oDoc, "EmphasisRed", oDoc.Styles("Words of Jesus")

    If oDoc.Content.Text <> textBefore Then
        violations = violations + 1
        ExportLog "Pass4c: document text changed - the style swap must not alter text."
    End If
    If oDoc.Paragraphs.Count <> parasBefore Then
        violations = violations + 1
        ExportLog "Pass4c: paragraph Count " & parasBefore & " -> " & oDoc.Paragraphs.Count
    End If
    Dim remBlack As Long
    Dim remRed As Long
    remBlack = CountCharStyleHits(oDoc, "EmphasisBlack")
    remRed = CountCharStyleHits(oDoc, "EmphasisRed")
    If remBlack <> 0 Or remRed <> 0 Then
        violations = violations + 1
        ExportLog "Pass4c: EmphasisBlack hits=" & remBlack & ", EmphasisRed hits=" & remRed & _
            ", expected 0"
    End If

    ExportLog "Pass4c_ReplaceEmphasisStyles: violations=" & violations
    Pass4c_ReplaceEmphasisStyles = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.Pass4c_ReplaceEmphasisStyles | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    Pass4c_ReplaceEmphasisStyles = violations + 1
    Resume PROC_EXIT
End Function

Private Sub ReplaceCharStyle(ByVal oDoc As Object, ByVal fromName As String, _
                             ByVal toStyle As Object)
    Dim oRng As Object
    Set oRng = oDoc.Content
    With oRng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = ""
        .Style = oDoc.Styles(fromName)
        .Replacement.Text = ""
        .Replacement.Style = toStyle
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
    End With
End Sub

Private Function CountCharStyleHits(ByVal oDoc As Object, ByVal StyleName As String) As Long
    Dim oRng As Object
    Dim n As Long
    Set oRng = oDoc.Content
    With oRng.Find
        .ClearFormatting
        .Text = ""
        .Style = oDoc.Styles(StyleName)
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        Do While .Execute
            n = n + 1
            oRng.Collapse wdCollapseEnd
        Loop
    End With
    CountCharStyleHits = n
End Function

' ==========================================================================
' ExportLog / WriteExportReport
' ==========================================================================
' ExportLog replaces Debug.Print throughout this module: it still prints to
' the Immediate window and also accumulates the line, so the whole run can
' be written to rpt\RadiantWordBibleExport.txt - a permanent, git-tracked
' record outside VBA (every halt, error, and post-save step Result).
' ==========================================================================
Private Sub ExportLog(ByVal sLine As String)
    Debug.Print sLine
    m_report = m_report & sLine & vbCrLf
End Sub

Private Sub WriteExportReport()
    If m_reportFolder = "" Then Exit Sub
    Dim sResult As String
    If m_issues = 0 Then
        sResult = "Result: CLEAN (0 issues)"
    Else
        sResult = "Result: NOT CLEAN (" & m_issues & " issue(s))"
    End If
    On Error Resume Next
    WriteReportFileTo m_reportFolder, "RadiantWordBibleExport.txt", _
        m_report & vbCrLf & sResult & vbCrLf
    If Err.Number <> 0 Then Debug.Print "WriteExportReport failed: Err " & Err.Number & _
        " - " & Err.Description
    Err.Clear
End Sub

' ==========================================================================
' RunPythonStep
' ==========================================================================
' Runs a project py\ script inside WSL (python3 -I, per the project's WSL
' convention) and waits for it. Output is captured to a temp file and
' logged. Returns the script's exit code (-1 if it could not be launched).
' wsl.exe --exec passes arguments without a Shell, so spaces are safe.
' ==========================================================================
Private Function RunPythonStep(ByVal stepName As String, ByVal scriptWinPath As String, _
                               ByVal args As Variant) As Long
    On Error GoTo PROC_ERR

    Dim cmd As String
    Dim i As Long
    cmd = "wsl.exe --exec python3 -I " & Chr(34) & ToWslPath(scriptWinPath) & Chr(34)
    For i = LBound(args) To UBound(args)
        cmd = cmd & " " & Chr(34) & ToWslPath(CStr(args(i))) & Chr(34)
    Next i

    RunPythonStep = RunCommandStep(stepName, cmd)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in basBibleOnlyExport.RunPythonStep | Err: " & Err.Number & " | " & _
        Err.Description
    RunPythonStep = -1
    Resume PROC_EXIT
End Function

' RT-40: a Node step of aeRWB (Windows Node, paths as they are, not WSL). Same logging and exit code as RunPythonStep.
Private Function RunNodeStep(ByVal stepName As String, ByVal scriptWinPath As String, _
                             ByVal args As Variant) As Long
    On Error GoTo PROC_ERR

    Dim cmd As String
    Dim i As Long
    cmd = "node " & Chr(34) & scriptWinPath & Chr(34)
    For i = LBound(args) To UBound(args)
        cmd = cmd & " " & Chr(34) & CStr(args(i)) & Chr(34)
    Next i
    RunNodeStep = RunCommandStep(stepName, cmd)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in basBibleOnlyExport.RunNodeStep | Err: " & Err.Number & " | " & Err.Description
    RunNodeStep = -1
    Resume PROC_EXIT
End Function

' The shared part of the post-save steps: run the command line hidden through cmd.exe, log its output and exit code, return the code.
Private Function RunCommandStep(ByVal stepName As String, ByVal cmd As String) As Long
    On Error GoTo PROC_ERR

    Dim outFile As String
    outFile = Environ$("TEMP") & "\rwb_export_step.txt"
    If Dir(outFile) <> "" Then Kill outFile

    ExportLog stepName & ": running " & cmd
    Dim oShell As Object
    Set oShell = CreateObject("WScript.Shell")
    Dim rc As Long
    ' cmd /c wrapper (outer quotes) so the output redirection works
    rc = oShell.Run("cmd.exe /c " & Chr(34) & cmd & " > " & Chr(34) & outFile & Chr(34) & _
        " 2>&1" & Chr(34), 0, True)

    If Dir(outFile) <> "" Then
        Dim oFSO As Object
        Set oFSO = CreateObject("Scripting.FileSystemObject")
        Dim oTS As Object
        Set oTS = oFSO.OpenTextFile(outFile, 1)
        Dim sOut As String
        If Not oTS.AtEndOfStream Then sOut = oTS.ReadAll
        oTS.Close
        If Len(sOut) > 0 Then ExportLog sOut
    End If
    ExportLog stepName & ": exit code " & rc

    RunCommandStep = rc

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in basBibleOnlyExport.RunCommandStep | Err: " & Err.Number & " | " & Err.Description
    RunCommandStep = -1
    Resume PROC_EXIT
End Function

' RT-40 (R111-6 a): put Word's own option back to what it was before the export changed it. Safe to call any number of times, from
' every exit path; the option belongs to the user's Word, not to the export.
Private Sub RestoreRsidOption()
    If Not m_rsidChanged Then Exit Sub
    On Error Resume Next
    Options.StoreRSIDOnSave = m_rsidWas
    If Err.Number = 0 Then ExportLog "Options.StoreRSIDOnSave restored to " & m_rsidWas
    Err.Clear
    m_rsidChanged = False
End Sub

' RT-40 (R111-6 d, F6): the title and the export version in the properties of the exported docx. Late bound, like the rest of the module.
Private Sub SetExportDocumentProperties(ByVal oDoc As Object, ByVal versionText As String)
    Const TITLE_TEXT As String = "Radiant Word Bible"
    Const PROPERTY_TYPE_STRING As Long = 4
    oDoc.BuiltInDocumentProperties("Title").value = TITLE_TEXT
    On Error Resume Next
    oDoc.CustomDocumentProperties("RWB_Version").value = versionText
    If Err.Number <> 0 Then
        Err.Clear
        oDoc.CustomDocumentProperties.Add name:="RWB_Version", LinkToContent:=False, Type:=PROPERTY_TYPE_STRING, value:=versionText
    End If
    On Error GoTo 0
    ExportLog "Pass7_Properties: Title = " & TITLE_TEXT & ", RWB_Version = " & versionText
End Sub

' C:\a\b -> /mnt/c/a/b
Private Function ToWslPath(ByVal winPath As String) As String
    Dim p As String
    p = Replace(winPath, "\", "/")
    If Len(p) >= 2 And Mid$(p, 2, 1) = ":" Then
        p = "/mnt/" & LCase$(Left$(p, 1)) & Mid$(p, 3)
    End If
    ToWslPath = p
End Function

' ==========================================================================
' Pass4d_SetVerseTextAlignment
' ==========================================================================
' v1.0 task (plan Doc, 2026-10-08): the docm's VerseText style is Justified;
' the export wants it left aligned (setting VerseTextAlignment). Applied to
' the style definition of the disposable working copy only - never the
' production docm - through the object model (no Modify Style dialog).
' Any VerseText paragraph carrying a direct alignment override is also
' corrected and counted in the log.
'
' Checks: full text and paragraph Count unchanged; afterwards no VerseText
' paragraph has a different alignment. Returns the violation Count
' (expected 0). The saved .docx is re-checked offline by
' py\verify_char_style_change.py --verse-align.
' ==========================================================================
Private Function Pass4d_SetVerseTextAlignment(ByVal oDoc As Object, _
                                              ByVal alignName As String) As Long
    On Error GoTo PROC_ERR

    Dim violations As Long
    Dim want As Long
    Select Case LCase$(alignName)
        Case "left": want = wdAlignParagraphLeft
        Case "justify": want = wdAlignParagraphJustify
        Case "center": want = wdAlignParagraphCenter
        Case "right": want = wdAlignParagraphRight
        Case Else
            ExportLog "Pass4d: unknown VerseTextAlignment """ & alignName & """"
            Pass4d_SetVerseTextAlignment = 1
            Exit Function
    End Select

    Dim textBefore As String
    Dim parasBefore As Long
    textBefore = oDoc.Content.Text
    parasBefore = oDoc.Paragraphs.Count

    oDoc.Styles("VerseText").ParagraphFormat.Alignment = want

    Dim oPara As Object
    Dim nOverride As Long
    Dim nVerse As Long
    For Each oPara In oDoc.Paragraphs
        If oPara.Style.NameLocal = "VerseText" Then
            nVerse = nVerse + 1
            If oPara.Alignment <> want Then
                nOverride = nOverride + 1
                oPara.Alignment = want
            End If
        End If
    Next oPara

    If oDoc.Content.Text <> textBefore Then
        violations = violations + 1
        ExportLog "Pass4d: document text changed - alignment must not alter text."
    End If
    If oDoc.Paragraphs.Count <> parasBefore Then
        violations = violations + 1
        ExportLog "Pass4d: paragraph Count " & parasBefore & " -> " & oDoc.Paragraphs.Count
    End If

    ExportLog "Pass4d_SetVerseTextAlignment: " & alignName & ", " & nVerse & _
        " VerseText paragraph(s), " & nOverride & " direct override(s) corrected, violations=" & _
        violations
    Pass4d_SetVerseTextAlignment = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.Pass4d_SetVerseTextAlignment | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    Pass4d_SetVerseTextAlignment = violations + 1
    Resume PROC_EXIT
End Function

' Strips the control characters Word adds to Range.Text (CR, LF, Chr(7))
' and trims, so header strings compare on their visible text.
Private Function NormHeaderText(ByVal s As String) As String
    NormHeaderText = Trim$(Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), Chr(7), ""))
End Function

' ==========================================================================
' InspectStyleUsage
' ==========================================================================
' Read-only inventory for the style purge (plan finding 9). Opens docPath
' read-only (default: RadiantWordBible.docx beside ActiveDocument), classifies
' every style that is in use or custom as USED (applied somewhere in any
' story, or to a table), BASE-ONLY (not applied, but a base or linked style
' of a used style, so deleting it would change a used style) or UNUSED, and
' writes rpt\RadiantWordBibleStyleInventory.txt. Deletes nothing.
' Built-in styles that are not InUse are only counted (they cannot be deleted).
' ==========================================================================
Public Sub InspectStyleUsage(Optional ByVal docPath As String)
    On Error GoTo PROC_ERR

    If docPath = "" Then docPath = ActiveDocument.Path & "\RadiantWordBible.docx"
    Dim sFolder As String
    sFolder = Left$(docPath, InStrRev(docPath, "\") - 1)

    Dim oDoc As Object
    Set oDoc = Documents.Open(fileName:=docPath, ReadOnly:=True, _
        AddToRecentFiles:=False, Visible:=False)

    Dim dUsed As Object, dBase As Object
    Set dUsed = CreateObject("Scripting.Dictionary")
    Set dBase = CreateObject("Scripting.Dictionary")

    Dim oSty As Object, oRng As Object, oStory As Object
    Dim nSkippedBuiltIn As Long

    ' Pass A - applied styles. Paragraph styles come from one walk of every
    ' story (a per-style Find missed the header/footer stories, 2026-10-09).
    ' A paragraph style that is not applied is also checked through its linked
    ' character style (Find, every story). Custom character styles use Find over
    ' every story; built-in character styles use the main story only (speed).
    Dim dParaUsed As Object
    Dim nStories As Long
    Dim oLink As Object
    Dim isUsed As Boolean
    Set dParaUsed = CollectUsedParagraphStyles(oDoc, nStories)
    For Each oSty In oDoc.Styles
        If oSty.Type = wdStyleTypeParagraph Or oSty.Type = wdStyleTypeCharacter Then
            If oSty.InUse Or Not oSty.BuiltIn Then
                isUsed = False
                If oSty.Type = wdStyleTypeParagraph Then
                    isUsed = dParaUsed.Exists(oSty.NameLocal)
                    If Not isUsed Then
                        Set oLink = GetLinkedStyle(oSty)
                        If Not oLink Is Nothing Then
                            If oSty.BuiltIn Then
                                isUsed = StoryHasStyle(oDoc.Content, oLink)
                            Else
                                isUsed = StyleInUseAnywhere(oDoc, oLink)
                            End If
                        End If
                    End If
                ElseIf oSty.BuiltIn Then
                    isUsed = StoryHasStyle(oDoc.Content, oSty)
                Else
                    isUsed = StyleInUseAnywhere(oDoc, oSty)
                End If
                If isUsed Then dUsed(oSty.NameLocal) = True
            Else
                nSkippedBuiltIn = nSkippedBuiltIn + 1
            End If
        End If
    Next oSty

    ' Table styles applied to a table.
    Dim oTbl As Object
    For Each oTbl In oDoc.Tables
        On Error Resume Next
        dUsed(oTbl.Style.NameLocal) = True
        Err.Clear
        On Error GoTo PROC_ERR
    Next oTbl

    ' Pass B - base and linked styles of used styles.
    Dim k As Variant, oCur As Object, sNm As String, guard As Long
    For Each k In dUsed.Keys
        Set oCur = oDoc.Styles(CStr(k))
        On Error Resume Next
        sNm = ""
        sNm = oCur.LinkStyle.NameLocal
        If sNm <> "" Then If Not dUsed.Exists(sNm) Then dBase(sNm) = "linked to " & k
        Err.Clear
        guard = 0
        Do
            sNm = ""
            sNm = CStr(oCur.BaseStyle)
            Err.Clear
            If sNm = "" Then Exit Do
            If Not dUsed.Exists(sNm) Then dBase(sNm) = "base of " & k
            Set oCur = oDoc.Styles(sNm)
            guard = guard + 1
        Loop While guard < 20
        On Error GoTo PROC_ERR
    Next k

    ' Pass C - report.
    Dim sUsed As String, sBase As String, sUnusedCustom As String, sUnusedBuiltIn As String
    Dim nUsed As Long, nBase As Long, nUC As Long, nUB As Long, sType As String
    For Each oSty In oDoc.Styles
        If oSty.Type = wdStyleTypeParagraph Or oSty.Type = wdStyleTypeCharacter _
           Or oSty.Type = wdStyleTypeTable Then
            Select Case oSty.Type
                Case wdStyleTypeParagraph: sType = "para"
                Case wdStyleTypeCharacter: sType = "char"
                Case Else: sType = "table"
            End Select
            sNm = oSty.NameLocal
            If dUsed.Exists(sNm) Then
                nUsed = nUsed + 1
                sUsed = sUsed & "  [" & sType & "] " & sNm & vbCrLf
            ElseIf dBase.Exists(sNm) Then
                nBase = nBase + 1
                sBase = sBase & "  [" & sType & "] " & sNm & "  (" & dBase(sNm) & ")" & vbCrLf
            ElseIf Not oSty.BuiltIn Then
                nUC = nUC + 1
                sUnusedCustom = sUnusedCustom & "  [" & sType & "] " & sNm & vbCrLf
            ElseIf oSty.InUse Then
                nUB = nUB + 1
                sUnusedBuiltIn = sUnusedBuiltIn & "  [" & sType & "] " & sNm & vbCrLf
            End If
        End If
    Next oSty

    Dim sOut As String
    sOut = "---- RadiantWordBible style inventory " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " ----" & vbCrLf & _
        "Document: " & docPath & vbCrLf & _
        "Styles in document: " & oDoc.Styles.Count & vbCrLf & _
        "USED: " & nUsed & " | BASE-ONLY: " & nBase & _
        " | UNUSED custom (purge candidates): " & nUC & _
        " | UNUSED built-in, InUse flag set (not deletable): " & nUB & _
        " | latent built-in skipped: " & nSkippedBuiltIn & vbCrLf & vbCrLf & _
        "== USED (" & nUsed & ") ==" & vbCrLf & sUsed & vbCrLf & _
        "== BASE-ONLY (" & nBase & ") - keep, used styles depend on them ==" & vbCrLf & sBase & vbCrLf & _
        "== UNUSED custom (" & nUC & ") - purge candidates ==" & vbCrLf & sUnusedCustom & vbCrLf & _
        "== UNUSED built-in (" & nUB & ") - cannot be deleted ==" & vbCrLf & sUnusedBuiltIn
    WriteReportFileTo sFolder, "RadiantWordBibleStyleInventory.txt", sOut
    Debug.Print "InspectStyleUsage: used=" & nUsed & " base-only=" & nBase & _
        " unused custom=" & nUC & " -> " & sFolder & "\rpt\RadiantWordBibleStyleInventory.txt"

PROC_EXIT:
    On Error Resume Next
    If Not oDoc Is Nothing Then oDoc.Close SaveChanges:=wdDoNotSaveChanges
    Exit Sub
PROC_ERR:
    Debug.Print "InspectStyleUsage: Err " & Err.Number & " - " & Err.Description
    Resume PROC_EXIT
End Sub

Private Function StoryHasStyle(ByVal oRng As Object, ByVal oSty As Object) As Boolean
    Dim oFind As Object
    Set oFind = oRng.Duplicate
    With oFind.Find
        .ClearFormatting
        .Text = ""
        .Style = oSty
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        StoryHasStyle = .Execute
    End With
End Function

' ==========================================================================
' GetPurgeStyles
' ==========================================================================
' TheHeaders / TheFooters are deliberately NOT listed (2026-10-09): the
' header and footer paragraphs use them (baseline v0.0: 132 + 1 paragraphs).
' InspectStyleUsage's per-style Find and the old Pass 4e Find both missed
' header/footer stories, so earlier exports silently deleted them; the
' paragraph walk in Pass 4e caught it.
' The 39 unused custom styles found by InspectStyleUsage on the 2026-10-08
' clean export (rpt\RadiantWordBibleStyleInventory.txt). SpeakerLabel is
' deliberately NOT listed: its linked character style SpeakerLabelChar
' formats the Song of Solomon speaker names (212 chars) and Word deletes a
' linked pair together (caught by Pass9 on the first run). A fixed list on
' purpose: "delete everything unused" could silently remove a style a later
' change starts to need.
' ==========================================================================
Public Function GetPurgeStyles() As Variant
    GetPurgeStyles = Array( _
        "Acknowledgments", "AuthorBodyText", "AuthorBookRef", "AuthorBookRefHeader", _
        "AuthorBookSections", "AuthorListItem", "AuthorListItemBody", "AuthorListItemTab", _
        "AuthorSectionHead", "Blank line", "BodyTextTopLineCPBB", "BookHyperlink", _
        "Brief", "CenterSubText", "Contents", "ContentsRef", "Cover", _
        "CustomParaAfterH1", "CustomParaAfterH1-2nd", "DatAuthRef", "EmphasisBlack", _
        "EmphasisRed", "End Note normal", "Footnote crossreference", "Footnote normal", _
        "FrontPageBodyText", "FrontPageTopLine", "Glossary", "Horizontal Rule", "Index", _
        "Introduction", "Paragraph", "Paragraph Continuation", "ParallelHeader", _
        "ParallelText", "Picture Caption", _
        "TitleEyebrow", "TitleOnePage", "TitleVersion")
End Function

' ==========================================================================
' Pass4e_PurgeUnusedStyles
' ==========================================================================
' Deletes each style in GetPurgeStyles. A style that is still applied in any
' story is NOT deleted and counts as a violation (halts the export). A style
' already absent is logged and skipped (re-runs stay clean). After the loop
' every listed style must be gone, and the document text and paragraph Count
' must be unchanged. Returns the number of violations (expected 0).
' ==========================================================================
Private Function Pass4e_PurgeUnusedStyles(ByVal oDoc As Object) As Long
    On Error GoTo PROC_ERR

    Dim violations As Long
    Dim textBefore As String
    Dim parasBefore As Long
    textBefore = oDoc.Content.Text
    parasBefore = oDoc.Paragraphs.Count

    Dim vNames As Variant
    vNames = GetPurgeStyles()
    Dim i As Long
    Dim nDeleted As Long
    Dim nAbsent As Long
    Dim oSty As Object
    Dim oLink As Object
    Dim styleApplied As Boolean
    Dim nFinds As Long
    Dim nStories As Long
    Dim dParaUsed As Object
    Dim tSub As Double
    Dim why As String
    Dim dFlagged As Object
    Set dFlagged = CreateObject("Scripting.Dictionary")
    dFlagged.CompareMode = 1

    ' Usage scan (2026-10-09: one Find per style over every story took 156-295 s
    ' for 41 styles). Paragraph styles in use come from ONE walk of every story;
    ' Find is kept only for character styles and for the linked character style
    ' of a paragraph style (a run can carry the linked "<name> Char" style
    ' without the paragraph style showing up - the SpeakerLabelChar lesson).
    ' Those Finds cover the MAIN story only (a Find over all 143 stories cost
    ' ~12 s per style, 154 s for 13 styles on 2026-10-09). Character-style
    ' use in headers/footers is therefore not checked here; Pass 9 check 6
    ' (baseline header/footer styles must survive) is the backstop, and the
    ' baseline header/footer parts contain no character styles at all.
    Dim stylesBefore As Long
    stylesBefore = oDoc.Styles.Count
    tSub = Timer
    Set dParaUsed = CollectUsedParagraphStyles(oDoc, nStories)
    SubTimer "Pass4e usage walk (" & nStories & " stories, " & dParaUsed.Count & _
        " paragraph styles in use)", tSub

    For i = LBound(vNames) To UBound(vNames)
        If Not StyleExists(oDoc, CStr(vNames(i))) Then
            nAbsent = nAbsent + 1
            ExportLog "Pass4e: already absent: " & vNames(i)
        Else
            Set oSty = oDoc.Styles(CStr(vNames(i)))
            styleApplied = False
            why = ""
            If Not oSty.BuiltIn Then
                If oSty.Type = wdStyleTypeParagraph Then
                    styleApplied = dParaUsed.Exists(oSty.NameLocal)
                    If styleApplied Then why = "applied to a paragraph (walk)"
                    If Not styleApplied Then
                        Set oLink = GetLinkedStyle(oSty)
                        If Not oLink Is Nothing Then
                            nFinds = nFinds + 1
                            styleApplied = StoryHasStyle(oDoc.Content, oLink)
                            If styleApplied Then why = "Find hit on linked style """ & oLink.NameLocal & """"
                        End If
                    End If
                Else
                    nFinds = nFinds + 1
                    styleApplied = StoryHasStyle(oDoc.Content, oSty)
                    If styleApplied Then why = "Find hit on character style"
                End If
            End If
            If oSty.BuiltIn Then
                violations = violations + 1
                dFlagged(CStr(vNames(i))) = True
                ExportLog "Pass4e: built-in, cannot delete: " & vNames(i)
            ElseIf styleApplied Then
                violations = violations + 1
                dFlagged(CStr(vNames(i))) = True
                ExportLog "Pass4e: still in use, not deleted: " & vNames(i) & " - " & why
            Else
                oSty.Delete
                nDeleted = nDeleted + 1
            End If
        End If
    Next i
    SubTimer "Pass4e checks + deletes (" & nFinds & " Find checks)", tSub
    ' Diagnostic (2026-10-16): a run once reported every Delete as a no-op (39 "still present") although a
    ' manual Delete in the halted copy worked. Styles.Count before/after shows whether any Delete took effect.
    ExportLog "Pass4e: Styles.Count before=" & stylesBefore & ", after deletes=" & oDoc.Styles.Count & _
        " (" & nDeleted & " Delete call(s))"

    For i = LBound(vNames) To UBound(vNames)
        If StyleExists(oDoc, CStr(vNames(i))) And Not dFlagged.Exists(CStr(vNames(i))) Then
            violations = violations + 1
            ExportLog "Pass4e: still present after purge: " & vNames(i)
        End If
    Next i

    If oDoc.Content.Text <> textBefore Then
        violations = violations + 1
        ExportLog "Pass4e: document text changed - the purge must not alter text."
    End If
    If oDoc.Paragraphs.Count <> parasBefore Then
        violations = violations + 1
        ExportLog "Pass4e: paragraph Count " & parasBefore & " -> " & oDoc.Paragraphs.Count
    End If

    ExportLog "Pass4e_PurgeUnusedStyles: listed=" & (UBound(vNames) - LBound(vNames) + 1) & _
        ", deleted=" & nDeleted & ", already absent=" & nAbsent & ", violations=" & violations
    Pass4e_PurgeUnusedStyles = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    ExportLog "ERROR in basBibleOnlyExport.Pass4e_PurgeUnusedStyles | Erl: " & Erl & _
        " | Err: " & Err.Number & " | " & Err.Description
    Pass4e_PurgeUnusedStyles = violations + 1
    Resume PROC_EXIT
End Function

Private Function StyleExists(ByVal oDoc As Object, ByVal StyleName As String) As Boolean
    Dim oSty As Object
    On Error Resume Next
    Set oSty = oDoc.Styles(StyleName)
    StyleExists = (Err.Number = 0 And Not oSty Is Nothing)
    Err.Clear
End Function

Private Function StyleInUseAnywhere(ByVal oDoc As Object, ByVal oSty As Object) As Boolean
    Dim oStory As Object
    Dim oRng As Object
    For Each oStory In oDoc.StoryRanges
        Set oRng = oStory
        Do While Not oRng Is Nothing
            If StoryHasStyle(oRng, oSty) Then
                StyleInUseAnywhere = True
                Exit Function
            End If
            Set oRng = oRng.NextStoryRange
        Loop
    Next oStory
End Function

' ==========================================================================
' LapTimer / LogTimingSummary
' ==========================================================================
' Per-pass performance monitor (2026-10-09: a run took 18 min vs 7 min with
' near-identical code, and the log had too few timestamps to say which pass).
' LapTimer logs the seconds since the previous lap and keeps a table;
' LogTimingSummary prints the table and the total at the end of the report,
' so rpt\RadiantWordBibleExport.txt shows a per-pass history in git.
' Timer is seconds since midnight; a negative lap means midnight passed.
' ==========================================================================
Private Sub LapTimer(ByVal label As String)
    Dim t As Double
    Dim d As Double
    t = Timer
    d = t - m_lapStart
    If d < 0 Then d = d + 86400
    m_lapStart = t
    Dim sMem As String
    sMem = MemSnapshot()
    ExportLog "  [timing] " & label & ": " & Format$(d, "0.0") & " s | " & sMem
    m_timings = m_timings & "  " & label & String$(36 - Len(label), " ") & _
        Right$(String$(9, " ") & Format$(d, "0.0"), 9) & " s | " & sMem & vbCrLf
End Sub

' --------------------------------------------------------------------------
' MemSnapshot - Word's own memory and the machine's paging state, via WMI
' (late-bound, read-only). GetCurrentProcessId is Word's PID because VBA runs
' inside the Word process. Returns a one-line summary:
'   ws/peak/priv = Word working set / peak working set / private bytes (MB)
'   free         = free physical memory, whole machine (MB)
'   pgIn         = pages read from disk since the previous snapshot (OS-wide
'                  hard-fault reads; sustained large values = real paging)
' Also accumulates m_totalPagesIn and m_minFreeMB for the summary. Any WMI
' failure yields "n/a" fields rather than an error: this is a monitor only.
' --------------------------------------------------------------------------
Public Function MemSnapshot() As String
    On Error Resume Next
    Dim oWMI As Object
    Dim oRow As Object
    Dim ws As Double, peak As Double, priv As Double
    Dim freeMB As Double, pagesIn As Double, delta As Double
    Dim gotProc As Boolean, gotOS As Boolean, gotPg As Boolean

    Set oWMI = GetObject("winmgmts:\\.\root\cimv2")
    If oWMI Is Nothing Then
        MemSnapshot = "mem n/a (WMI unavailable)"
        Exit Function
    End If

    For Each oRow In oWMI.ExecQuery("SELECT WorkingSetSize, PeakWorkingSetSize, " & _
        "PrivatePageCount FROM Win32_Process WHERE ProcessId=" & GetCurrentProcessId())
        ws = CDbl(oRow.WorkingSetSize) / 1048576
        peak = CDbl(oRow.PeakWorkingSetSize) / 1024     ' this property is in KB, not bytes
        priv = CDbl(oRow.PrivatePageCount) / 1048576
        gotProc = (Err.Number = 0)
        Err.Clear
    Next oRow

    For Each oRow In oWMI.ExecQuery("SELECT FreePhysicalMemory FROM Win32_OperatingSystem")
        freeMB = CDbl(oRow.FreePhysicalMemory) / 1024
        gotOS = (Err.Number = 0)
        Err.Clear
    Next oRow

    For Each oRow In oWMI.ExecQuery("SELECT PagesInputPersec FROM Win32_PerfRawData_PerfOS_Memory")
        pagesIn = CDbl(oRow.PagesInputPersec)
        gotPg = (Err.Number = 0)
        Err.Clear
    Next oRow

    Dim s As String
    If gotProc Then
        s = "Word ws " & Format$(ws, "0") & " MB, peak " & Format$(peak, "0") & _
            " MB, private " & Format$(priv, "0") & " MB"
    Else
        s = "Word mem n/a"
    End If
    If gotOS Then
        s = s & " | free " & Format$(freeMB, "0") & " MB"
        If m_minFreeMB = 0 Or freeMB < m_minFreeMB Then m_minFreeMB = freeMB
    Else
        s = s & " | free n/a"
    End If
    If gotPg Then
        If m_lastPagesIn > 0 Then
            delta = pagesIn - m_lastPagesIn
            If delta < 0 Then delta = delta + 4294967296#
            m_totalPagesIn = m_totalPagesIn + delta
            s = s & " | pgIn " & Format$(delta, "0")
        Else
            s = s & " | pgIn (baseline)"
        End If
        m_lastPagesIn = pagesIn
    Else
        s = s & " | pgIn n/a"
    End If
    MemSnapshot = s
End Function

Private Sub LogTimingSummary()
    If m_timings = "" Then Exit Sub
    Dim total As Double
    total = Timer - m_runStart
    If total < 0 Then total = total + 86400
    ExportLog "---- Pass timings (seconds) ----"
    m_report = m_report & m_timings
    ExportLog "  TOTAL" & String$(31, " ") & Right$(String$(9, " ") & Format$(total, "0.0"), 9) & " s"
    ExportLog "  Paging: " & Format$(m_totalPagesIn, "0") & " pages read from disk during the run (" & _
        Format$(m_totalPagesIn * 4 / 1024, "0") & " MB at 4 KB/page, OS-wide); lowest free " & _
        "physical memory at a lap " & Format$(m_minFreeMB, "0") & " MB. Large pgIn together " & _
        "with low free memory = paging; near-zero pgIn = not paging."
End Sub

' SubTimer - log the seconds since t0 for a sub-step inside a pass, then reset
' t0. Log line only (not in the per-pass table); used to locate the cost inside
' a slow pass such as Pass 6.
Private Sub SubTimer(ByVal label As String, ByRef t0 As Double)
    Dim d As Double
    d = Timer - t0
    If d < 0 Then d = d + 86400
    t0 = Timer
    ExportLog "    [sub-timing] " & label & ": " & Format$(d, "0.0") & " s"
End Sub

' CollectUsedParagraphStyles - one walk of every story (main text, headers,
' footers, ...), returning a case-insensitive Dictionary of the paragraph style
' names applied. nStories receives the number of story ranges visited.
Private Function CollectUsedParagraphStyles(ByVal oDoc As Object, _
                                            ByRef nStories As Long) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    Dim oStory As Object
    Dim oRng As Object
    Dim oPara As Object
    nStories = 0
    For Each oStory In oDoc.StoryRanges
        Set oRng = oStory
        Do While Not oRng Is Nothing
            nStories = nStories + 1
            For Each oPara In oRng.Paragraphs
                d(oPara.Style.NameLocal) = True
            Next oPara
            Set oRng = oRng.NextStoryRange
        Loop
    Next oStory
    Set CollectUsedParagraphStyles = d
End Function

' GetLinkedStyle - the linked style of a paragraph/character style, or Nothing
' when it has none.
Private Function GetLinkedStyle(ByVal oSty As Object) As Object
    Dim oLink As Object
    On Error Resume Next
    Set oLink = oSty.LinkStyle
    If Err.Number <> 0 Then Set oLink = Nothing
    Err.Clear
    ' Accept only a genuine linked pair: a character style whose name starts
    ' with the paragraph style's name (e.g. "AuthorBodyText Char"). Cause
    ' NOT confirmed: in the 2026-10-09 12:36 run 28 styles, most of them
    ' unlinked, were all reported "in use" by this Find path; a LinkStyle
    ' that hands back an unrelated style (Find then matches everything) is
    ' the working hypothesis. The "why" text in the Pass4e log lines shows
    ' which path fired.
    If Not oLink Is Nothing Then
        If oLink.Type <> wdStyleTypeCharacter Then
            Set oLink = Nothing
        ElseIf InStr(1, oLink.NameLocal, oSty.NameLocal, vbTextCompare) <> 1 Then
            Set oLink = Nothing
        End If
    End If
    Set GetLinkedStyle = oLink
End Function
