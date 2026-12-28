VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeBibleClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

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

'=================================================================================
' Author:   Peter F. Ennis
' Date:     March 16, 2025
' Comment:  Create class for QA of Radiant Word Bible (RWB)
' History:  See comment details, basChangeLog_aeBibleClass, commit messages on GitHub
' GitHub:   https://github.com/adaept/BibleClass
'
' Classification: QA / audit / editorial support module.
'   Not part of runtime ribbon navigation flow.
'=================================================================================

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal lngMilliSeconds As Long)

Private BibleClassVERSION As String
Private BibleClassVERSION_DATE As String

Private Const vbext_ct_StdModule As Long = 1
Private Const vbext_ct_ClassModule As Long = 2
Private Const vbext_ct_MSForm As Long = 3
Private Const vbext_ct_Document As Long = 100
'
Private Const MyVerseTextFont As String = "Carlito"
'
' Define the word constant in this class module
Private Const wdNotThemeColor As Long = -1
' Default use is to not time all tests individually
Private Const bTimeAllTests As Boolean = True
' Used to store Expected results
Private oneBasedExpectedArray As Variant
Private SkippedTestNum As Long
Private Const MaxTests = 109
Private ResultArray(1 To MaxTests) As Long
Private GetPassFailArray(1 To MaxTests) As String
Private TestTimingArray(0 To MaxTests) As Variant
Private TestSessionID As String
Private Result As Long
Private TestReportFileName As String
Private Const TestReportFlag As Boolean = True
Private OneTest As Long  ' Stores the value to run a single test
Private SkipTestArray As Variant       ' Used for heavy tests to skip
Private Const AposCP As Long = &H2019  ' Apostrophe Code Point
Private Apostrophe As String
Private ContractionArrayValues As Variant
Private contra As String               ' Contraction
Private Const CARTS As Long = 52    ' Contraction Array RunTest Start
Private UnicodeString As String        ' A string of up to 3 code points
Private UnicodeLabelU As String        ' The UnicodeString label in U+ form
Private OneVersePerPara As Boolean     ' Main branch has this set True and v59 or other branch set False
Private m_ReportBuf As String          ' Accumulates TestReport lines; flushed once at end of run
Private m_lapRunStart As Double        ' Timer at the start of the run (LogTestLap)
Private m_lastFuncError As Boolean     ' Set True in any Count function PROC_ERR; checked in GetPassFail
Private m_softHyphenSplit As String    ' RT-146a: main and footnote counts of Test 102, shown in its FAIL hint
Private Const EM_DASH_CODE As Long = &H2014          ' Test 103
Private Const NO_BREAK_SPACE_CODE As Long = 160      ' Test 103
Private Const C1_FIRST_CODE As Long = &H80             ' Test 104: the C1 control characters U+0080 ...
Private Const C1_LAST_CODE As Long = &H9F              ' ... to U+009F
Private Const REPLACEMENT_CHARACTER_CODE As Long = &HFFFD  ' Test 104
Private m_lastHint As String           ' Set by Count functions on first violation; cleared in GetPassFail
Private m_verseScanDone As Boolean     ' True after EnsureVerseMarkerCounts has walked the Doc this run
Private m_verseMarkerCount As Long     ' Count of "Verse marker"-styled runs found in VerseText paragraphs
Private m_chapterVerseMarkerCount As Long  ' Count of "Chapter Verse marker"-styled runs found in VerseText paragraphs
Private m_HintArray(1 To MaxTests) As String  ' Per-test first-hit hint; printed in RunTest on FAIL
Private m_lastErrorText As String              ' the last function error (procedure, Err number and text), set by NoteFunctionError
Private m_ErrorArray(1 To MaxTests) As String  ' per test: its function error, listed after the summary line (owner bug 2026-12-27)
'==================================================================

Private Sub Class_Initialize()
    On Error GoTo PROC_ERR
    'MsgBox Application.VBE.ActiveVBProject.Name
    'MsgBox Application.Caption
    If Application.VBE.ActiveVBProject.Name = "BibleClass" Then
        Application.Caption = Application.VBE.ActiveVBProject.Name & " " & BibleClassVERSION
    End If
    Debug.Print "Class_Initialize"
    BibleClassVERSION = "0.2.0"
    BibleClassVERSION_DATE = "September 17, 2026"
    ' Reset OneTest for each run
    OneTest = 0
    SkippedTestNum = 0
    Apostrophe = ChrW$(AposCP)
    If FileNameStartsWithV59 Then
        OneVersePerPara = False
    Else
        OneVersePerPara = True
    End If
    Debug.Print "OneVersePerPara = " & OneVersePerPara
PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.Class_Initialize | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "Class_Initialize"
    Resume PROC_EXIT
End Sub

Private Sub Class_Terminate()
    On Error GoTo PROC_ERR
    Debug.Print
    Debug.Print "Class_Terminate"
    Debug.Print , Application.VBE.ActiveVBProject.Name
    Debug.Print , "BibleClass VERSION: " & BibleClassVERSION
    Debug.Print , "BibleClass VERSION_DATE: " & BibleClassVERSION_DATE
PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.Class_Terminate | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "Class_Terminate"
    Resume PROC_EXIT
End Sub

Public Property Get TheBibleClassTests(Optional ByVal varDebug As Variant) As Long
    On Error GoTo PROC_ERR

    ' Keep Windows awake for the whole run (full suite or single test); released at PROC_EXIT.
    Debug.Print "keep-awake: " & IIf(StartKeepAwake, "ON", "FAILED (the machine may sleep on its idle timer)")
    ' keep-awake does not stop Modern Standby on battery: 2026-10-18 an unattended full run on battery
    ' entered standby three times (one stall of 9,140 s) and ran about 3x slower. Plug in for long runs.
    If InStr(PowerStateLabel, "BATTERY") > 0 Then Debug.Print "WARNING: running on BATTERY (" & PowerStateLabel & ") - the screen turns off and Windows enters Modern Standby despite keep-awake, and the CPU is throttled; plug in AC for a full run."
    
    If Not CheckShowHideStatus Then
        ' Make sure all hidden characters are visible
        Debug.Print "Show/Hide is NOT set!"; " ["; "HALT!"; "]"
        Stop
    End If

    ' A full-suite run takes 15-20+ minutes, but an approved-style
    ' Priority/UnhideWhenUsed drift (Tests 77/78, "Default Paragraph
    ' Font" re-surfacing after any run touches it - see
    ' CountApprovedStylesWithUnhideWhenUsedOn's header comment) is only
    ' ever discovered at Test 77, near the end. Check it here instead,
    ' using the exact same Count functions Tests 77/78 use, so a run
    ' that would fail those two bails in seconds, not after the full
    ' suite. Skipped for single-test runs (RUN_THE_TESTS(77) etc.) -
    ' gating those would make it impossible to debug 77/78 directly.
    If IsMissing(varDebug) Or (Not IsMissing(varDebug) And VarType(varDebug) <> vbInteger) Then
        ' Full suite refuses to start on battery (owner decision 2026-10-18): on battery the screen and
        ' Windows go to Modern Standby despite keep-awake (a 9,140 s stall in one run) and the CPU is
        ' throttled (about 3x slower), so the run is slow and its timings are meaningless. Single-test
        ' runs are still allowed (they print the warning above).
        If InStr(PowerStateLabel, "BATTERY") > 0 Then
            Debug.Print "HALT - full suite refused: running on BATTERY (" & PowerStateLabel & "). Plug in AC and run again."
            Debug.Print "Running on battery (" & PowerStateLabel & ")." & vbCrLf & vbCrLf & _
                   "A full run takes up to an hour: on battery Windows enters Modern Standby despite keep-awake " & _
                   "and the CPU is throttled, so the run stalls or crawls and its timings are meaningless." & vbCrLf & vbCrLf & _
                   "Plug in AC power and run again."; " ["; "HALT - full suite refused (battery)"; "]"
            TheBibleClassTests = -1
            GoTo PROC_EXIT
        End If
        If Not CheckApprovedStylesReady Then
            Debug.Print "HALT - full suite skipped: approved-style Priority/UnhideWhenUsed drift detected (would fail Tests 77/78):"
            Debug.Print "  " & m_lastHint
            Debug.Print "Approved-style Priority/UnhideWhenUsed drift detected - " & _
                   "this would fail Tests 77/78." & vbCrLf & vbCrLf & _
                   m_lastHint & vbCrLf & vbCrLf & _
                   "(Full suite skipped)"; " ["; "HALT - full suite skipped"; "]"
            TheBibleClassTests = -1
            GoTo PROC_EXIT
        End If
    End If

    'MsgBox "TheBibleClassTests"
    If IsMissing(varDebug) Then
        Debug.Print "Get TheBibleClassTests"
        Debug.Print , "varDebug IS missing so no parameter is passed to RunBibleClassTests"
        Debug.Print , "DEBUGGING IS OFF"
        TheBibleClassTests = RunBibleClassTests
    ElseIf varDebug = "varDebug" Then
        Debug.Print "Get TheBibleClassTests"
        Debug.Print , "varDebug = " & """varDebug""" & " and IS NOT missing so blnDebug is set to True"
        Debug.Print , "DEBUGGING TURNED ON"
        TheBibleClassTests = RunBibleClassTests(varDebug)
    ElseIf VarType(varDebug) = vbInteger Then
        Debug.Print "Get TheBibleClassTests"
        OneTest = varDebug
        Debug.Print ">Running Test OneTest = varDebug"  ', "varDebug = " & varDebug
        TheBibleClassTests = RunBibleClassTests(OneTest)
    Else
        Debug.Print "Unexpected Type Parameter for varDebug !!!"
        TheBibleClassTests = -1
    End If
    
PROC_EXIT:
    StopKeepAwake
    Exit Property
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure TheBibleClassTests of Class BibleClass"
    NoteFunctionError "TheBibleClassTests"
    Resume PROC_EXIT
End Property

Private Function CheckShowHideStatus() As Boolean
    CheckShowHideStatus = ActiveWindow.View.ShowAll
End Function

' Pre-flight check for the full-suite gate above - reuses Tests 77/78's own
' Count functions directly, so this can never drift out of sync with what
' those tests actually check. True = clean (both counts are 0).
Private Function CheckApprovedStylesReady() As Boolean
    CheckApprovedStylesReady = (CountApprovedStylesWithUnhideWhenUsedOn = 0) _
        And (CountApprovedStylesWithWrongPriority = 0)
End Function

'===============================================================
' Returns True if the active document filename starts with "v59"
'===============================================================
Private Function FileNameStartsWithV59() As Boolean
    On Error GoTo PROC_ERR

    Dim fileName As String

    ' Get filename only (no path)
    fileName = ActiveDocument.Name
    FileNameStartsWithV59 = (LCase$(Left$(fileName, 3)) = "v59")

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.FileNameStartsWithV59 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "FileNameStartsWithV59"
    Resume PROC_EXIT
End Function

Private Sub InitializeGlobalResultArrayToMinusOne()
    On Error GoTo PROC_ERR

    Dim i As Long, j As Long, k As Long
    For i = 1 To MaxTests
        ResultArray(i) = -1
    Next i
    ' Session ID to be stored in TestTimingArray(0)
    For j = 0 To MaxTests
        TestTimingArray(j) = -1
    Next j
    ' Initialize GetPassFailArray
    For k = 1 To MaxTests
        GetPassFailArray(k) = "x1x1x1x1"  ' Possible values are "PASS    ", "FAIL!!!!", "SKIP!!!!"
    Next k
    m_ReportBuf = ""
    m_lastHint = ""
    Dim h As Long
    For h = 1 To MaxTests: m_HintArray(h) = "": Next h
    ' Optional: Print to Immediate window to confirm
    'For i = 1 To MaxTests
    '    Debug.Print "ResultArray(" & i & ") = " & ResultArray(i),
    'Next i

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.InitializeGlobalResultArrayToMinusOne | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "InitializeGlobalResultArrayToMinusOne"
    Resume PROC_EXIT
End Sub

Private Function ConvertToOneBasedArray(values As Variant) As Variant
    Dim strArray() As String
    Dim i As Long

    On Error GoTo PROC_ERR

    ' Resize the array to start from index 1
    ReDim strArray(1 To UBound(values) - LBound(values) + 1)
    
    ' Store the values in the array starting from index 1
    For i = 1 To UBound(values) - LBound(values) + 1
        strArray(i) = values(i - 1 + LBound(values))
    Next i
    
    ' Return the 1-based array
    ConvertToOneBasedArray = strArray

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.ConvertToOneBasedArray | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "ConvertToOneBasedArray"
    Resume PROC_EXIT
End Function

' Test 97: the theme font slots and the style font slots together (both from basDocmHygiene; 0 = clean).
Private Function CountThemeAndStyleSlotFontsOutsideAllowlist() As Long
    CountThemeAndStyleSlotFontsOutsideAllowlist = CountThemeFontsOutsideAllowlist + CountStyleSlotFontsOutsideAllowlist
End Function

Private Sub Expected1BasedArray()
    Dim Doc As Document
    Dim values As Variant
    Dim i As Long
    Dim outputString As String

    On Error GoTo PROC_ERR

    Set Doc = ActiveDocument
    If Len(Doc.Path) = 0 Then
        Debug.Print "ActiveDocument has not been saved. Cannot set TestReportFileName."
        Stop
        Exit Sub
    End If

    If OneTest = 0 Then
        ' Do not make new TestReportFileName for single tests
        Set Doc = ActiveDocument
        TestReportFileName = Doc.Path & "\rpt\TestReport.txt"
        ' Do NOT truncate here. FlushReportBuf (called once at the end of a
        ' successful run) opens this path For Output and overwrites it in
        ' one step - truncating up front meant a run that hung or crashed
        ' before reaching FlushReportBuf left the file empty instead of
        ' preserving the previous report.
    End If
    
    ' Define the Expected RunTest Result values to store in the array
    '      RunTest 1  2  3  4  5  6  7  8  9  10 11 12 13 14 15 16     17 18  19 20 21 22 23 24    25 26 27   28  29  30 31 32   33   34 35 36 37  38   39 40 41 42 43 44 45 46 47 48 49  50   51    52 53 54 55 56 57 58 59 60 61 62 63 64 65 66 67 68 69 70  71  72 73 74 75 76 77 78 79 80 81 82     83     84 85 86 87 88 89 90 91 92 93 94 95 96 97 98)
    ' Test 100 (CountContractions, RT-84, 2026-11-13): expected 0; it FAILS (15) until the contractions are changed to the full forms in the docm.
    ' Tests 101 and 102 (RT-146a, V-1 and V-2 of rvw/Code_review 2026-11-27.md section 8, 2026-11-28): 101 CountNoteDoubleSpaces expected 0 (Test 1 reads the main story only); 102 CountSoftHyphens expected 7553 = 7512 main story + 41 footnotes (the owner's hand-set optional hyphens, measured on docm 56b7d1ed; a word replacement by Find silently removes one).
    ' Test 103 (owner 2026-11-29): CountSpacedEmDashes expected 0 - an em dash has no space before or after it, as in the verse text (219 em dashes, none spaced); found 3 outside the verses (p18988 twice, footnote 103).
    ' Test 105 (RT-142, owner 2026-12-01): CountBackMatterMismatches expected 0 - the Names of God appendix equals frontmatter/rwb-back-matter.txt (paragraphs, styles, text, italics, place, header).
    ' Test 16 moved 2026-12-02 (owner-approved, the docm decides): 33877 to 33878 (+1 paragraph: the Contents row 'Names of God' added by basPageLists.RegeneratePageListsInDocm, FU-143; the session docm 153a7b45 against the pre-session copy d2144e84: only index and Contents rows changed).
    ' Test 108 (K-12, owner 2026-12-06): CountDivineNamePlaceMismatches expected 0 - the 645 LORD places of the pinned list census/divine-name-lord-places.tsv carry DivineName or DivineNameEmphasis and no other run does (basDivineNameStyle).
    ' Tests 106 and 107 (FU-143, owner 2026-12-02): CountBibleIndexPageMismatches and CountContentsPageMismatches expected 0 - the page numbers of the Bible index and the Contents equal the displayed page of their targets (basPageLists; measured 70 wrong before the first RegeneratePageListsInDocm).
    ' Test 104 (owner 2026-11-29): CountEncodingDamage expected 0 - no C1 control character U+0080 to U+009F and no replacement character U+FFFD (the marks of text decoded with the wrong encoding); wrong in every language.
    ' Baselines moved 2026-11-12 by the RWB front matter (RT-22a, follow-up FU-46): 3 front sections (Test 27 and 50: 145 to 148; Test 28: 79 to 82),
    ' 16 front paragraphs (Test 16: 33826 to 33842), 6 RWBFront paragraph styles (Test 49: 41 to 47), the ". (" before the licence URL in the
    ' copyright line (Test 9: 7 to 8) and the tab-only footer: the three tab-only spacers of the old first section are replaced by the first front
    ' section's own tab-only footer (Word does not keep an empty footer), which Test 47 reads once for each of the 6 sections that link to it
    ' (Test 47: 3 to 6). Tests 36 and 50 stay at 0 and 148 once the front sections use TheFooters and TheHeaders.
    ' Test 16 and Test 49 moved 2026-11-15 (owner-approved, the docm decides): Test 16 33842 to 33853 (+11 paragraphs: the Foreword, 10, and the trademark paragraph, 1);
    ' Test 49 47 to 45 (the Header and Footer paragraph styles are no longer used after the RT-84 fix, so 41 + 6 RWBFront - 2 = 45; Test 84 now 0).
    ' Test 16 moved again 2026-11-18 (owner-approved, the docm decides): 33853 to 33855 (+2 paragraphs: the Foreword split made by the owner in the docm session of 2026-11-17; proved by the session logs: 33853 after the 14-edit run, 33855 when the question word order run opened).
    ' Tests 16, 27, 29, 49 and 50 moved 2026-12-01 (owner-approved, the docm decides) by the Names of God appendix (RT-142, inserted after
    ' Revelation as its own section): Test 16 33855 to 33877 (+21 appendix paragraphs and the empty carrier of its section break), Tests 27
    ' and 50 148 to 149 (+1 section), Test 29 66 to 67 (its header 'Names of God' is a title-only header without the tab, decision L-2),
    ' Test 49 45 to 47 (+RWBBackHeading, RWBBackBody). Test 99 allows RWBFrontItalic inside those two styles (decision L-4).
    ' Tests 16 and 102 moved 2026-12-06 (owner-approved, the docm decides): Test 16 33878 to 33877 (-1 paragraph: the owner deleted the
    ' appendix paragraph 'A complete list of these quotations is planned for a later edition.'); Test 102 7553 to 7556 (main 7512 to
    ' 7515: three soft hyphens the owner set by hand, in the Foreword 'It is recognized...' paragraph, 'belong-ing' in the appendix
    ' introduction and 'com-plete' in its New Testament paragraph; footnotes still 41). Docm 70290f7d, run 20261206-223951.
    ' Tests 9, 16 and 102 moved 2026-12-12 (owner-approved, the docm decides) by the owner's front-matter edits of 2026-12-11 (docm
    ' 31578b48; frontmatter/rwb-front-matter.txt): the CC0 dedication and the ISBN placeholder line removed from the copyright page.
    ' Test 9 8 to 7 (the '. (' before the CC0 licence URL, added 2026-11-12, is gone); Test 16 33877 to 33875 (-2 paragraphs);
    ' Test 102 7556 to 7554 (main 7515 to 7513: the hand-set soft hyphens 'mod-ify' and 'app-reciated' of the CC0 paragraph; footnotes
    ' still 41). Docm 2fed1116, run 20261212-191326 (105 of 108, these three only).
    ' Tests 16, 93 and 109 moved 2026-12-27 (R1224-18, owner decisions 2026-12-27; values measured on a copy of docm c91ba66a with
    ' the six Historical Parallels timelines rebuilt as tables, aeBibleAddin plan R1224-18 section 8): Test 16 33875 to 34079 (+34
    ' paragraphs per table: 6 rows, 26 cells, 6 row ends); Test 93 2 to 38 (every table row brings one Normal row-end paragraph
    ' that cannot be restyled: the 2 of the index tables plus 6 per timeline table); Test 109 CountParallelsTimelineMismatches
    ' expected 0 (the six timelines equal data/historical-parallels.en-US.txt). They hold once RebuildParallelsTimelinesInDocm has run.
    values = Array(0, 0, 0, 0, 0, 0, 0, 0, 7, 1, 0, 0, 0, 0, 1, 34079, 0, 66, 0, 0, 3, 0, 0, 1000, 1, 0, 149, 82, 67, 0, 1, 191, 191, 0, 0, 0, 99, 145, 0, 0, 0, 0, 0, 0, 0, 0, 6, 0, 47, 149, 1189, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 75, 63, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 31102, 31102, 0, 0, 0, 0, 6, 0, 0, 0, 0, 38, 0, 0, 0, 0, 0, 0, 0, 0, 7554, 0, 0, 0, 0, 0, 0, 0)

    ' Convert to a 1-based array
    oneBasedExpectedArray = ConvertToOneBasedArray(values)

    ' Output the values in the 1-based array
    'For i = 1 To UBound(oneBasedExpectedArray)
    '    Debug.Print "Index " & i & ": " & oneBasedExpectedArray(i)
    'Next i

' COMMENT OUT THE TEST HEADER OUTPUT
'    ' Access the array elements to write a string output of 15 expected results on one line
'    For i = LBound(oneBasedExpectedArray) To 15
'        outputString = outputString & " Test(" & i & ")" & oneBasedExpectedArray(i) & " "
'        ' Trim the trailing space
'        outputString = Trim(outputString)
'    Next i
'    Debug.Print outputString
'    If TestReportFlag And OneTest = 0 Then BufAppend outputString
'
'    ' Next 15 results
'    outputString = ""
'    For i = 16 To 30
'        outputString = outputString & " Test(" & i & ")" & oneBasedExpectedArray(i) & " "
'        ' Trim the trailing space
'        outputString = Trim(outputString)
'    Next i
'    Debug.Print outputString
'    If TestReportFlag And OneTest = 0 Then BufAppend outputString
'
'    ' Next 15 results
'    outputString = ""
'    For i = 31 To 45
'        outputString = outputString & " Test(" & i & ")" & oneBasedExpectedArray(i) & " "
'        ' Trim the trailing space
'        outputString = Trim(outputString)
'    Next i
'    Debug.Print outputString
'    If TestReportFlag And OneTest = 0 Then BufAppend outputString
'
'    ' Next 15 results
'    outputString = ""
'    For i = 46 To 60
'        outputString = outputString & " Test(" & i & ")" & oneBasedExpectedArray(i) & " "
'        ' Trim the trailing space
'        outputString = Trim(outputString)
'    Next i
'    Debug.Print outputString
'    If TestReportFlag And OneTest = 0 Then BufAppend outputString
'
'    ' Next results
'    outputString = ""
'    For i = 61 To UBound(oneBasedExpectedArray)
'        outputString = outputString & " Test(" & i & ")" & oneBasedExpectedArray(i) & " "
'        ' Trim the trailing space
'        outputString = Trim(outputString)
'    Next i
'    Debug.Print outputString
'    If TestReportFlag And OneTest = 0 Then BufAppend outputString

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.Expected1BasedArray | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "Expected1BasedArray"
    Resume PROC_EXIT
End Sub

'==================================================================
' Manually update with values of tests that are to be skipped
'==================================================================
Private Sub MakeSkipTestArray()
    On Error GoTo PROC_ERR

    ' 82, 83 (CountVerseMarker/CountChapterVerseMarker): confirmed correct
    ' standalone (RUN_THE_TESTS(82): 162.81s, PASS, 31102=31102) but caused
    ' runaway memory (2GB+, climbing) when run inside a full suite after
    ' tests 74-81 - see rvw/Code_review 2026-09-13.md item 7. Skipped here
    ' by the same convention as the old 42/51/72 entries below; remove
    ' temporarily to run 82/83 (standalone or full-suite) once root-caused.
    ' PHASE 1 MEASUREMENT (2026-10-17, review section 28 task 1): 82/83 are
    ' un-skipped on purpose so the per-test lap file (rpt\TestLaps.txt) shows
    ' where memory climbs. Restore Array(82, 83) if the run must be aborted.
    SkipTestArray = Array()   'was Array(82, 83); older: Array(42, 51, 72)

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.MakeSkipTestArray | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "MakeSkipTestArray"
    Resume PROC_EXIT
End Sub

Private Function IsSkipTest(ByVal n As Long) As Boolean
    On Error GoTo PROC_ERR

    Dim i As Long
    For i = LBound(SkipTestArray) To UBound(SkipTestArray)
        If SkipTestArray(i) = n Then
            IsSkipTest = True
            Exit Function
        End If
    Next i

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.IsSkipTest | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "IsSkipTest"
    Resume PROC_EXIT
End Function

'==================================================================
' LogTestLap - Phase 1 measurement for the Tests 82/83 memory failure
' (review section 28 task 1). One line per test appended to
' rpt\TestLaps.txt immediately (not buffered), so the data survives a
' Word crash or a hung run, which is the failure being investigated.
' Columns: clock time | test | seconds for the test | seconds since run
' start | MemSnapshot (Word ws/peak/private, free RAM, pages read).
' A gap in the clock times larger than the test seconds means the
' machine slept (K-1 should prevent that). Monitor only: any file or
' WMI error is swallowed so it can never fail a test.
'==================================================================
Private Sub LogTestLap(ByVal num As Long, ByVal testSeconds As Double)
    On Error Resume Next
    Dim sinceStart As Double
    Dim sLine As String
    Dim fileNum As Integer

    sinceStart = Timer - m_lapRunStart
    If sinceStart < 0 Then sinceStart = sinceStart + 86400
    sLine = Format$(Now, "hh:nn:ss") & " | Test " & Right$("  " & num, 2) _
        & " | " & Right$("        " & Format$(testSeconds, "0.0"), 8) & " s" _
        & " | run " & Right$("        " & Format$(sinceStart, "0.0"), 8) & " s" _
        & " | " & MemSnapshot() & " | " & StyleReadCanary() & " | " & WindowStateLabel() & " | " & PowerStateLabel()
    fileNum = FreeFile
    Open ActiveDocument.Path & "\rpt\TestLaps.txt" For Append As #fileNum
    Print #fileNum, sLine
    Close #fileNum
    If Err.Number <> 0 Then LapWriteFailed "LogTestLap (rpt\TestLaps.txt), Test " & num, Err.Number, Err.Description
End Sub

' Window state after a test, for the "style reads got slow" hunt: the view type
' (1 = Normal/draft, 3 = Print layout; the in-suite Test 82 ran in 1, standalone in 3)
' and the story the selection is in (1 = main text; 6-11 = header/footer stories, the
' state the 2026-10-17 screenshot showed: footer pane open at Section 141). The first
' test after which these change is the one that leaves Word in the slow state.
Private Function WindowStateLabel() As String
    On Error Resume Next
    WindowStateLabel = "view " & ActiveWindow.View.Type & ", Sel story " & Selection.StoryType
    If Err.Number <> 0 Then WindowStateLabel = "window state n/a"
End Function

' Starts a new TestLaps.txt for a full-suite run and records the session
' state (fresh or used Word): open documents, undo-stack depth is not
' readable, so the starting memory line is the "fresh vs primed" evidence.
Private Sub StartTestLaps()
    On Error Resume Next
    LapWriteReset   ' R1217-10 D: a new full run starts with 0 lap log problems
    Dim fileNum As Integer

    m_lapRunStart = Timer
    fileNum = FreeFile
    Open ActiveDocument.Path & "\rpt\TestLaps.txt" For Output As #fileNum
    Print #fileNum, "TestLaps " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & ActiveDocument.Name _
        & " | documents open: " & Documents.Count & " | SkipTestArray Items: " & (UBound(SkipTestArray) - LBound(SkipTestArray) + 1)
    Print #fileNum, "start: " & MemSnapshot() & " | " & StyleReadCanary() & " | " & WindowStateLabel() & " | " & PowerStateLabel()
    Close #fileNum
    If Err.Number <> 0 Then LapWriteFailed "StartTestLaps (rpt\TestLaps.txt)", Err.Number, Err.Description
End Sub

Private Function HexToUnicodeLabel(cp As Long) As String
    On Error GoTo PROC_ERR

    HexToUnicodeLabel = "U+" & Right$("0000" & Hex$(cp), 4)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.HexToUnicodeLabel | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "HexToUnicodeLabel"
    Resume PROC_EXIT
End Function

Private Function MakeUnicodeSeq(cp1 As Long, Optional cp2 As Long = 0, Optional cp3 As Long = 0) As String
    On Error GoTo PROC_ERR

    Dim s As String
    s = ChrW(cp1)
    UnicodeLabelU = HexToUnicodeLabel(cp1) & ","
    'Debug.Print "1: " & UnicodeLabelU
    If cp2 <> 0 Then
        s = s & ChrW(cp2)
        UnicodeLabelU = UnicodeLabelU & HexToUnicodeLabel(cp2) & ","
        'Debug.Print "2: " & UnicodeLabelU
    End If
    If cp3 <> 0 Then
        s = s & ChrW(cp3)
        UnicodeLabelU = UnicodeLabelU & HexToUnicodeLabel(cp3)
        'Debug.Print "3"; " & UnicodeLabelU"
    End If
    MakeUnicodeSeq = s

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.MakeUnicodeSeq | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "MakeUnicodeSeq"
    Resume PROC_EXIT
End Function

Private Function ProcessUnicode(s As String) As String
    ProcessUnicode = s   ' return the string exactly as received
End Function

Private Function ContractionArrayU(idx As Long) As String
    On Error GoTo PROC_ERR

    ' Replace `'` with unicode value in the string, Apostrophe, =ChrW$(AposCP), &H2019, RIGHT SINGLE QUOTATION MARK

    'Debug.Print ">ContractionArrayValues(idx) = " & ContractionArrayValues(idx)
    ContractionArrayU = Replace(ContractionArrayValues(idx), "'", Apostrophe, 1, 1)
    'Debug.Print ">ContractionArrayU) = " & ContractionArrayU

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.ContractionArrayU | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "ContractionArrayU"
    Resume PROC_EXIT
End Function

Private Sub CreateContractionArray()
    On Error GoTo PROC_ERR

    ContractionArrayValues = ConvertToOneBasedArray(Array( _
        "wouldn't", "isn't", "let's", "i'm", "hasn't", "didn't", "don't", "haven't", "weren't", "aren't", "can't", "shouldn't", "it's", _
        "spirit's" _
        ))
    ' Now: LBound(values) = 1, UBound(values) = 14, values(1) = "wouldn't", values(14) = "spirit's"

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CreateContractionArray | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CreateContractionArray"
    Resume PROC_EXIT
End Sub

'=====================================================================================
' BufAppend / FlushReportBuf - Batched TestReport writer
'
' BufAppend accumulates lines in m_ReportBuf during the test run.
' FlushReportBuf opens TestReportFileName once at the end and writes the full
' buffer in a single Append operation, replacing the per-line open/close pattern.
'=====================================================================================
Private Sub BufAppend(text As String)
    m_ReportBuf = m_ReportBuf & text & vbCrLf
End Sub

Private Sub FlushReportBuf()
    If m_ReportBuf = "" Then Exit Sub
    Dim fileNum As Long
    Dim folderPath As String
    Dim finalPath As String
    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    If InStr(TestReportFileName, "\") = 0 Then
        finalPath = folderPath & "\" & TestReportFileName
    Else
        finalPath = TestReportFileName  ' already a full path
    End If
    fileNum = FreeFile
    Open finalPath For Output As fileNum
    Print #fileNum, m_ReportBuf;
    Close fileNum
    m_ReportBuf = ""
End Sub

'=====================================================================================
' AppendToFile - Centralized diagnostic output writer for Word macro sessions
'
' Description:
'   Appends a line of text to a target file located in the 'rpt' subfolder of the
'   active document's directory. If only a filename is provided, it auto-prepends
'   the correct path. Ensures folder exists and handles full file paths if needed.
'
' Parameters:
'   filePath (String) - Either:
'       (a) Just a filename (e.g., "Log.txt"): saved in rpt folder
'       (b) Full path override: used as-is
'   text (String) - The line of text to be appended (no trailing newline needed)
'
' Behavior:
'   - Auto-creates 'rpt' folder if missing
'   - Supports relative or full-path input
'   - Opens file in append mode; adds a newline after each Print
'
' Safety:
'   - Preserves existing content
'   - Validates file path integrity
'   - Can be called repeatedly without conflict
'
' Author: Peter
' Version: 1.0
'=====================================================================================
Private Sub AppendToFile(filePath As String, text As String)
    Dim fileNum As Long
    Dim folderPath As String
    Dim finalPath As String

    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath

    If InStr(filePath, "\") = 0 Then
        finalPath = folderPath & "\" & filePath
    Else
        finalPath = filePath
    End If

    fileNum = FreeFile
    Open finalPath For Append As fileNum
    Print #fileNum, text
    Close fileNum
End Sub

'============================================================
' Routine: LogMessage
' Purpose: Returns a timestamped message string for logging.
' Inputs:
'   - msg: The message content to be timestamped.
' Returns:
'   - String formatted as "[YYYY-MM-DD HH:NN:SS] message"
' Notes:
'   - Used for diagnostics or trace logging.
'============================================================
Private Function LogMessage(msg As String) As String
    On Error GoTo PROC_ERR

    LogMessage = "[" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "] " & msg

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.LogMessage | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "LogMessage"
    Resume PROC_EXIT
End Function

'============================================================
' Routine: GenerateSessionID
' Purpose: Creates a unique session identifier based on current time.
' Returns:
'   - String formatted as "YYYYMMDD-HHNNSS"
' Notes:
'   - Used to tag test sessions for time-based traceability.
'============================================================
Private Function GenerateSessionID() As String
    On Error GoTo PROC_ERR

    ' Format: YYYYMMDD-HHMMSS
    GenerateSessionID = Format(Now, "yyyymmdd-hhnnss")

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.GenerateSessionID | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "GenerateSessionID"
    Resume PROC_EXIT
End Function

'============================================================
' Routine: RunTotalTimeTestSession
' Purpose: Runs a timing test and logs outcome with session ID.
' Inputs:
'   - testOutcome: String summary of timing Result.
' Actions:
'   - Generates a unique SessionID.
'   - Ensures a \rpt folder exists in document path.
'   - Creates or appends to TotalTimeReport.txt.
'   - Logs header if new file.
'   - Appends session outcome to file using AppendToFile.
'   - Outputs session ID to immediate window.
' Notes:
'   - External dependency: AppendToFile routine must exist.
'============================================================
Private Sub RunTotalTimeTestSession(testOutcome As String)
    On Error GoTo PROC_ERR

    Dim sessionID As String
    sessionID = GenerateSessionID()

    Dim folderPath As String
    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath

    Dim reportName As String
    reportName = "TotalTimeReport.txt"
    
    Dim FileExists As Boolean
    FileExists = (Dir(folderPath & "\" & reportName) <> "")
    'Debug.Print "FileExists = " & FileExists, "reportName = " & reportName
    
    Dim fileNum As Long
    fileNum = FreeFile
    
    Open folderPath & "\" & reportName For Append As #fileNum
    If Not FileExists Then
        Print #fileNum, "SessionID, TotalTime"
    End If
    Close #fileNum

    Call AppendToFile("TotalTimeReport.txt", sessionID & ", " & testOutcome)

    'MsgBox "Test complete. Session ID: " & sessionID, vbInformation
    Debug.Print "RunTotalTimeTestSession complete. Session ID: " & sessionID

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.RunTotalTimeTestSession | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "RunTotalTimeTestSession"
    Resume PROC_EXIT
End Sub

Private Sub DebugAndReportHeader()
    On Error GoTo PROC_ERR

    Debug.Print "1234567890123412345678901234123456789012341234567890123412345678901234"
    '            123456789    1234567    12345678    123456    12345678    12345678     Note: Comma separation of debug is 14 characters
    Debug.Print "Pass/Fail", "Copy ()", "Test Num", "Result", "Expected", "Function"

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.DebugAndReportHeader | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "DebugAndReportHeader"
    Resume PROC_EXIT
End Sub

' RT-165 (owner 2026-12-05): the document the tests ran on - full path, size and last saved time - so a report always says which
' file it proves (the run of 2026-12-05 23:01 tested a copy of the docm, and nothing in the report said so).
Private Function TestedDocumentLine() As String
    Dim testedPath As String
    On Error GoTo PROC_ERR
    testedPath = ActiveDocument.FullName
    If ActiveDocument.Path = "" Then
        TestedDocumentLine = "Tested document: " & testedPath & " | not saved"
    Else
        TestedDocumentLine = "Tested document: " & testedPath & " | " & FileLen(testedPath) & " bytes | saved " _
            & Format$(FileDateTime(testedPath), "yyyy-mm-dd hh:nn:ss")
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.TestedDocumentLine | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    TestedDocumentLine = "Tested document: " & testedPath & " | size and time unknown (Err " & Err.Number & ")"
    Resume PROC_EXIT
End Function

' RT-165 (owner 2026-12-05): the count of the results after a full run, "Passed X of Y tests, Failed Z", with ", Skipped S" when
' a test was skipped and ", Not run N" when fewer tests ran than MaxTests. Counted from GetPassFailArray ("PASS    ", "FAIL!!!!",
' "SKIP!!!!"); a test that was not run keeps its initial value and is counted as not run.
Private Function ResultSummaryLine() As String
    Dim summaryIndex As Long
    Dim summaryPassed As Long
    Dim summaryFailed As Long
    Dim summarySkipped As Long
    Dim summaryRun As Long
    On Error GoTo PROC_ERR
    For summaryIndex = 1 To MaxTests
        Select Case GetPassFailArray(summaryIndex)
            Case "PASS    ": summaryPassed = summaryPassed + 1
            Case "FAIL!!!!": summaryFailed = summaryFailed + 1
            Case "SKIP!!!!": summarySkipped = summarySkipped + 1
        End Select
    Next summaryIndex
    summaryRun = summaryPassed + summaryFailed + summarySkipped
    ResultSummaryLine = "Passed " & summaryPassed & " of " & summaryRun & " tests, Failed " & summaryFailed
    If summarySkipped > 0 Then ResultSummaryLine = ResultSummaryLine & ", Skipped " & summarySkipped
    If summaryRun < MaxTests Then ResultSummaryLine = ResultSummaryLine & ", Not run " & (MaxTests - summaryRun)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.ResultSummaryLine | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    ResultSummaryLine = "Result summary could not be counted (Err " & Err.Number & ")"
    Resume PROC_EXIT
End Function

' Owner bug 2026-12-27: called in every PROC_ERR instead of setting m_lastFuncError alone, so the error is kept for the report (the
' Immediate window loses it past about 200 lines). No On Error here: Err still holds the error of the caller.
Private Sub NoteFunctionError(ByVal procName As String)
    m_lastFuncError = True
    m_lastErrorText = procName & ": Err " & Err.Number & " " & Err.Description
End Sub

' A snippet for a report file opened as ANSI (CreateTextFile(..., False)): a character the ANSI code page cannot hold is written as
' U+XXXX. Without it TextStream.WriteLine stops with Err 5 (Test 93 on the timeline tables' arrow U+2192, owner's run 2026-12-27).
Private Function AnsiSafe(ByVal sText As String) As String
    Dim charIndex As Long
    Dim oneChar As String
    For charIndex = 1 To Len(sText)
        oneChar = Mid$(sText, charIndex, 1)
        If Chr$(Asc(oneChar)) <> oneChar Then oneChar = "U+" & Right$("000" & Hex$(AscW(oneChar) And &HFFFF&), 4)
        AnsiSafe = AnsiSafe & oneChar
    Next charIndex
End Function

' One line per failed test, after the summary line, so the end of the run says which test to rerun and why; "" when none failed
' (a clean report keeps its format: the release gate reads it).
Private Function FailedTestsLines() As String
    Dim failedIndex As Long
    Dim failedLine As String
    For failedIndex = 1 To MaxTests
        If GetPassFailArray(failedIndex) = "FAIL!!!!" Then
            failedLine = "FAILED Test " & failedIndex & ": result " & ResultArray(failedIndex) & ", expected " & _
                oneBasedExpectedArray(failedIndex)
            If Len(m_ErrorArray(failedIndex)) > 0 Then failedLine = failedLine & ", function error " & m_ErrorArray(failedIndex)
            failedLine = failedLine & " - rerun: RUN_THE_TESTS(" & failedIndex & ")"
            If Len(FailedTestsLines) > 0 Then FailedTestsLines = FailedTestsLines & vbCrLf
            FailedTestsLines = FailedTestsLines & failedLine
        End If
    Next failedIndex
End Function

Private Function RunBibleClassTests(Optional ByVal varDebug As Variant) As Boolean
    Dim startTime As Double
    Dim endTime As Double
    Dim runTime As Double
    
    ' Record the start time
    startTime = Timer

    'MsgBox "RunBibleClassTests"
    On Error GoTo PROC_ERR

    Dim objComponent As Object
    Set objComponent = ThisDocument.VBProject.VBComponents

    Debug.Print "RunBibleClassTests"
    If IsMissing(varDebug) Then
        Debug.Print , "varDebug IS missing so blnDebug of RunBibleClassTests is set to False"
        Debug.Print , "DEBUGGING IS OFF"
    ElseIf varDebug = "varDebug" Then
        Debug.Print , "varDebug = " & """varDebug""" & " and IS NOT missing so blnDebug is set to True"
        Debug.Print , "NOW DEBUGGING..."
    ElseIf VarType(varDebug) = vbInteger And OneTest <> 0 Then
        Debug.Print ">>Running Test " '& OneTest, "varDebug = " & varDebug
    Else
    End If
    
    Dim response As VbMsgBoxResult
    
    ' Display the message box with "Yes" and "No" buttons
    response = MsgBox("Run Bible Class Tests", vbYesNo + vbQuestion, "RunBibleClassTests")
    Select Case response
        Case vbYes
            'MsgBox "You chose Yes.", vbInformation, "Response"
            Debug.Print ">>>RunBibleClassTests = YES"
                        
            ' Set up arrays for actual and expected results
            Call InitializeGlobalResultArrayToMinusOne
            Call MakeSkipTestArray
            Call Expected1BasedArray
            ' Set up array of contractions
            Call CreateContractionArray
            
            If OneTest <> 0 Then
                DebugAndReportHeader
                m_lapRunStart = Timer   ' single test: lap appended to rpt\TestLaps.txt, file not restarted
                Call RunTest(OneTest)
                Exit Function
            End If
            
            DebugAndReportHeader
            Call StartTestLaps
            If TestReportFlag And OneTest = 0 Then BufAppend "1234567890123412345678901234123456789012341234567890123412345678901234"
            If TestReportFlag And OneTest = 0 Then BufAppend "Pass/Fail" & Space(5) & "Copy ()" & Space(7) & "Test Num" & Space(6) & "Result" & Space(8) & "Expected" & Space(6) & "Function"
            Debug.Print TestedDocumentLine
            If TestReportFlag And OneTest = 0 Then BufAppend TestedDocumentLine
            
            RunTest (1)
            RunTest (2)
            RunTest (3)
            RunTest (4)
            RunTest (5)
            RunTest (6)
            RunTest (7)
            RunTest (8)
            RunTest (9)
            RunTest (10)
            RunTest (11)
            RunTest (12)
            RunTest (13)
            RunTest (14)
            RunTest (15)
            RunTest (16)
            RunTest (17)
            RunTest (18)
            RunTest (19)
            RunTest (20)
            RunTest (21)
            RunTest (22)
            RunTest (23)
            RunTest (24)
            RunTest (25)
            RunTest (26)
            RunTest (27)
            RunTest (28)
            RunTest (29)
            RunTest (30)
            RunTest (31)
            RunTest (32)
            RunTest (33)
            RunTest (34)
            RunTest (35)
            RunTest (36)
            RunTest (37)
            RunTest (38)
            RunTest (39)
            RunTest (40)
            RunTest (41)
            If IsSkipTest(42) Then
                Call RunTest(42, "SKIP")
            Else
                RunTest (42)
            End If
            RunTest (43)
            RunTest (44)
            RunTest (45)
            RunTest (46)
            RunTest (47)
            RunTest (48)
            RunTest (49)
            RunTest (50)
            If IsSkipTest(51) Then
                Call RunTest(51, "SKIP")
            Else
                RunTest (51)
            End If
            RunTest (52)
            RunTest (53)
            RunTest (54)
            RunTest (55)
            RunTest (56)
            RunTest (57)
            RunTest (58)
            RunTest (59)
            RunTest (60)
            RunTest (61)
            RunTest (62)
            RunTest (63)
            RunTest (64)
            RunTest (65)
            RunTest (66)
            RunTest (67)
            RunTest (68)
            RunTest (69)
            RunTest (70)
            RunTest (71)
            RunTest (72)
            RunTest (73)
            ' Tests 74-86 run together in a full suite for the first time as
            ' of this fix (they were previously unreachable - see the
            ' 2026-09-13 review). DoEvents between them lets Word's message
            ' pump and COM cleanup keep up across this newly-activated,
            ' COM-heavy tail instead of letting pressure build unchecked.
            RunTest (74)
            DoEvents
            RunTest (75)
            DoEvents
            RunTest (76)
            DoEvents
            RunTest (77)
            DoEvents
            RunTest (78)
            DoEvents
            RunTest (79)
            DoEvents
            RunTest (80)
            DoEvents
            RunTest (81)
            DoEvents
            RunTest (82)
            DoEvents
            RunTest (83)
            DoEvents
            RunTest (84)
            DoEvents
            RunTest (85)
            DoEvents
            RunTest (86)
            DoEvents
            RunTest (87)
            DoEvents
            RunTest (88)
            RunTest (89)
            RunTest (90)
            RunTest (91)
            RunTest (92)
            RunTest (93)
            RunTest (94)
            DoEvents
            RunTest (95)
            DoEvents
            RunTest (96)
            DoEvents
            RunTest (97)
            DoEvents
            RunTest (98)
            DoEvents
            RunTest (99)
            DoEvents
            RunTest (100)
            DoEvents
            RunTest (101)
            DoEvents
            RunTest (102)
            DoEvents
            RunTest (103)
            DoEvents
            RunTest (104)
            DoEvents
            RunTest (105)
            DoEvents
            RunTest (106)
            DoEvents
            RunTest (107)
            DoEvents
            RunTest (108)
            DoEvents
            RunTest (109)
        Case vbNo
            'MsgBox "You chose No.", vbInformation, "Response"
            Debug.Print ">>>RunBibleClassTests = NO"
            Exit Function
    End Select

    ' Record the end time
    endTime = Timer
    
    ' Calculate the runtime
    runTime = endTime - startTime
    
    ' Output the runtime in seconds and hundredths of a second
    'MsgBox "Runtime: " & Format(runTime, "0.00") & " seconds"
    Dim TheTotalRuntime As String
    TheTotalRuntime = Format(runTime, "0.00")
    Debug.Print "The Total Runtime: " & TheTotalRuntime & " seconds"
    If TestReportFlag And OneTest = 0 Then Call RunTotalTimeTestSession(TheTotalRuntime)
    
    If TestReportFlag And OneTest = 0 Then BufAppend "The Total Runtime: " & TheTotalRuntime & " seconds"
    Debug.Print ResultSummaryLine
    If TestReportFlag And OneTest = 0 Then BufAppend ResultSummaryLine
    If Len(FailedTestsLines) > 0 Then Debug.Print FailedTestsLines
    If Len(FailedTestsLines) > 0 And TestReportFlag And OneTest = 0 Then BufAppend FailedTestsLines
    Debug.Print LapWriteSummaryLine
    If TestReportFlag And OneTest = 0 Then BufAppend LapWriteSummaryLine
    Debug.Print TestedDocumentLine
    If TestReportFlag And OneTest = 0 Then BufAppend TestedDocumentLine
    
    Debug.Print LogMessage("Completed")
    If TestReportFlag And OneTest = 0 Then BufAppend LogMessage("Completed")

    Debug.Print "BibleClass VERSION: " & BibleClassVERSION
    If TestReportFlag And OneTest = 0 Then BufAppend "BibleClass VERSION: " & BibleClassVERSION
    
    Debug.Print "BibleClass VERSION_DATE: " & BibleClassVERSION_DATE
    If TestReportFlag And OneTest = 0 Then BufAppend "BibleClass VERSION_DATE: " & BibleClassVERSION_DATE

    Debug.Print LogWordBuildInfo
    If TestReportFlag And OneTest = 0 Then BufAppend LogWordBuildInfo
    If TestReportFlag And OneTest = 0 Then FlushReportBuf

    ' Full-suite-only reminder (2026-09-16, still valid after adding Test 87
    ' the same day) - AuditVerseMarkerStructure (basVerseStructureAudit.bas)
    ' is NOT one of the 87 tests just run: it does a canonical per-chapter
    ' B/C/V check RUN_THE_TESTS cannot. Tests 82/83 only sum whole-document
    ' totals, and the new Test 87 (CountMarkerStyleOutsideVerseText) only
    ' catches a marker-styled run parented under the wrong paragraph style -
    ' neither is a substitute for AuditVerseMarkerStructure's per-chapter
    ' canonical cross-reference (see
    ' rvw/Bug_docm_verse_export_skip_duplicate_2026-09-16.md). Release
    ' process: adaept5tudio/docs/aeBibleClass-word-addin-conversion-plan.md
    ' section 10.5/6a. This block only runs once, after RunTest(87), for a
    ' full-suite call - not per individual test.
    Debug.Print "Note: AuditVerseMarkerStructure is Test 94 (automated 2026-10-16); Tests 82/83 run in the full suite (un-skipped 2026-10-17), so a complete RUN_THE_TESTS covers them."

    RunBibleClassTests = True

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.RunBibleClassTests | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "RunBibleClassTests"
    Resume PROC_EXIT
End Function

Private Function LogWordBuildInfo() As String
    On Error GoTo PROC_ERR

    Dim info As String
    info = "== Word Build Info ==" & vbCrLf
    info = info & "Application Name: " & Application.Name & vbCrLf
    info = info & "Platform Version: " & Application.Version & vbCrLf
    info = info & "Platform Build: " & Application.Build & vbCrLf
    info = info & "Full Version String: " & Application.Name & " " & Application.Version & " (" & Application.Build & ")" & vbCrLf
    info = info & "Marketing Version: 2506 (Build 18925.20158)" & vbCrLf
    info = info & "Source: Microsoft 365 Current Channel, July 2025 update"
    'Debug.Print info
    'MsgBox info, vbInformation, "Word Version Details"
    LogWordBuildInfo = info

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.LogWordBuildInfo | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "LogWordBuildInfo"
    Resume PROC_EXIT
End Function

Private Function U(codepoint As Long) As String
    On Error GoTo PROC_ERR

    U = ChrW(codepoint)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.U | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "U"
    Resume PROC_EXIT
End Function

'====================================================================
' Function: GetTestDescription
'
' Purpose:
'   Returns a one-line plain-English description for each test slot,
'   emitted as a subordinate line under the PASS/FAIL header in
'   RUN_THE_TESTS output and rpt/TestReport.txt. SSOT for slot
'   descriptions; consumed by RunTest and OutputTestReport.
'
' Contract:
'   Returns "" for any slot that has not yet been authored. Callers
'   suppress emission when the return is empty, so an unfilled slot
'   degrades silently to the current (description-less) output.
'
' Authoring:
'   Break out individual Case branches as each slot is described.
'   Keep each description to a single short sentence; the report line
'   wraps but is not widened.
'====================================================================
Public Function GetTestDescription(num As Long) As String
    Select Case num
    Case 1
        GetTestDescription = "Rule: Multiple spaces are not allowed in text - CountDoubleSpaces should return 0"
    Case 2
        GetTestDescription = "Rule: Multiple spaces are not allowed in shapes - CountDoubleSpacesInShapes should return 0"
    Case 3
        GetTestDescription = "Rule: Spaces are not allowed before the paragraph mark - CountSpaceFollowedByCarriageReturn should return 0"
    Case 4
        GetTestDescription = "Rule: Multiple tabs are not allowed in the document - CountDoubleTabs should return 0"
    Case 5
        GetTestDescription = "Rule: No approved styles in the Styles ribbon gallery - CountApprovedStylesInGallery should return 0"
    Case 6
        GetTestDescription = "Detects runs of length >= 2 with three exceptions - CountConsecutiveEmptyParagraphsNotPrecedingBreak should return 0"
    Case 7
        GetTestDescription = "Rule: No space-before-digit inside Chapter Verse marker style (catches '1: 1' typos where the verse number is preceded by an extra space) - CountStyleWithSpaceAndNumber should return 0"
    Case 8
        GetTestDescription = "Rule: No digit-followed-by-space inside Verse marker style (catches verse numbers with a trailing space before the verse text) - CountStyleWithNumberAndSpace should return 0"
    Case 9
        GetTestDescription = "Detects '. (' sequences - a legacy footnote artifact; the expected Count holds tolerated remaining occurrences - CountPeriodSpaceLeftParenthesis should match the expected baseline"
    Case 10
        GetTestDescription = "Rule: Non-breaking spaces (^s) in the document - baseline 1 (intentional usage); growth indicates accidental insertion - CountNonBreakingSpaces should match the expected baseline"
    Case 11
        GetTestDescription = "Rule: No digit-dash-digit patterns in body text (verse ranges like '12-34' should use en-dash or be spelled differently) - CountFindNumberDashNumber should return 0"
    Case 12
        GetTestDescription = "Rule: No digit-dash-digit patterns in footnote text (same rule as Test 11, applied to footnotes) - CountNumberDashNumberInFootnotes should return 0"
    Case 13
        GetTestDescription = "Rule: Empty paragraphs must not carry a theme color (catches paragraph marks formatted with an inherited theme color from prior content) - CountEmptyParasWithNoThemeColor should return 0"
    Case 14
        GetTestDescription = "Rule: No pilcrows colored white (an old hiding-trick anti-pattern that masks empty paragraphs) - CountWhiteParagraphMarks should return 0"
    Case 15
        GetTestDescription = "Rule: No section has 'Different First Page' set in PageSetup, except Section 1 - Section 1 intentionally keeps it set as part of the Ctrl-A paste-into-new-Doc recovery mechanism (confirmed by operator 2026-09-14) - CountSectionsWithDifferentFirstPage should return 1"
    Case 16
        GetTestDescription = "Count of paragraphs in the document - CountTotalParagraphs should return >33000 adjust expected to final release value"
    Case 17
        GetTestDescription = "Rule: There should be no active hyperlinks as the current main target is print - CountActiveHyperlinks should return 0"
    Case 18
        GetTestDescription = "Rule: Heading 1 is only used for each book of the Bible - CountHeading1 should return 66"
    Case 19
        GetTestDescription = "Rule: No empty paragraphs after Heading 2, it is only used for each Book Chapter - CountEmptyParasAfterH2 should return 0"
    Case 20
        GetTestDescription = "Rule: No footnote reference is immediately followed by a digit (catches malformed numbering or paste errors where verse numbers run into footnote markers) - CountFootnotesFollowedByDigit should return 0"
    Case 21
        GetTestDescription = "Rule: Every footnote reference is followed by a space character (allowed exceptions: end-of-paragraph, and 3 deliberate em dash cases where no space is wanted before the dash - baseline 3, confirmed in the docm XML 2026-10-17) - CountNotSpacesAfterFootnoteReferences should return 3"
    Case 22
        GetTestDescription = "Rule: Whitespace-padded empty paras (spaces around the pilcrow) - CountWhitespacePaddedEmptyParagraphs should match the expected baseline"
    Case 23
        GetTestDescription = "Rule: No Heading 2 paragraph is preceded by an empty paragraph (H2 supplies its own SpaceBefore; preceding empties are accidental scaffolding) - CountDeleteEmptyParagraphsBeforeHeading2 should return 0"
    Case 24
        GetTestDescription = "Total Count of footnote references; drift from the expected baseline indicates added/removed footnotes that need review - CountFootnoteReferences should match the expected baseline"
    Case 25
        GetTestDescription = "Rule: Footnote reference marks share exactly one color across the document (catches accidental color drift on individual refs) - CountFootnoteReferenceColors should return 1"
    Case 26
        GetTestDescription = "Rule: No primary header in any section is empty (every section must carry its expected header content) - CheckAllHeaders(Empty) should return 0"
    Case 27
        GetTestDescription = "Count of populated primary headers - matches the expected populated-section Count; drift indicates added/removed sections - CheckAllHeaders(NotEmpty) should match the expected baseline"
    Case 28
        GetTestDescription = "Rule: All headers with no text should have a tab - CountTabFollowedByParagraphMarkInHeaders should match the expected baseline"
    Case 29
        GetTestDescription = "Count of header paragraphs that lack a tab character - tolerated section/title-only headers without the tab-positioned page number - CountParagraphsWithoutTabInHeaders should match the expected baseline"
    Case 30
        GetTestDescription = "Count of primary-header paragraphs whose style is NOT TheHeaders - tolerated exceptions; the source comment claiming expected 0 is stale - CountHeaderStyleUsage should match the expected baseline"
    Case 31
        GetTestDescription = "Rule: Every primary header has exactly one paragraph mark (function early-exits via MsgBox on any section with more than 1) - CountParagraphMarksPerHeaderSection should return 1"
    Case 32
        GetTestDescription = "Total manual linefeeds (^l) in body text - paired with Test 33 to verify all are space-preceded - CountLinefeed should match the expected baseline"
    Case 33
        GetTestDescription = "Subset of body linefeeds preceded by a space - must equal Test 32 to confirm every linefeed has the required leading space - CountLinefeed(space) should match the expected baseline"
    Case 34
        GetTestDescription = "Total manual line breaks (Chr(11)) inside footnote text - paired with Test 35 to verify all are space-preceded - CountManualLineBreaksAndWithSpace should match the expected baseline"
    Case 35
        GetTestDescription = "Subset of footnote line breaks preceded by a space - must equal Test 34 to confirm every footnote break has the required leading space - CountManualLineBreaksAndWithSpace(space) should match the expected baseline"
    Case 36
        GetTestDescription = "Rule: No footer paragraph uses the built-in Footer style (footers must use the custom TheFooters style) - CountFooterParagraphsWithFooterStyle should return 0"
    Case 37
        GetTestDescription = "Count of body paragraphs containing only tab+CR - intentional tab-only paragraphs in body, plus the unavoidable final-Doc trailing tab - CountDocTabOnlyParagraphs should match the expected baseline"
    Case 38
        GetTestDescription = "Count of empty paragraphs (Range.Text = Chr(13) only); in practice almost all are structural carriers for Section/Page breaks (SBNP/SBC/PBB) classified in rpt\EmptyParagraphs.txt - CountEmptyParagraphs should match the expected baseline. Paired with Test 80 for the truly-bare subset."
    Case 39
        GetTestDescription = "Rule: No paragraph mark carries Arial Black 8pt + black/automatic font (paragraph marks must not inherit body-text formatting from surrounding runs) - CountParagraphMarks_ArialBlack should return 0"
    Case 40
        GetTestDescription = "Rule: No paragraph mark carries Arial Black 8pt + DarkRed font (catches a specific stray-formatting pattern that escaped the EmphasisRed character style) - CountParagraphMarks_ArialBlackDarkRed should return 0"
    Case 41
        GetTestDescription = "Rule: Any run styled Words of Jesus with Arial Black 8pt DarkRed must also use the EmphasisRed character style (catches red-formatted text that bypassed the SSOT character style) - Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed should return 0"
    Case 42
        GetTestDescription = "Rule: No word in any Footnote Text paragraph is bold (footnotes use plain formatting; bold belongs in body text only) - CountBoldFootnotesWordLevel should return 0"
    Case 43
        GetTestDescription = "Rule: No paragraph mark carries DarkRed color (broader version of Test 40 - catches DarkRed pilcrows at any font/size) - CountParagraphMarksWithDarkRedFormatting should return 0"
    Case 44
        GetTestDescription = "Rule: No custom or linked style uses a hand-typed off-palette font color (must be wdColorAutomatic or a defined-palette color; theme-color use is also flagged) - AuditNonPaletteStyleColors should return 0"
    Case 45
        GetTestDescription = "Rule: Every visible style is either in the approved-styles SSOT or properly hidden (Priority=99 + QuickStyle=False + UnhideWhenUsed=False) - CountUnapprovedVisibleStyles should return 0"
    Case 46
        GetTestDescription = "Rule: Every run styled BookHyperlink has the exact expected font (Carlito 9pt + DarkBlue + single underline); the one-form hyperlink rule integrity check - AuditBookHyperlinkStyling should return 0"
    Case 47
        GetTestDescription = "Count of footer paragraphs containing only a tab character - intentional tab-only spacers for footer alignment - CountTabOnlyParagraphs(Footer) should match the expected baseline"
    Case 48
        GetTestDescription = "Rule: No style uses the Liberation Sans Narrow font (the font was retired from the project; any style still referencing it is a regression) - AuditLiberationSansNarrowStyleDetails should return 0"
    Case 49
        GetTestDescription = "Writes rpt/Style Usage Distribution.txt and returns the Count of distinct paragraph styles used; drift signals a new style appeared or one fell out of use - CountAuditStyles_ToFile should match the expected baseline"
    Case 50
        GetTestDescription = "Writes rpt/HeaderFooterAudit.txt and returns totalSections on success (-1 on header/footer style drift); the expected baseline matches the document's section Count - SummarizeHeaderFooterAuditToFile should match the expected baseline"
    Case 51
        GetTestDescription = "Count of paragraphs styled Heading 2 - CountHeading2 should match the expected baseline"
    Case 52
        GetTestDescription = "Rule: No instances of the contraction 'wouldn't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 53
        GetTestDescription = "Rule: No instances of the contraction 'isn't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 54
        GetTestDescription = "Rule: No instances of the contraction 'let's' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 55
        GetTestDescription = "Rule: No instances of the contraction 'i'm' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 56
        GetTestDescription = "Rule: No instances of the contraction 'hasn't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 57
        GetTestDescription = "Rule: No instances of the contraction 'didn't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 58
        GetTestDescription = "Rule: No instances of the contraction 'don't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 59
        GetTestDescription = "Rule: No instances of the contraction 'haven't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 60
        GetTestDescription = "Rule: No instances of the contraction 'weren't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 61
        GetTestDescription = "Rule: No instances of the contraction 'aren't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 62
        GetTestDescription = "Rule: No instances of the contraction 'can't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 63
        GetTestDescription = "Rule: No instances of the contraction 'shouldn't' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 64
        GetTestDescription = "Rule: No instances of the contraction 'it's' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 65
        GetTestDescription = "Rule: No instances of the contraction 'spirit's' (U+2019 apostrophe) - Bible text uses uncontracted forms - CountContraction should return 0"
    Case 66
        GetTestDescription = "Rule: No regular space immediately before a closing single quote U+2019 (space + curly apostrophe) - the expected baseline holds one known tolerated occurrence; growth indicates typographic regression - CountContraction should match the expected baseline"
    Case 67
        GetTestDescription = "Rule: No regular space immediately before a closing double quote U+201D (causes a visible gap between text and the quote glyph) - CountContraction should return 0"
    Case 68
        GetTestDescription = "Rule: No narrow no-break space U+202F immediately before a closing single quote U+2019 (this NNBSP+quote sequence is a known paste artifact) - CountContraction should return 0"
    Case 69
        GetTestDescription = "Rule: No narrow no-break space U+202F immediately before a closing double quote U+201D (mirror of Test 68 for double quotes) - CountContraction should return 0"
    Case 70
        GetTestDescription = "Rule: No open-double + open-single + open-double quote triplet U+201C U+2018 U+201C (flags collisions of nested opening quotes that need proper spacing or glyph substitution) - CountContraction should return 0"
    Case 71
        GetTestDescription = "Rule: No close-double + close-single + close-double quote triplet U+201D U+2019 U+201D (mirror of Test 70 for the closing side of nested quotes) - CountContraction should return 0"
    Case 72
        GetTestDescription = "Rule: No 'VerseText' paragraph is left- or right-aligned - all VerseText must be justified; OneVersePerPara branch only - CountStyleParagraphsNotAligned(""VerseText"", wdAlignParagraphJustify) should return 0"
    Case 73
        GetTestDescription = "Rule: No invisible Unicode characters in any story range - zero-width space U+200B, zero-width non-joiner U+200C, zero-width joiner U+200D, BOM U+FEFF, word joiner U+2060 (common paste artifacts), and since 2026-11-29 the direction marks U+200E, U+200F, U+202A to U+202E, U+2066 to U+2069, U+061C (needed only in a right-to-left edition; language profile groups invisibleCharacters and directionMarks) - CountInvisibleCharacters should return 0"
    Case 74
        GetTestDescription = "Integrity: No visually-empty paragraphs carrying inline shapes, fields, or bookmarks - CountEmptyParagraphsWithInlineContent should return 0"
    Case 75
        GetTestDescription = "Rule: No approved paragraph style has a non-empty BaseStyle or is linked from a ListTemplate level - guards against the Word List Paragraph numbering-engine hang (EDSG/10-list-paragraph-bug.md) - CountApprovedStylesWithListParagraphRisk should return 0"
    Case 76
        GetTestDescription = "Rule: No approved paragraph style has AutomaticallyUpdate=True (prevents silent style-definition drift when a user modifies a paragraph using the style) - CountApprovedStylesWithAutoUpdateOn should return 0"
    Case 77
        GetTestDescription = "Rule: No approved style has UnhideWhenUsed=True (closes the symmetric gap to Test 45; prevents silent re-surface of an approved style in the gallery when a run touches it, including via paste) - CountApprovedStylesWithUnhideWhenUsedOn should return 0"
    Case 78
        GetTestDescription = "Rule: Every approved style has Priority equal to its 1-based position in GetApprovedStyles() (catches gallery-drag, CopyStylesFromTemplate, or paste-from-elsewhere reordering between PromoteApprovedStyles runs) - CountApprovedStylesWithWrongPriority should return 0"
    Case 79
        GetTestDescription = "Rule: No digit-prefixed ordinal suffix (st/nd/rd/th) appears as superscript in body text (e.g. 1st, 2nd, 3rd, 4th) - CountNumericOrdinals should return 0"
    Case 80
        GetTestDescription = "Rule: No truly-bare empty paragraphs (pilcrow only, not hosting a Section/Page/Column break - subset of Test 38 filtered to kind=Bare) - CountBareEmptyParagraphs should return 0"
    Case 81
        GetTestDescription = "Presence audit: every approved character style (per GetApprovedStylesByType) is present in the document; writes rpt/Character Style Usage.txt - CountAuditCharacterStyles_ToFile should return 0 (no approved character styles missing)"
    Case 82
        GetTestDescription = "Count of 'Verse marker' character-styled runs found inside VerseText paragraphs; by design every VerseText paragraph carries one - CountVerseMarker should match the VerseText paragraph baseline (31,102)"
    Case 83
        GetTestDescription = "Count of 'Chapter Verse marker' character-styled runs found inside VerseText paragraphs; by design every VerseText paragraph carries one - CountChapterVerseMarker should match the VerseText paragraph baseline (31,102)"
    Case 84
        GetTestDescription = "Rule: header paragraphs use 'TheHeaders' and footer paragraphs use 'TheFooters'; no built-in Header/Footer style remains on any header/footer story incl. orphaned first-page/even-page (writes rpt\HeaderFooterStyleAudit.txt) - CountHeaderFooterStyleViolations should return 0"
    Case 85
        GetTestDescription = "Rule: every 'PsalmSuperscription' paragraph is left-aligned by design (e.g. 'A Psalm by David...') - CountStyleParagraphsNotAligned(""PsalmSuperscription"", wdAlignParagraphLeft) should return 0"
    Case 86
        GetTestDescription = "Rule: every 'Psalms BOOK' paragraph is left-aligned by design - CountStyleParagraphsNotAligned(""Psalms BOOK"", wdAlignParagraphLeft) should return 0"
    Case 87
        GetTestDescription = "Rule: no 'Chapter Verse marker'/'Verse marker' character-styled run appears inside a paragraph NOT styled 'VerseText' (a marker-carrying paragraph left mis-styled is counted by AuditVerseMarkerStructure but invisible to ExportDocmVersesToRWBFormat - see rvw/Bug_docm_verse_export_skip_duplicate_2026-09-16.md) - CountMarkerStyleOutsideVerseText should return 0"
    Case 88
        GetTestDescription = "Diagnostic: dumps Long/Hex/RGB for every built-in WdColor* constant used in this codebase (wdColorAutomatic/Black/Red/DarkRed/Blue/DarkBlue) plus a live check of what Font.Color reads back as after being set to wdColorAutomatic - unlocks the aeBibleAddin JS port's Cases 39/40/41/43 (see rvw/Plan_vba_color_constants_for_js_port_2026-09-19.md) - AuditColorConstants should return 6"
    Case 89
        GetTestDescription = "Rule: no run anywhere carries the built-in 'Hyperlink' character style - every visible-as-link run must already be BookHyperlink (see EDSG/01-styles.md 'Companion rule'). Closes a gap left when LockBookHyperlinks' step 1 (migrate built-in Hyperlink to BookHyperlink) became fullSweep-only 2026-09-21 for save-time performance - CountBuiltInHyperlinkStyleRuns should return 0"
    Case 90
        GetTestDescription = "Rule: no space immediately before closing punctuation (, . : ; ! ? or closing paren) anywhere in the document - formatting-consistency check, caught first as a recurring typo pattern during R15 WEBU review (Isaiah 36:1, 39:3) - CountSpaceBeforePunctuation should return 0"
    Case 91
        GetTestDescription = "Rule: every VerseText paragraph's parsed verse number matches an expected-next-verse counter that starts at 1 per chapter and increments after every verse (content-aware CVM/VM check, catching a stray/missing digit that Tests 82/83/87's presence-only checks cannot - see rvw/Bug_jeremiah_37_10_stray_cvm_marker_2026-10-04.md) - CountSequentialVerseNumberViolations should return 0"
    Case 92
        GetTestDescription = "Rule: no paragraph anywhere carries the unapproved built-in 'Plain Text' style - found 2026-10-06 during the RadiantWordBible scripture-only export investigation (8 occurrences: 2 deliberate tab+CR vertical-space markers, 3 genuinely-bare Chr(13) paragraphs, 3 bare Chr(12) section-break-carrier paragraphs - none of these three kinds should ever carry 'Plain Text'). Correct replacement style is context-dependent, not universal: 'BodyText' where the paragraph is literally part of a section-break mechanic (confirmed via the unaffected Exodus title-to-body boundary precedent); 'BodyTextTopLineCPBB' where it's a spacer immediately before a major heading without itself being a section break (confirmed live on 3 of the 8 occurrences) - CountPlainTextStyleParagraphs should return 0"
    Case 93
        GetTestDescription = "Rule: no paragraph anywhere carries the unapproved built-in 'Normal' style, EXCEPT the row-end paragraphs of tables, 38 (the 2 of the two Bible Index tables and 6 for each of the six Historical Parallels timeline tables, R1224-18 2026-12-27) - found 2026-10-07 during the RadiantWordBible scripture-only export's Pass 3 (originally 3 occurrences; 1 was a genuine residual, fixed via basFixDocxRoutines.ReplaceNormalWithBodyText; the other 2, at the paragraph Word requires between/after the document's two adjacent Bible Index tables, cannot be restyled away from 'Normal' by any means tried - VBA, Immediate-window repro, or the Word UI directly - see EDSG/01-styles.md 'Known exception, confirmed 2026-10-07'). Expected value is 38, not 0: every table row has one such Normal row-end paragraph (EDSG/01-styles.md) - re-diagnose rather than assume regression if this Count changes, since it is tied to the tables' rows - CountNormalStyleParagraphs should return 38"
    Case 94
        GetTestDescription = "Rule: the verse-marker structure matches the canonical 66-book data - per book Heading 1/Heading 2 counts, per-chapter Verse marker counts and Chapter Verse marker coverage (was a separate manual step run before release; automated 2026-10-16 so the release gate can read its Result; writes rpt\VerseStructureAudit.txt) - AuditVerseMarkerStructureIssueCount should return 0"
    Case 95
        GetTestDescription = "Rule: the text is set in free fonts only - every run resolves to Carlito, Noto Sans or Liberation Serif (owner rule 2026-11-07; the fonts that ship with Office and Windows restrict printing and distribution). Reads the font of every run through Word Find in every story and counts the runs outside the allowlist (found 2026-11-07: 18 verse runs, 7 DatAuthRef, 1 footnote, 3 BodyText non-Latin; cleaned by basDocmHygiene.FixDirectFontRuns) - CountFontRunsOutsideAllowlist should return 0"
    Case 96
        GetTestDescription = "Rule: no VerseText paragraph carries a language other than the edition's verse language - English (US) unless the docm property rwb.verseLanguage names another tag (RT-146d, I18N-8, 2026-11-28) - neither on a run nor on a paragraph mark (found 2026-11-10: 17 paragraph marks and 11 text stretches tagged de-DE; cleaned by basDocmHygiene.FixVerseTextLanguage). Characters outside VerseText, for example the German tags in BibleIndexList, are out of scope (follow-up FU-1) - CountVerseRunsNotEnglish should return 0"
    Case 97
        GetTestDescription = "Rule: the document theme fonts and the font slots of the paragraph and character styles name only the three free fonts - Latin, complex script and East Asian slots; a theme token such as +Body Asian counts as the font its theme slot resolves to, an empty slot is fine (found 2026-11-10: Aptos theme, 327 slots naming Calibri, Times New Roman, Arial Unicode MS or MS Mincho; cleaned by basDocmHygiene.FixThemeFonts and FixStyleSlotFonts). The per-script fallback names inside the theme file are RT-40b - CountThemeAndStyleSlotFontsOutsideAllowlist should return 0"
    Case 98
        GetTestDescription = "Rule: no run in a VerseText paragraph carries direct run formatting other than a character style, a language, fonts or the noProof proofing flag (owner decision 2026-11-10: the whole text is marked do-not-check-spelling) - the other tests own language and fonts (found 2026-11-10: bold, complex bold and complex size 9 on spaces, and colour auto overriding the red of Words of Jesus in 2 places; cleaned by basDocmHygiene.FixStrayVerseFormatting). Read from Content.WordOpenXML, about 15 s - CountStrayDirectFormattingRuns should return 0"
    Case 99
        GetTestDescription = "Rule: the RWB front matter and the Study Bible are kept apart (RT-24, 2026-11-12) - the leading RWBFront sections hold only RWBFront paragraph styles and no footnote, endnote, field, hyperlink, table, shape or comment, and no RWBFront style is used after them (RT-142: the italic RWBFrontItalic is allowed inside the back-matter styles RWBBackHeading and RWBBackBody) - CountFrontMatterSeparationViolations should return 0"
    Case 100
        GetTestDescription = "Rule: formal voice (owner decision 2026-11-13, FU-51, RT-84) - no VerseText paragraph holds a contraction: a word ending in an apostrophe (U+2019) plus ll, re, ve, d, m or n't, or the word let's; the possessive 's is not a contraction - CountContractions (basFormalVoice) should return 0; Tests 60 to 65 still test their named forms"
    Case 101
        GetTestDescription = "Rule: no footnote or endnote holds a double space (RT-146a V-1, 2026-11-28) - Test 1 CountDoubleSpaces searches the main story only, and the quotation edits of 2026-11-27 left double spaces in 3 footnotes that no test saw; CountNoteDoubleSpaces reads the footnote and endnote stories; expected 0."
    Case 102
        GetTestDescription = "Rule: the owner's hand-set optional hyphens are kept (RT-146a V-2, 2026-11-28) - a word replacement by Find silently removes one and nothing counted them; CountSoftHyphens counts Chr(31) in the main story and the footnotes; expected 7556 (7515 main + 41 footnotes; 7553 on docm 56b7d1ed, +3 owner soft hyphens 2026-12-06); a changed count needs the owner's decision before the baseline moves."
    Case 103
        GetTestDescription = "Rule: an em dash has no space before or after it (owner 2026-11-29: the verse text uses none, 219 em dashes) - neither a space nor a no-break space next to U+2014 in the body or the footnotes; found 3 outside the verses (p18988 twice, footnote 103); CountSpacedEmDashes expected 0."
    Case 105
        GetTestDescription = "Rule: the back matter equals its approved text file (RT-142, owner 2026-12-01) - the Names of God appendix after Revelation (styles RWBBackHeading and RWBBackBody, italics RWBFrontItalic, the divine name DivineName - K-12 2026-12-06) holds exactly the paragraphs of frontmatter/rwb-back-matter.txt beside the docm, in order, with the same style, text, italic spans and divine-name spans; it is its own section directly after the last verse, with the header of its first heading, not linked (L-2), and no back-matter paragraph stands elsewhere - CountBackMatterMismatches expected 0"
    Case 106
        GetTestDescription = "Rule: the Bible index page numbers are right (FU-143, owner 2026-12-02) - each of the 66 BibleIndexList rows ends with the page on which the Heading 1 of its book starts, as the page shows it (the displayed number in the number style of the book's section); typed numbers, no fields; regenerate with basPageLists.RegeneratePageListsInDocm - CountBibleIndexPageMismatches expected 0"
    Case 108
        GetTestDescription = "Rule: the LORD places are styled (K-12, owner 2026-12-05/06) - every place of the pinned list census/divine-name-lord-places.tsv beside the docm (the n-th whole word Lord of a verse that stands for YHWH, 645 places, copied from aeRWB census/divine-name-lord-edits.tsv) is found with its context and carries DivineName (DivineNameEmphasis inside EmphasisBlack), and no other run in a verse paragraph carries those styles (the appendix's divine names are Test 105's, 2026-12-06); built after step 2 styled the 645 places - CountDivineNamePlaceMismatches expected 0"
    Case 107
        GetTestDescription = "Rule: the Contents page numbers are right (FU-143, owner 2026-12-02) - each ContentsRef row ends with the displayed page of its target (the table ContentsTargets in basPageLists, written once: style and text of the target, a text box or group by its anchor; roman in the front matter), every target has a row, every row has a target and the rows stand in the order of the pages (Names of God after The New Testament); a document without a Contents has nothing to check - CountContentsPageMismatches expected 0"
    Case 104
        GetTestDescription = "Rule: no encoding damage (owner 2026-11-29) - no C1 control character U+0080 to U+009F and no replacement character U+FFFD in the body, footnotes or endnotes; these mark text that was decoded with the wrong encoding (for example a paste from a mis-read file) and are wrong in every language; measured 0 on docm 3d024139; CountEncodingDamage expected 0."
    Case 109
        GetTestDescription = "Rule: the six Historical Parallels timelines equal their data file (R1224-18, owner 2026-12-27) - the" & _
            " bookmarks HP_Timeline_1 to HP_Timeline_6 each hold a 6-row table (per history: title and end label, six labels, a" & _
            " baseline row of shaded cells) whose texts equal data/historical-parallels.<tag>.txt beside the docm, whose baseline is" & _
            " black with segment n blue in both histories of timeline n, and no timeline drawing is left -" & _
            " CountParallelsTimelineMismatches should return 0"
    Case 7 To 78
        GetTestDescription = ""
    Case Else
        GetTestDescription = ""
    End Select
End Function

Private Function GetPassFail(TestNum As Long) As Boolean
    On Error GoTo PROC_ERR
    
    ' Set explicit skip if the test is skipped
    If IsSkipTest(TestNum) Then
        GetPassFailArray(TestNum) = "SKIP!!!!"
        Exit Function
    End If

    m_lastFuncError = False     ' reset before calling any Count function
    m_lastErrorText = ""
    m_ErrorArray(TestNum) = ""
    m_lastHint = ""             ' reset hint before calling any Count function

    Select Case TestNum
    Case 1
        ResultArray(TestNum) = CountDoubleSpaces
        m_HintArray(TestNum) = m_lastHint
    Case 2
        ResultArray(TestNum) = CountDoubleSpacesInShapes
        m_HintArray(TestNum) = m_lastHint
    Case 3
        ResultArray(TestNum) = CountSpaceFollowedByCarriageReturn
        m_HintArray(TestNum) = m_lastHint
    Case 4
        ResultArray(TestNum) = CountDoubleTabs
        m_HintArray(TestNum) = m_lastHint
    Case 5
        ResultArray(TestNum) = CountApprovedStylesInGallery
        m_HintArray(TestNum) = m_lastHint
        m_HintArray(TestNum) = m_lastHint
    Case 6
        ResultArray(TestNum) = CountConsecutiveEmptyParagraphsNotPrecedingBreak
        m_HintArray(TestNum) = m_lastHint
    Case 7
        ResultArray(TestNum) = CountStyleWithSpaceAndNumber
        m_HintArray(TestNum) = m_lastHint
    Case 8
        ResultArray(TestNum) = CountStyleWithNumberAndSpace
        m_HintArray(TestNum) = m_lastHint
    Case 9
        ResultArray(TestNum) = CountPeriodSpaceLeftParenthesis
        m_HintArray(TestNum) = m_lastHint
    Case 10
        ResultArray(TestNum) = CountNonBreakingSpaces
        m_HintArray(TestNum) = m_lastHint
    Case 11
        ResultArray(TestNum) = CountFindNumberDashNumber
        m_HintArray(TestNum) = m_lastHint
    Case 12
        ResultArray(TestNum) = CountNumberDashNumberInFootnotes
        m_HintArray(TestNum) = m_lastHint
    Case 13
        ResultArray(TestNum) = CountEmptyParasWithNoThemeColor
        m_HintArray(TestNum) = m_lastHint
    Case 14
        ResultArray(TestNum) = CountWhiteParagraphMarks
        m_HintArray(TestNum) = m_lastHint
    Case 15
        ResultArray(TestNum) = CountSectionsWithDifferentFirstPage
        m_HintArray(TestNum) = m_lastHint
    Case 16
        ResultArray(TestNum) = CountTotalParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 17
        ResultArray(TestNum) = CountActiveHyperlinks
        m_HintArray(TestNum) = m_lastHint
    Case 18
        ResultArray(TestNum) = CountHeading1
        m_HintArray(TestNum) = m_lastHint
    Case 19
        ResultArray(TestNum) = CountEmptyParasAfterH2
        m_HintArray(TestNum) = m_lastHint
    Case 20
        ResultArray(TestNum) = CountFootnotesFollowedByDigit
        m_HintArray(TestNum) = m_lastHint
    Case 21
        ResultArray(TestNum) = CountNotSpacesAfterFootnoteReferences
        m_HintArray(TestNum) = m_lastHint
    Case 22
        ResultArray(TestNum) = CountWhitespacePaddedEmptyParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 23
        ResultArray(TestNum) = CountDeleteEmptyParagraphsBeforeHeading2
        m_HintArray(TestNum) = m_lastHint
    Case 24
        ResultArray(TestNum) = CountFootnoteReferences
        m_HintArray(TestNum) = m_lastHint
    Case 25
        ResultArray(TestNum) = CountFootnoteReferenceColors
        m_HintArray(TestNum) = m_lastHint
    Case 26
        ResultArray(TestNum) = CheckAllHeaders("Empty")
        m_HintArray(TestNum) = m_lastHint
    Case 27
        ResultArray(TestNum) = CheckAllHeaders("NotEmpty")
        m_HintArray(TestNum) = m_lastHint
    Case 28
        ResultArray(TestNum) = CountTabFollowedByParagraphMarkInHeaders
        m_HintArray(TestNum) = m_lastHint
    Case 29
        ResultArray(TestNum) = CountParagraphsWithoutTabInHeaders
        m_HintArray(TestNum) = m_lastHint
    Case 30
        ResultArray(TestNum) = CountHeaderStyleUsage
        m_HintArray(TestNum) = m_lastHint
    Case 31
        ResultArray(TestNum) = CountParagraphMarksPerHeaderSection
        m_HintArray(TestNum) = m_lastHint
    Case 32
        ResultArray(TestNum) = CountLinefeed
        m_HintArray(TestNum) = m_lastHint
    Case 33
        ResultArray(TestNum) = CountLinefeed(" ")
        m_HintArray(TestNum) = m_lastHint
    Case 34
        ResultArray(TestNum) = CountManualLineBreaksAndWithSpace
        m_HintArray(TestNum) = m_lastHint
    Case 35
        ResultArray(TestNum) = CountManualLineBreaksAndWithSpace(" ")
        m_HintArray(TestNum) = m_lastHint
    Case 36
        ResultArray(TestNum) = CountFooterParagraphsWithFooterStyle
        m_HintArray(TestNum) = m_lastHint
    Case 37
        ResultArray(TestNum) = CountDocTabOnlyParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 38
        ResultArray(TestNum) = CountEmptyParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 39
        ResultArray(TestNum) = CountParagraphMarks_ArialBlack
        m_HintArray(TestNum) = m_lastHint
    Case 40
        ResultArray(TestNum) = CountParagraphMarks_ArialBlackDarkRed
        m_HintArray(TestNum) = m_lastHint
    Case 41
        ResultArray(TestNum) = Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed
        m_HintArray(TestNum) = m_lastHint
    Case 42
        ResultArray(TestNum) = CountBoldFootnotesWordLevel
        m_HintArray(TestNum) = m_lastHint
    Case 43
        ResultArray(TestNum) = CountParagraphMarksWithDarkRedFormatting
        m_HintArray(TestNum) = m_lastHint
    Case 44
        ResultArray(TestNum) = AuditNonPaletteStyleColors
        m_HintArray(TestNum) = m_lastHint
    Case 45
        ResultArray(TestNum) = CountUnapprovedVisibleStyles
        m_HintArray(TestNum) = m_lastHint
    Case 46
        ResultArray(TestNum) = AuditBookHyperlinkStyling
        m_HintArray(TestNum) = m_lastHint
    Case 47
        ResultArray(TestNum) = CountTabOnlyParagraphs("Footer")
        m_HintArray(TestNum) = m_lastHint
    Case 48
        ResultArray(TestNum) = AuditLiberationSansNarrowStyleDetails
        m_HintArray(TestNum) = m_lastHint
    Case 49
        ResultArray(TestNum) = CountAuditStyles_ToFile
        m_HintArray(TestNum) = m_lastHint
    Case 50
        ResultArray(TestNum) = SummarizeHeaderFooterAuditToFile
        m_HintArray(TestNum) = m_lastHint
    Case 51
        ResultArray(TestNum) = CountHeading2
        m_HintArray(TestNum) = m_lastHint
    Case 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65
        contra = ContractionArrayU(TestNum - CARTS + 1)
        ResultArray(TestNum) = CountContraction(contra)
        m_HintArray(TestNum) = m_lastHint
    Case 66
        UnicodeString = ProcessUnicode(MakeUnicodeSeq(&H20, &H2019))            ' Space U+0020 followed by RSQM U+2019
        ResultArray(TestNum) = CountContraction(UnicodeString)
        m_HintArray(TestNum) = m_lastHint
    Case 67
        UnicodeString = ProcessUnicode(MakeUnicodeSeq(&H20, &H201D))            ' Space U+0020 followed by RDQM U+201D
        ResultArray(TestNum) = CountContraction(UnicodeString)
        m_HintArray(TestNum) = m_lastHint
    Case 68
        UnicodeString = ProcessUnicode(MakeUnicodeSeq(&H202F, &H2019))          ' NNBSP U+202F followed by RSQM U+2019
        ResultArray(TestNum) = CountContraction(UnicodeString)
        m_HintArray(TestNum) = m_lastHint
    Case 69
        UnicodeString = ProcessUnicode(MakeUnicodeSeq(&H202F, &H201D))          ' NNBSP U+202F followed by RDQM U+201D
        ResultArray(TestNum) = CountContraction(UnicodeString)
        m_HintArray(TestNum) = m_lastHint
    Case 70
        UnicodeString = ProcessUnicode(MakeUnicodeSeq(&H201C, &H2018, &H201C))  ' Double Opening Quote, Single Opening Quote, Double Opening Quote
        ResultArray(TestNum) = CountContraction(UnicodeString)
        m_HintArray(TestNum) = m_lastHint
    Case 71
        UnicodeString = ProcessUnicode(MakeUnicodeSeq(&H201D, &H2019, &H201D))  ' Double Closing Quote, Single Closing Quote, Double Closing Quote
        ResultArray(TestNum) = CountContraction(UnicodeString)
        m_HintArray(TestNum) = m_lastHint
    Case 72
        If OneVersePerPara Then
            ResultArray(TestNum) = CountStyleParagraphsNotAligned("VerseText", wdAlignParagraphJustify)
        m_HintArray(TestNum) = m_lastHint
        End If
    Case 73
        ResultArray(TestNum) = CountInvisibleCharacters()
        m_HintArray(TestNum) = m_lastHint
    Case 74
        ResultArray(TestNum) = CountEmptyParagraphsWithInlineContent
        m_HintArray(TestNum) = m_lastHint
    Case 75
        ResultArray(TestNum) = CountApprovedStylesWithListParagraphRisk
        m_HintArray(TestNum) = m_lastHint
    Case 76
        ResultArray(TestNum) = CountApprovedStylesWithAutoUpdateOn
        m_HintArray(TestNum) = m_lastHint
    Case 77
        ResultArray(TestNum) = CountApprovedStylesWithUnhideWhenUsedOn
        m_HintArray(TestNum) = m_lastHint
    Case 78
        ResultArray(TestNum) = CountApprovedStylesWithWrongPriority
        m_HintArray(TestNum) = m_lastHint
    Case 79
        ResultArray(TestNum) = CountNumericOrdinals
        m_HintArray(TestNum) = m_lastHint
    Case 80
        ResultArray(TestNum) = CountBareEmptyParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 81
        ResultArray(TestNum) = CountAuditCharacterStyles_ToFile
        m_HintArray(TestNum) = m_lastHint
    Case 82
        ResultArray(TestNum) = CountVerseMarker
        m_HintArray(TestNum) = m_lastHint
    Case 83
        ResultArray(TestNum) = CountChapterVerseMarker
        m_HintArray(TestNum) = m_lastHint
    Case 84
        ResultArray(TestNum) = CountHeaderFooterStyleViolations
        m_HintArray(TestNum) = m_lastHint
    Case 85
        ResultArray(TestNum) = CountStyleParagraphsNotAligned("PsalmSuperscription", wdAlignParagraphLeft)
        m_HintArray(TestNum) = m_lastHint
    Case 86
        ResultArray(TestNum) = CountStyleParagraphsNotAligned("Psalms BOOK", wdAlignParagraphLeft)
        m_HintArray(TestNum) = m_lastHint
    Case 87
        ResultArray(TestNum) = CountMarkerStyleOutsideVerseText
        m_HintArray(TestNum) = m_lastHint
    Case 88
        ResultArray(TestNum) = AuditColorConstants
        m_HintArray(TestNum) = m_lastHint
    Case 89
        ResultArray(TestNum) = CountBuiltInHyperlinkStyleRuns
        m_HintArray(TestNum) = m_lastHint
    Case 90
        ResultArray(TestNum) = CountSpaceBeforePunctuation
        m_HintArray(TestNum) = m_lastHint
    Case 91
        ResultArray(TestNum) = CountSequentialVerseNumberViolations
        m_HintArray(TestNum) = m_lastHint
    Case 92
        ResultArray(TestNum) = CountPlainTextStyleParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 93
        ResultArray(TestNum) = CountNormalStyleParagraphs
        m_HintArray(TestNum) = m_lastHint
    Case 94
        ResultArray(TestNum) = AuditVerseMarkerStructureIssueCount
        m_HintArray(TestNum) = "see rpt\VerseStructureAudit.txt"
    Case 95
        ResultArray(TestNum) = CountFontRunsOutsideAllowlist
        m_HintArray(TestNum) = "run FontRunAudit (basFontRunAudit) for the list"
    Case 96
        ResultArray(TestNum) = CountVerseRunsNotEnglish
        m_HintArray(TestNum) = "run ListVerseRunsNotEnglish (basDocmHygiene) for the list"
    Case 97
        ResultArray(TestNum) = CountThemeAndStyleSlotFontsOutsideAllowlist
        m_HintArray(TestNum) = "run ListThemeFonts and ListStyleSlotFonts (basDocmHygiene) for the list"
    Case 98
        ResultArray(TestNum) = CountStrayDirectFormattingRuns
        m_HintArray(TestNum) = "run ListStrayVerseFormatting (basDocmHygiene) for the list"
    Case 99
        ResultArray(TestNum) = CountFrontMatterSeparationViolations
        m_HintArray(TestNum) = "run ListFrontMatterSeparation (basRwbFrontMatter) for the list"
    Case 100
        ResultArray(TestNum) = basFormalVoice.CountContractions
        m_HintArray(TestNum) = "run ListContractions (basFormalVoice) for the list; FixContractions writes the full forms"
    Case 101
        ResultArray(TestNum) = CountNoteDoubleSpaces
        m_HintArray(TestNum) = "search the footnotes for two spaces (Find in the footnote pane); Test 1 covers the main story"
    Case 102
        ResultArray(TestNum) = CountSoftHyphens
        m_HintArray(TestNum) = "optional hyphens " & m_softHyphenSplit & "; a changed count means a word edit added or lost one (py/docm_front_softhyphens.py for the front matter)"
    Case 103
        ResultArray(TestNum) = CountSpacedEmDashes
        m_HintArray(TestNum) = "find "" ^+"" and ""^+ "" (Word: ^+ is the em dash) in the body and the footnotes"
    Case 105
        ResultArray(TestNum) = CountBackMatterMismatches
        m_HintArray(TestNum) = "run ListBackMatterMismatches (basRwbFrontMatter) for the list; the text file is frontmatter/rwb-back-matter.txt"
    Case 106
        ResultArray(TestNum) = CountBibleIndexPageMismatches
        m_HintArray(TestNum) = "run ListPageListMismatches (basPageLists) for the list; fix with RegeneratePageListsInDocm, then save"
    Case 108
        ResultArray(TestNum) = CountDivineNamePlaceMismatches
        m_HintArray(TestNum) = "run ListDivineNamePlaces (basDivineNameStyle): rpt\DivineNamePlaces.txt lists every place (to do / done / PROBLEM)"
    Case 107
        ResultArray(TestNum) = CountContentsPageMismatches
        m_HintArray(TestNum) = "run ListPageListMismatches (basPageLists) for the list; fix with RegeneratePageListsInDocm, then save"
    Case 104
        ResultArray(TestNum) = CountEncodingDamage
        m_HintArray(TestNum) = "find ^u65533 (U+FFFD) and the C1 characters ^u128 to ^u159 in the body and the footnotes; the text around them was decoded with the wrong encoding"
    Case 109
        ResultArray(TestNum) = CountParallelsTimelineMismatches
        m_HintArray(TestNum) = "the Immediate window lists each difference; rebuild with RebuildParallelsTimelinesInDocm" & _
            " (basParallelsTimeline), the data file is data/historical-parallels.en-US.txt"
    Case Else
        Debug.Print "TestNum = " & TestNum & " >The test number is outside the accepted range"
    End Select

    ' If any Count function errored, override Result with sentinel so test shows FAIL
    If m_lastFuncError Then
        ResultArray(TestNum) = -1
        m_ErrorArray(TestNum) = m_lastErrorText
        m_HintArray(TestNum) = "function error: " & m_lastErrorText
        If Len(m_lastHint) > 0 Then m_HintArray(TestNum) = m_HintArray(TestNum) & " | " & m_lastHint
        Debug.Print "!! Test " & TestNum & " Result overridden to -1 (function error: " & m_lastErrorText & ")"
    End If

    If ResultArray(TestNum) = oneBasedExpectedArray(TestNum) Then
        GetPassFailArray(TestNum) = "PASS    "
    Else
        GetPassFailArray(TestNum) = "FAIL!!!!"
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.GetPassFail | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "GetPassFail"
    Resume PROC_EXIT
End Function

'=========================================================================
' Routine : Fixed14Str
' Purpose : Pads the input string to a fixed width of 14 characters.
' Input   : MyResult - String to be padded.
' Output  : String of exactly 14 characters, right-padded with spaces.
' Notes   : Useful for column-aligned output or diagnostics.
'=========================================================================
Private Function Fixed14Str(MyResult As String) As String
    On Error GoTo PROC_ERR

    Const fixedWidth = 14
    Fixed14Str = Left(MyResult & String(fixedWidth, " "), fixedWidth)
    'Debug.Print "The fixed width string is:" & vbCrLf & "[" & Fixed14Str & "]"
    'Debug.Print "[12345678901234]"

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.Fixed14Str | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "Fixed14Str"
    Resume PROC_EXIT
End Function

Private Function RunTest(num As Long, Optional SkipTest As Variant) As Boolean
    Dim startTime As Double
    Dim endTime As Double
    Dim runTime As Double
    
    ' Record the start timer for each test
    startTime = Timer

    On Error GoTo PROC_ERR

    Debug.Print ">> Starting Test " & num
    DoEvents
    ' 2026-11-30: in a full run, put the cursor back at the start of the document before each test. A test that
    ' selects its first hit (Test 93 always does: 2 Normal paragraphs are expected) left Word about 20x slower on
    ' style reads (canary 0.9 to 18-20 ms), and Test 94 then took 1,177 s instead of 260 s (owner's Word, same
    ' docm, same session; only the selection differed). A single-test run keeps the jump to its first hit.
    If OneTest = 0 Then ActiveDocument.Range(0, 0).Select
    GetPassFail (num)

    Select Case num
    Case 1
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountDoubleSpaces"
    Case 2
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountDoubleSpacesInShapes"
    Case 3
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountSpaceFollowedByCarriageReturn"
    Case 4
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountDoubleTabs"
    Case 5
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountApprovedStylesInGallery"
    Case 6
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountConsecutiveEmptyParagraphsNotPrecedingBreak"
    Case 7
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountStyleWithSpaceAndNumber"
    Case 8
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountStyleWithNumberAndSpace"
    Case 9
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountPeriodSpaceLeftParenthesis"
    Case 10
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountNonBreakingSpaces"
    Case 11
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFindNumberDashNumber"
    Case 12
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountNumberDashNumberInFootnotes"
    Case 13
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountEmptyParasWithNoThemeColor"
    Case 14
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountWhiteParagraphMarks"
    Case 15
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountSectionsWithDifferentFirstPage"
    Case 16
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountTotalParagraphs"
    Case 17
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountActiveHyperlinks"
    Case 18
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountHeading1"
    Case 19
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountEmptyParasAfterH2"
    Case 20
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFootnotesFollowedByDigit"
    Case 21
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountNotSpacesAfterFootnoteReferences"
    Case 22
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountWhitespacePaddedEmptyParagraphs"
    Case 23
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountDeleteEmptyParagraphsBeforeHeading2"
    Case 24
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFootnoteReferences"
    Case 25
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFootnoteReferenceColors"
    Case 26
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CheckAllHeaders(" & "Empty" & ")"
    Case 27
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CheckAllHeaders(" & "NotEmpty" & ")"
    Case 28
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountTabFollowedByParagraphMarkInHeaders"
    Case 29
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountParagraphsWithoutTabInHeaders"
    Case 30
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountHeaderStyleUsage"
    Case 31
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountParagraphMarksPerHeaderSection"
    Case 32
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountLinefeed"
    Case 33
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountLinefeed(" & """ """ & ")"
    Case 34
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountManualLineBreaksAndWithSpace"
    Case 35
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountManualLineBreaksAndWithSpace(" & """ """ & ")"
    Case 36
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFooterParagraphsWithFooterStyle  FIX: ReapplyTheFootersToAllFooters"
    Case 37
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountDocTabOnlyParagraphs"
    Case 38
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountEmptyParagraphs"
    Case 39
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountParagraphMarks_ArialBlack"
    Case 40
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountParagraphMarks_ArialBlackDarkRed"
    Case 41
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed"
    Case 42
        'Debug.Print ">> Expected Routine Runtime ~ 80 seconds"
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountBoldFootnotesWordLevel"
    Case 43
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountParagraphMarksWithDarkRedFormatting"
    Case 44
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "AuditNonPaletteStyleColors"
    Case 45
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountUnapprovedVisibleStyles"
    Case 46
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "AuditBookHyperlinkStyling"
    Case 47
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountTabOnlyParagraphs(" & """Footer""" & ")"
    Case 48
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "AuditLiberationSansNarrowStyleDetails"
    Case 49
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountAuditStyles_ToFile"
    Case 50
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "SummarizeHeaderFooterAuditToFile"
    Case 51
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountHeading2"
    Case 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "U+2019 CountContraction(" & """" & ContractionArrayU(num - CARTS + 1) & """" & ")"
    Case 66, 67, 68, 69, 70, 71
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), UnicodeLabelU & " CountContraction(" & """" & UnicodeString & """" & "])"    ' Using [] to delineate unicode string in test output
    Case 72
        If OneVersePerPara Then
            Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountStyleParagraphsNotAligned(VerseText, Justify)"
        End If
    Case 73
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountInvisibleCharacters"
    Case 74
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountEmptyParagraphsWithInlineContent"
    Case 75
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountApprovedStylesWithListParagraphRisk"
    Case 76
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountApprovedStylesWithAutoUpdateOn"
    Case 77
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountApprovedStylesWithUnhideWhenUsedOn"
    Case 78
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountApprovedStylesWithWrongPriority"
    Case 79
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountNumericOrdinals"
    Case 80
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountBareEmptyParagraphs"
    Case 81
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountAuditCharacterStyles_ToFile"
    Case 82
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountVerseMarker"
    Case 83
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountChapterVerseMarker"
    Case 84
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountHeaderFooterStyleViolations"
    Case 85
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountStyleParagraphsNotAligned(PsalmSuperscription, Left)"
    Case 86
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountStyleParagraphsNotAligned(Psalms BOOK, Left)"
    Case 87
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountMarkerStyleOutsideVerseText"
    Case 88
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "AuditColorConstants"
    Case 89
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountBuiltInHyperlinkStyleRuns"
    Case 90
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountSpaceBeforePunctuation"
    Case 91
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountSequentialVerseNumberViolations"
    Case 92
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountPlainTextStyleParagraphs"
    Case 93
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountNormalStyleParagraphs"
    Case 94
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "AuditVerseMarkerStructureIssueCount"
    Case 95
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFontRunsOutsideAllowlist"
    Case 96
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountVerseRunsNotEnglish"
    Case 97
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountThemeAndStyleSlotFontsOutsideAllowlist"
    Case 98
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountStrayDirectFormattingRuns"
    Case 99
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountFrontMatterSeparationViolations"
    Case 100
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountContractions"
    Case 101
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountNoteDoubleSpaces"
    Case 102
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountSoftHyphens"
    Case 103
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountSpacedEmDashes"
    Case 105
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountBackMatterMismatches"
    Case 106
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountBibleIndexPageMismatches"
    Case 108
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountDivineNamePlaceMismatches"
    Case 107
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountContentsPageMismatches"
    Case 104
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), "CountEncodingDamage"
    Case 109
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), _
            "CountParallelsTimelineMismatches"
    Case Else
        Debug.Print "num = " & num & " >>The test number is outside the accepted range"
    End Select

    ' Unified First-hit emission on FAIL. Standard across all slots.
    ' Always emit on FAIL; placeholder text where the test function has
    ' not populated m_lastHint flags the gap as a future enrichment TODO
    ' rather than hiding it.
    If GetPassFailArray(num) = "FAIL!!!!" Then
        If m_HintArray(num) <> "" Then
            Debug.Print , , , "  >> First hit: " & m_HintArray(num)
        Else
            Debug.Print , , , "  >> First hit: (no hint provided by test function)"
        End If
    End If

    ' Per-slot description (SSOT: GetTestDescription). Emitted on every
    ' run, parallel to First hit, only when the slot has been authored.
    If GetTestDescription(num) <> "" Then
        Debug.Print , , , "  " & GetTestDescription(num)
    End If
    'Debug.Print "!!! OneTest = " & OneTest, "num = " & num

    If TestReportFlag And OneTest = 0 And IsMissing(SkipTest) Then
        'Debug.Print "A>", "num = " & num
        Call OutputTestReport(num)
    ElseIf TestReportFlag And OneTest = 0 And Not IsMissing(SkipTest) Then
        'Debug.Print "B>", "num = " & num, "SkipTest = " & SkipTest
        Call OutputTestReport(num, SkipTest)
        'Stop
    End If

    endTime = Timer
    runTime = endTime - startTime
    
    ' Output the runtime in seconds and hundredths of a second
    'MsgBox "Routine Runtime: " & Format(runTime, "0.00") & " seconds"
    If bTimeAllTests Then Debug.Print "Routine Runtime: " & Format(runTime, "0.00") & " seconds"
    If runTime < 0 Then runTime = runTime + 86400
    LogTestLap num, runTime

PROC_EXIT:
    Exit Function
PROC_ERR:
    Dim answer As Long
    answer = MsgBox("Err = " & Err.Number & " " & Err.Description & vbCrLf & "Do you want to continue?", vbQuestion + vbYesNo, "Continue or Stop")
    If answer = vbYes Then
        'MsgBox "You chose to continue.", vbInformation, "Continue"
        Resume
    Else
        'MsgBox "You chose to stop.", vbInformation, "Stop"
        'Exit Sub
        'Stop
    End If
    Debug.Print "!!! Error in Test num = " & num, "Function RunTest !!!"
    If num = 1 Then
        Debug.Print ">(1)"
        Debug.Print GetPassFail(1)
        Debug.Print "num = " & num
        Debug.Print "ResultArray(1) = " & ResultArray(1)
        Debug.Print "oneBasedExpectedArray(1) = " & oneBasedExpectedArray
        Debug.Print GetPassFail(1), "Copy ()", "Test = " & num, ResultArray(1), oneBasedExpectedArray(1), "CountDoubleSpaces"
    End If
    NoteFunctionError "RunTest"
    Resume PROC_EXIT
End Function

Private Function OutputTestReport(num As Long, Optional SkipTest As Variant) As Boolean
    On Error GoTo PROC_ERR
    
    Select Case num
    Case 1
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountDoubleSpaces"
    Case 2
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountDoubleSpacesInShapes"
    Case 3
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountSpaceFollowedByCarriageReturn"
    Case 4
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountDoubleTabs"
    Case 5
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "TestSlotAvailable"
    Case 6
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountConsecutiveEmptyParagraphsNotPrecedingBreak"
    Case 7
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountStyleWithSpaceAndNumber"
    Case 8
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountStyleWithNumberAndSpace"
    Case 9
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountPeriodSpaceLeftParenthesis"
    Case 10
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountNonBreakingSpaces"
    Case 11
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFindNumberDashNumber"
    Case 12
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountNumberDashNumberInFootnotes"
    Case 13
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountEmptyParasWithNoThemeColor"
    Case 14
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountWhiteParagraphMarks"
    Case 15
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountSectionsWithDifferentFirstPage"
    Case 16
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountTotalParagraphs"
    Case 17
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountActiveHyperlinks"
    Case 18
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountHeading1"
    Case 19
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountEmptyParasAfterH2"
    Case 20
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFootnotesFollowedByDigit"
    Case 21
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountNotSpacesAfterFootnoteReferences"
    Case 22
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountWhitespacePaddedEmptyParagraphs"
    Case 23
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountDeleteEmptyParagraphsBeforeHeading2"
    Case 24
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFootnoteReferences"
    Case 25
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFootnoteReferenceColors"
    Case 26
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CheckAllHeaders(" & "Empty" & ")"
    Case 27
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CheckAllHeaders(" & "NotEmpty" & ")"
    Case 28
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountTabFollowedByParagraphMarkInHeaders"
    Case 29
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountParagraphsWithoutTabInHeaders"
    Case 30
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountHeaderStyleUsage"
    Case 31
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountParagraphMarksPerHeaderSection"
    Case 32
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountLinefeed"
    Case 33
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountLinefeed(" & """ """ & ")"
    Case 34
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountManualLineBreaksAndWithSpace"
    Case 35
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountManualLineBreaksAndWithSpace(" & """ """ & ")"
    Case 36
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFooterParagraphsWithFooterStyle  FIX: ReapplyTheFootersToAllFooters"
    Case 37
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountDocTabOnlyParagraphs"
    Case 38
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountEmptyParagraphs"
    Case 39
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountParagraphMarks_ArialBlack"
    Case 40
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountParagraphMarks_ArialBlackDarkRed"
    Case 41
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed"
    Case 42
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountBoldFootnotesWordLevel"
    Case 43
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountParagraphMarksWithDarkRedFormatting"
    Case 44
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "AuditNonPaletteStyleColors"
    Case 45
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountUnapprovedVisibleStyles"
    Case 46
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "AuditBookHyperlinkStyling"
    Case 47
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountTabOnlyParagraphs(" & """Footer""" & ")"
    Case 48
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "AuditLiberationSansNarrowStyleDetails"
    Case 49
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountAuditStyles_ToFile"
    Case 50
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "SummarizeHeaderFooterAuditToFile"
    Case 51
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountHeading2"
    Case 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "U+2019 CountContraction(" & """" & ContractionArrayU(num - CARTS + 1) & """" & ")"
    Case 66, 67, 68, 69, 70, 71
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & UnicodeLabelU & " CountContraction([" & """" & UnicodeString & """" & "])"    ' Using [] to delineate unicode string in test output
    Case 72
        If OneVersePerPara Then
            BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountStyleParagraphsNotAligned(VerseText, Justify)"
        End If
    Case 73
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountInvisibleCharacters"
    Case 74
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountEmptyParagraphsWithInlineContent"
    Case 75
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountApprovedStylesWithListParagraphRisk"
    Case 76
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountApprovedStylesWithAutoUpdateOn"
    Case 77
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountApprovedStylesWithUnhideWhenUsedOn"
    Case 78
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountApprovedStylesWithWrongPriority"
    Case 79
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountNumericOrdinals"
    Case 80
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountBareEmptyParagraphs"
    Case 81
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountAuditCharacterStyles_ToFile"
    Case 82
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountVerseMarker"
    Case 83
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountChapterVerseMarker"
    Case 84
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountHeaderFooterStyleViolations"
    Case 85
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountStyleParagraphsNotAligned(PsalmSuperscription, Left)"
    Case 86
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountStyleParagraphsNotAligned(Psalms BOOK, Left)"
    Case 87
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountMarkerStyleOutsideVerseText"
    Case 88
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "AuditColorConstants"
    Case 89
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountBuiltInHyperlinkStyleRuns"
    Case 90
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountSpaceBeforePunctuation"
    Case 91
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountSequentialVerseNumberViolations"
    Case 92
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountPlainTextStyleParagraphs"
    Case 93
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountNormalStyleParagraphs"
    Case 94
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "AuditVerseMarkerStructureIssueCount"
    Case 95
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFontRunsOutsideAllowlist"
    Case 96
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountVerseRunsNotEnglish"
    Case 97
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountThemeAndStyleSlotFontsOutsideAllowlist"
    Case 98
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountStrayDirectFormattingRuns"
    Case 99
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountFrontMatterSeparationViolations"
    Case 100
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountContractions"
    Case 101
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountNoteDoubleSpaces"
    Case 102
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountSoftHyphens"
    Case 103
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountSpacedEmDashes"
    Case 105
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountBackMatterMismatches"
    Case 106
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountBibleIndexPageMismatches"
    Case 108
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountDivineNamePlaceMismatches"
    Case 107
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountContentsPageMismatches"
    Case 104
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & "CountEncodingDamage"
    Case 109
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & _
            Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & _
            "CountParallelsTimelineMismatches"
    Case Else
        Debug.Print "num = " & num & " >>>The test number is outside the accepted range"
    End Select

    ' Unified First-hit emission on FAIL. Standard across all slots.
    ' Always emit on FAIL; placeholder text where the test function has
    ' not populated m_lastHint flags the gap as a future enrichment TODO
    ' rather than hiding it.
    If GetPassFailArray(num) = "FAIL!!!!" Then
        If m_HintArray(num) <> "" Then
            BufAppend "  >> First hit: " & m_HintArray(num)
        Else
            BufAppend "  >> First hit: (no hint provided by test function)"
        End If
    End If

    ' Per-slot description (SSOT: GetTestDescription). Emitted on every
    ' run, parallel to First hit, only when the slot has been authored.
    If GetTestDescription(num) <> "" Then
        BufAppend "  " & GetTestDescription(num)
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.OutputTestReport | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "OutputTestReport"
    Resume PROC_EXIT
End Function

'====================================================================
' Function: CountInvisibleCharacters
'
' Purpose:
'   Counts invisible Unicode characters across all document stories.
'   These characters are visually silent but can corrupt search results,
'   style normalization, and USFM export if present.
'
' Characters checked:
'   U+200B  ZERO WIDTH SPACE
'   U+200C  ZERO WIDTH NON-JOINER
'   U+200D  ZERO WIDTH JOINER
'   U+FEFF  ZERO WIDTH NO-BREAK SPACE (byte-order mark)
'   U+2060  WORD JOINER
'
' Returns:
'   Long - total Count across all story ranges.
'   0 = clean (expected pass); > 0 = violations found (fail).
'
' Test: RUN_THE_TESTS(73)
'====================================================================
Private Function CountInvisibleCharacters() As Long
    On Error GoTo PROC_ERR

    Dim r As Word.Range
    Dim storyText As String
    Dim targets As Variant
    Dim counts() As Long
    Dim i As Long
    Dim total As Long

    targets = Array(ChrW(&H200B), ChrW(&H200C), ChrW(&H200D), ChrW(&HFEFF), ChrW(&H2060), _
                    ChrW(&H200E), ChrW(&H200F), ChrW(&H202A), ChrW(&H202B), ChrW(&H202C), ChrW(&H202D), ChrW(&H202E), _
                    ChrW(&H2066), ChrW(&H2067), ChrW(&H2068), ChrW(&H2069), ChrW(&H61C))  ' zero-width characters, then the direction marks (2026-11-29)
    ReDim counts(UBound(targets))

    ' Speed-up 2026-11-30: read each story's text ONCE (was r.Text once per character, 17 copies of the whole story
    ' out of Word: 76 s in the owner's Word, 70 s on the bench copy; now 4.6 s). Same stories, same characters,
    ' same count (OccurrencesOf: binary compare, as Split did).
    For Each r In ActiveDocument.StoryRanges
        storyText = r.Text
        For i = 0 To UBound(targets)
            counts(i) = counts(i) + OccurrencesOf(storyText, targets(i))
        Next i
    Next r

    For i = 0 To UBound(counts)
        total = total + counts(i)
    Next i

    CountInvisibleCharacters = total

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountInvisibleCharacters | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountInvisibleCharacters"
    Resume PROC_EXIT
End Function

'====================================================================
' Function: CountStyleParagraphsNotAligned
'
' Purpose:
'   Counts paragraphs of a given style whose Alignment does not match
'   the expected alignment for that style. Backs the per-style
'   alignment gates: VerseText must always be justified (slot 72);
'   PsalmSuperscription and Psalms BOOK are left-aligned by design
'   (slots 85, 86).
'
' Parameters:
'   StyleName    (String)              - Style.NameLocal to match.
'   wantAlignment (WdParagraphAlignment) - The alignment that style
'                                          is expected to have.
'
' Returns:
'   Long - Count of matching-style paragraphs whose Alignment is not
'          wantAlignment. Expected 0 for all three callers above.
'
' Behavior:
'   Single bounded walk of ActiveDocument.Paragraphs - same shape as
'   GetMarkerTotals (basVerseStructureAudit.bas) - not a Find-based
'   scan, so it has no page-navigation dependency.
'====================================================================
Private Function CountStyleParagraphsNotAligned( _
    ByVal StyleName As String, _
    ByVal wantAlignment As WdParagraphAlignment) As Long

    On Error GoTo PROC_ERR

    Dim oPara As Word.Paragraph
    Dim Count As Long
    Count = 0

    For Each oPara In ActiveDocument.Paragraphs
        If oPara.Style.NameLocal = StyleName Then
            If oPara.Alignment <> wantAlignment Then
                Count = Count + 1
                If m_lastHint = "" Then
                    m_lastHint = "Page " & oPara.Range.Information(wdActiveEndAdjustedPageNumber) _
                        & ": " & Left(oPara.Range.Text, 60)
                End If
            End If
        End If
    Next oPara

    CountStyleParagraphsNotAligned = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountStyleParagraphsNotAligned | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountStyleParagraphsNotAligned"
    Resume PROC_EXIT
End Function

'==============================================================================
' Function: CountContraction
'
' Purpose:
'   Counts occurrences of a specific English contraction in the active document
'   using Word's native Find engine. The search is case-insensitive and optimized
'   for performance on large documents.
'
' Caveats:
'   - Matches only literal text using Word VBA's Find object.
'   - Will NOT find contraction substrings embedded within a larger word
'     (e.g., "it's" inside "Spirit's"), even though Ctrl+H may appear to do so.
'     This is a known difference between the Word UI search and the VBA Find API.
'   - Designed for standalone contractions (whole words), not sub-word matches.
'   - 20260215 Updated to use CountInStory (Doc, footnotes, etc.)
'
' Additional:
'   - Can also accept up to 3 code points as a string when not calling
'     the contraction array.
'
' Parameters:
'   contraction  The contraction to search for, using Unicode U+2019 (ChrW(&H2019))
'                Tests 52~65
'   or           A Unicode string of up to 3 code points
'                Tests 66~
'
' Returns:
'   The number of matches found.
'==============================================================================
Private Function CountContraction(ByVal contraction As String) As Long
    On Error GoTo PROC_ERR

    Dim s As Word.Range
    Dim Count As Long

    Count = 0

    For Each s In ActiveDocument.StoryRanges
        Count = Count + CountInStory(s, contraction)
    Next

    CountContraction = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountContraction | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountContraction"
    Resume PROC_EXIT
End Function

Private Function CountInStory(rng As Word.Range, contraction As String) As Long
    On Error GoTo PROC_ERR

    Dim Count As Long
    Dim firstHitRng As Word.Range
    Count = 0

    With rng.Find
        .ClearFormatting
        .Text = contraction
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .Wrap = wdFindStop
    End With

    Do While rng.Find.Execute
        Count = Count + 1
        ' Duplicate (detach) the first hit's paragraph range instead of
        ' querying Information() on it here - Information(wdActiveEnd
        ' AdjustedPageNumber) forces a full repagination, and doing that on
        ' the live search range mid-loop corrupts Find's range state on a
        ' large document, silently truncating the match loop to 1 hit
        ' (discovered on Test 70's 73-instance run, 2026-09-14). The
        ' Duplicate is unaffected by the Collapse/Execute calls that follow,
        ' so the page lookup is deferred to after the loop completes.
        If firstHitRng Is Nothing Then Set firstHitRng = rng.Paragraphs(1).Range.Duplicate
        rng.Collapse wdCollapseEnd
    Loop

    If Not firstHitRng Is Nothing And m_lastHint = "" Then
        m_lastHint = "page " & firstHitRng.Information(wdActiveEndAdjustedPageNumber) & _
            ": " & Left(firstHitRng.Text, 60)
    End If

    CountInStory = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountInStory | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountInStory"
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: SummarizeHeaderFooterAuditToFile
'
' Purpose:
'   Write a clean audit summary of all header/footer results
'   to the shared diagnostics file: rpt\HeaderFooterAudit.txt.
'
'   This file is overwritten only on failure and remains stable
'   across passing runs to avoid Git churn or session ID noise.
'
'   The audit contains linewise status of each header/footer
'   region, tracking anomalies such As Word.Style drift, legacy font
'   usage, or unexpected layout artifacts.
'
' Behavior:
'   - Overwrites the target file only if failure is detected
'   - Sorts output by section and header/footer type
'   - Skips export entirely if diagnostics are clean
'
' Output Format:
'   [FAIL] Section 3 Footer - Legacy font detected: TimesNewRoman
'   [PASS] Section 3 Header - Styles consistent
'
'   File: rpt\HeaderFooterAudit.txt
'
' References:
'   See commit changelog #270 for rationale
'
' Visibility:
'   Exported in diagnostics mode; safe for GitHub.io surfacing
'=========================================================================
Private Function SummarizeHeaderFooterAuditToFile()
    On Error GoTo PROC_ERR

    Dim sec As Word.Section, hf As HeaderFooter, p As Word.Paragraph
    Dim paraText As String, paraStyle As String
    Dim asciiVal As Long
    Dim headerOk As Boolean, footerOk As Boolean
    Dim dictAsciiCount As Object, dictAsciiDesc As Object
    Dim dictAllStyles As Object
    Dim dictBadHeaderStyles As Object, dictBadFooterStyles As Object
    Dim totalSections As Long
    Dim fs As Object, ts As Object
    Dim rptPath As String

    ' Create dictionary objects
    Set dictAsciiCount = CreateObject("Scripting.Dictionary")
    Set dictAsciiDesc = CreateObject("Scripting.Dictionary")
    Set dictAllStyles = CreateObject("Scripting.Dictionary")
    Set dictBadHeaderStyles = CreateObject("Scripting.Dictionary")
    Set dictBadFooterStyles = CreateObject("Scripting.Dictionary")

    headerOk = True: footerOk = True
    totalSections = ActiveDocument.Sections.Count

    ' Prepare folder and file
    rptPath = ActiveDocument.Path & "\rpt"
    If Dir(rptPath, vbDirectory) = "" Then MkDir rptPath
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set ts = fs.CreateTextFile(rptPath & "\HeaderFooterAudit.txt", True)

    ts.WriteLine "=== Header/Footer ASCII Audit Summary ==="
    ts.WriteLine "Total Sections: " & totalSections
    'Debug.Print "Total Sections: " & totalSections

    For Each sec In ActiveDocument.Sections
        For Each hf In sec.Headers
            If hf.Exists Then
                For Each p In hf.Range.Paragraphs
                    paraText = p.Range.Text
                    asciiVal = AscW(Left(paraText, 1))
                    paraStyle = p.Style.NameLocal
                    If paraStyle <> "TheHeaders" Then
                        headerOk = False
                        dictBadHeaderStyles("SECTION " & sec.index & " = " & paraStyle) = ""
                    End If

                    If Not dictAsciiCount.Exists(asciiVal) Then dictAsciiCount(asciiVal) = 0
                    dictAsciiCount(asciiVal) = dictAsciiCount(asciiVal) + 1

                    If Not dictAsciiDesc.Exists(asciiVal) Then
                        If asciiVal >= 32 And asciiVal <= 126 Then
                            dictAsciiDesc(asciiVal) = ChrW(asciiVal)
                        ElseIf asciiVal = 9 Then
                            dictAsciiDesc(asciiVal) = "[Tab]"
                        ElseIf asciiVal = 13 Then
                            dictAsciiDesc(asciiVal) = "[CR]"
                        Else
                            dictAsciiDesc(asciiVal) = "[Non-printable]"
                        End If
                    End If

                    If Not dictAllStyles.Exists(paraStyle) Then dictAllStyles(paraStyle) = "Header"
                Next p
            End If
        Next hf

        For Each hf In sec.Footers
            If hf.Exists Then
                For Each p In hf.Range.Paragraphs
                    paraText = p.Range.Text
                    asciiVal = AscW(Left(paraText, 1))
                    paraStyle = p.Style.NameLocal
                    If paraStyle <> "TheFooters" Then
                        footerOk = False
                        dictBadFooterStyles("SECTION " & sec.index & " = " & paraStyle) = ""
                    End If

                    If Not dictAsciiCount.Exists(asciiVal) Then dictAsciiCount(asciiVal) = 0
                    dictAsciiCount(asciiVal) = dictAsciiCount(asciiVal) + 1

                    If Not dictAsciiDesc.Exists(asciiVal) Then
                        If asciiVal >= 32 And asciiVal <= 126 Then
                            dictAsciiDesc(asciiVal) = ChrW(asciiVal)
                        ElseIf asciiVal = 9 Then
                            dictAsciiDesc(asciiVal) = "[Tab]"
                        ElseIf asciiVal = 13 Then
                            dictAsciiDesc(asciiVal) = "[CR]"
                        Else
                            dictAsciiDesc(asciiVal) = "[Non-printable]"
                        End If
                    End If

                    If Not dictAllStyles.Exists(paraStyle) Then dictAllStyles(paraStyle) = "Footer"
                Next p
            End If
        Next hf
    Next sec

    ' Output to file based on validation
    If headerOk And footerOk Then
        ts.WriteLine "--- ASCII Value Counts and Descriptions ---"
        Dim key As Variant
        For Each key In dictAsciiCount.Keys
            ts.WriteLine "ASCII=" & key & _
                " | Count=" & dictAsciiCount(key) & _
                " | Desc=" & dictAsciiDesc(key)
        Next key
        
        Dim styleKey As Variant
        Dim allGoodStyles As Boolean
        Dim tempDict As Object
        Set tempDict = CreateObject("Scripting.Dictionary")

        ' Build tempDict from dictAllStyles keys
        For Each styleKey In dictAllStyles.Keys
            tempDict(styleKey) = 1
        Next styleKey

        allGoodStyles = (tempDict.Count = 2) _
                        And tempDict.Exists("TheHeaders") _
                        And tempDict.Exists("TheFooters")

        If allGoodStyles Then
            ts.WriteLine "--- Validated Styles ---"
            ts.WriteLine "Expected Header Style: TheHeaders"
            ts.WriteLine "Expected Footer Style: TheFooters"
        End If
        ts.WriteLine "Style Check: PASS"
        'Debug.Print "Style Check: PASS"
        SummarizeHeaderFooterAuditToFile = totalSections
    Else
        ts.WriteLine "Style Check: FAIL"
        'Debug.Print "Style Check: FAIL"
        SummarizeHeaderFooterAuditToFile = -1
        ts.WriteLine "--- Encountered Styles ---"
        For Each key In dictAllStyles.Keys
            ts.WriteLine "STYLE=" & key & " | LOCATION=" & dictAllStyles(key)
        Next key
        ts.WriteLine "--- Style Mismatches by Section ---"
        For Each key In dictBadHeaderStyles.Keys
            ts.WriteLine "[HEADER] " & key
        Next key
        For Each key In dictBadFooterStyles.Keys
            ts.WriteLine "[FOOTER] " & key
        Next key
    End If

    ts.WriteLine "=== Summary Complete ==="
    ts.Close
    Set ts = Nothing
    Set fs = Nothing
    Set tempDict = Nothing
    Set dictAsciiCount = Nothing
    Set dictAsciiDesc = Nothing
    Set dictAllStyles = Nothing
    Set dictBadHeaderStyles = Nothing
    Set dictBadFooterStyles = Nothing

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.SummarizeHeaderFooterAuditToFile | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "SummarizeHeaderFooterAuditToFile"
    Resume PROC_EXIT
End Function

'==============================================================
' CountAuditStyles_ToFile
' -------------------------------------------------------------
' Purpose : Audits paragraph style usage across all story ranges
'           in the active Word document and outputs a frequency
'           distribution report to an external ASCII text file.
'
' Returns : Long - the number of unique styles detected.
'
' Behavior:
' - Iterates all story ranges (main text, headers, footers, etc.).
' - Counts paragraph occurrences per style using a Scripting.Dictionary.
' - Outputs results as "Style: Count" pairs, plus total paragraph Count.
' - Writes to "\rpt\Style Usage Distribution.txt".
' - Skips UI prompts; uses silent logging for audit pipelines.
'
' Notes   :
' - Respects editorial boundaries by auditing only - no content changes.
' - Compatible with audit-friendly workflows and batch diagnostics.
' - Output is ASCII-only to maximize portability and diff clarity.
' - Assumes the "\rpt\" folder exists; add directory creation if needed.
'
' Author  : Peter
' Last Modified : 20250731
'==============================================================
Private Function CountAuditStyles_ToFile() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim para As Word.Paragraph
    Dim paraStyle As String
    Dim paraCount As Long
    Dim keyCount As Long
    Dim styleDict As Object
    Set styleDict = CreateObject("Scripting.Dictionary")

    ' Build the distribution
    For Each rng In ActiveDocument.StoryRanges
        Do
            For Each para In rng.Paragraphs
                paraStyle = para.Style.NameLocal
                paraCount = paraCount + 1
                If Not styleDict.Exists(paraStyle) Then
                    styleDict.Add paraStyle, 1
                Else
                    styleDict(paraStyle) = styleDict(paraStyle) + 1
                End If
            Next para
            Set rng = rng.NextStoryRange
        Loop Until rng Is Nothing
    Next rng

    Dim fso As Object, outFile As Object, outputPath As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    outputPath = fso.GetParentFolderName(ActiveDocument.FullName) & "\rpt\Style Usage Distribution.txt"
    Set outFile = fso.CreateTextFile(outputPath, True)
    'Debug.Print "outputPath = " & outputPath

    outFile.WriteLine "=== Style Usage Distribution ==="
    Dim key As Variant
    keyCount = 0
    For Each key In styleDict.Keys
        keyCount = keyCount + 1
        'Debug.Print keyCount, key, styleDict(key)
        outFile.WriteLine key & ": " & styleDict(key)
    Next key
    outFile.WriteLine "Total paragraphs (all styles): " & paraCount
    outFile.Close
    Set outFile = Nothing
    Set fso = Nothing

    'Debug.Print "Style usage written to:" & vbCrLf & outputPath
    'MsgBox "Style usage written to:" & vbCrLf & outputPath, vbInformation, "Audit Complete"
    'Debug.Print "keyCount = " & keyCount
    If m_lastHint = "" Then m_lastHint = keyCount & " styles - see rpt\Style Usage Distribution.txt"
    CountAuditStyles_ToFile = keyCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountAuditStyles_ToFile | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountAuditStyles_ToFile"
    Resume PROC_EXIT
End Function

'==============================================================
' CountAuditCharacterStyles_ToFile
' -------------------------------------------------------------
' Purpose : Presence audit of approved character styles. For each
'           name returned by GetApprovedStylesByType(wdStyleTypeCharacter),
'           probes the document with a single bounded Find.Execute
'           and records present/ABSENT to rpt\Character Style Usage.txt.
'
' Returns : Long - Count of approved character styles that are
'           ABSENT from the document (baseline = 0).
'
' Notes   : Earlier draft enumerated every styled run via a Find
'           loop with .Text = "". That degenerates on Bible-scale
'           documents (~31K Verse marker runs) into millions of
'           transient Range allocations and runaway memory. The
'           presence-only form is bounded at one Find per style.
'==============================================================
Private Function CountAuditCharacterStyles_ToFile() As Long
    On Error GoTo PROC_ERR

    Dim s As Word.Style
    Dim findRng As Word.Range
    Dim charStyleNames As Variant
    Dim i As Long
    Dim absent As Long
    Dim line As String

    Dim fso As Object, outFile As Object, outputPath As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    outputPath = fso.GetParentFolderName(ActiveDocument.FullName) & "\rpt\Character Style Usage.txt"
    Set outFile = fso.CreateTextFile(outputPath, True)
    outFile.WriteLine "=== Approved Character Style Presence ==="

    charStyleNames = GetApprovedStylesByType(wdStyleTypeCharacter)
    For i = LBound(charStyleNames) To UBound(charStyleNames)
        Set s = ActiveDocument.Styles(charStyleNames(i))
        Set findRng = ActiveDocument.Content
        With findRng.Find
            .ClearFormatting
            .Style = s
            .Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            If .Execute Then
                line = s.NameLocal & ": present"
            Else
                line = s.NameLocal & ": ABSENT"
                absent = absent + 1
                If m_lastHint = "" Then m_lastHint = "first absent: " & s.NameLocal
            End If
        End With
        outFile.WriteLine line
    Next i

    outFile.WriteLine "Total absent: " & absent
    outFile.Close
    Set outFile = Nothing
    Set fso = Nothing

    If m_lastHint = "" Then m_lastHint = absent & " absent - see rpt\Character Style Usage.txt"
    CountAuditCharacterStyles_ToFile = absent

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountAuditCharacterStyles_ToFile | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountAuditCharacterStyles_ToFile"
    Resume PROC_EXIT
End Function

'==============================================================
' EnsureVerseMarkerCounts  (private; cached for slots 82 + 83)
' -------------------------------------------------------------
' Walks ActiveDocument.Paragraphs once. For every paragraph whose
' style is VerseText, walks leading Words until a Word with style
' "VerseText" (the paragraph default) appears - everything before
' that point is the marker run. Tallies "Verse marker" and
' "Chapter Verse marker" occurrences into module-level counters.
'
' Idempotent within a single class lifetime via m_verseScanDone.
' By design each VerseText paragraph carries both styles on its
' leading marker, so both totals should equal the VerseText
' paragraph Count from test 49 (31,102 in current baseline).
'==============================================================
Private Sub EnsureVerseMarkerCounts()
    On Error GoTo PROC_ERR
    If m_verseScanDone Then Exit Sub

    GetMarkerTotals m_verseMarkerCount, m_chapterVerseMarkerCount

    m_verseScanDone = True
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.EnsureVerseMarkerCounts | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "EnsureVerseMarkerCounts"
End Sub

'==============================================================
' CountVerseMarker  (test slot 82)
' Returns Count of "Verse marker"-styled runs found inside
' VerseText paragraphs. Expected to equal the VerseText
' paragraph Count (31,102) - every VerseText paragraph carries
' a Verse marker by design.
'==============================================================
Private Function CountVerseMarker() As Long
    On Error GoTo PROC_ERR
    EnsureVerseMarkerCounts
    If m_lastHint = "" Then m_lastHint = m_verseMarkerCount & " Verse marker runs in document"
    CountVerseMarker = m_verseMarkerCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountVerseMarker | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountVerseMarker"
End Function

'==============================================================
' CountChapterVerseMarker  (test slot 83)
' Returns Count of "Chapter Verse marker"-styled runs found
' inside VerseText paragraphs. Expected to equal the VerseText
' paragraph Count (31,102) - every VerseText paragraph carries
' a Chapter Verse marker by design.
'==============================================================
Private Function CountChapterVerseMarker() As Long
    On Error GoTo PROC_ERR
    EnsureVerseMarkerCounts
    If m_lastHint = "" Then m_lastHint = m_chapterVerseMarkerCount & " Chapter Verse marker runs in document"
    CountChapterVerseMarker = m_chapterVerseMarkerCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountChapterVerseMarker | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountChapterVerseMarker"
End Function

'==============================================================
' CountMarkerStyleOutsideVerseText  (test slot 87)
' Returns Count of "Chapter Verse marker"/"Verse marker"
' character-styled runs found inside a paragraph NOT styled
' "VerseText". GetMarkerTotals (slots 82/83) only inspects
' VerseText paragraphs, so a marker-styled run mis-parented
' under another paragraph style is invisible to it and to
' ExportDocmVersesToRWBFormat, but is still counted by
' AuditVerseMarkerStructure's character-style-only search -
' the exact gap that produced a real Psalm 4:2 defect (mis-styled
' "Psalms BOOK"), found 2026-09-16. Expected baseline 0.
'==============================================================
Private Function CountMarkerStyleOutsideVerseText() As Long
    On Error GoTo PROC_ERR
    Dim hitCount As Long
    basVerseStructureAudit.FindMarkerStyleOutsideVerseText hitCount, True
    If m_lastHint = "" Then m_lastHint = hitCount & _
        " marker-styled run(s) found outside VerseText paragraphs - see rpt\MarkerStyleOutsideVerseText.txt"
    CountMarkerStyleOutsideVerseText = hitCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountMarkerStyleOutsideVerseText | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountMarkerStyleOutsideVerseText"
End Function

'==============================================================
' CountHeaderFooterStyleViolations  (test slot 84)
' Returns the Count of header/footer paragraphs NOT on the approved
' style (header <> "TheHeaders" OR footer <> "TheFooters"), across
' every header/footer story including orphaned first-page/even-page
' stories. Backs into basVerseStructureAudit.GetHeaderFooterStyleTotals
' (StoryRanges/NextStoryRange walk, same basis as the Style Usage
' Distribution). Expected baseline 0.
'
' Activated 2026-06-01 after the front-matter orphans were remediated
' and the live audit reconciled with the distribution at 0 violations
' (Headers 136 / Footers 4). See rvw/Code_review 2026-05-28.md.
'==============================================================
Private Function CountHeaderFooterStyleViolations() As Long
    On Error GoTo PROC_ERR
    Dim hP As Long, hV As Long, fP As Long, fV As Long
    GetHeaderFooterStyleTotals hP, hV, fP, fV
    If m_lastHint = "" Then m_lastHint = _
        "header viol=" & hV & " footer viol=" & fV & _
        " - see rpt\HeaderFooterStyleAudit.txt"
    CountHeaderFooterStyleViolations = hV + fV
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountHeaderFooterStyleViolations | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountHeaderFooterStyleViolations"
End Function

Private Function AuditLiberationSansNarrowStyleDetails() As Long
    On Error GoTo PROC_ERR

    Dim s As Word.Style
    Dim logBuffer As String
    Dim fName As String, fSize As Variant, pStyleType As String
    Dim styleCount As Long

    logBuffer = "=== Liberation Sans Narrow Style Definitions ===" & vbCrLf

    For Each s In ActiveDocument.Styles
        ' Read fresh for every style (2026-12-26): a failed read used to leave the previous style's font name in fName, and the
        ' old On Error GoTo 0 at the loop end switched PROC_ERR off for the whole function. "" or Empty when a read fails.
        fName = FontNameOf(s)
        fSize = FontSizeOf(s)
        If fName = "Liberation Sans Narrow" Then
            styleCount = styleCount + 1
            Select Case s.Type
                Case wdStyleTypeParagraph: pStyleType = "Paragraph"
                Case wdStyleTypeCharacter: pStyleType = "Character"
                Case wdStyleTypeTable: pStyleType = "Table"
                Case wdStyleTypeList: pStyleType = "List"
                Case Else: pStyleType = "Other"
            End Select
            logBuffer = logBuffer & _
                "- Style: '" & s.NameLocal & "' | Type: " & pStyleType & _
                " | Font Size: " & fSize & vbCrLf
        End If
    Next s

    'logBuffer = logBuffer & vbCrLf & "Total styles using Liberation Sans Narrow: " & styleCount
    'Debug.Print logBuffer
    'MsgBox "Style details printed. See Immediate Window.", vbInformation
    AuditLiberationSansNarrowStyleDetails = styleCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.AuditLiberationSansNarrowStyleDetails | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "AuditLiberationSansNarrowStyleDetails"
    Resume PROC_EXIT
End Function

Private Function CountTabOnlyParagraphs(areaType As String) As Long
    On Error GoTo PROC_ERR

    Dim sec As Word.Section
    Dim hdrFtr As HeaderFooter
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim paraText As String

    Dim targetType As WdHeaderFooterIndex
    Select Case LCase(areaType)
        Case "header": targetType = wdHeaderFooterPrimary
        Case "footer": targetType = wdHeaderFooterPrimary
        Case Else
            Debug.Print "Invalid parameter. Use 'Header' or 'Footer'."
            Exit Function
    End Select

    For Each sec In ActiveDocument.Sections
        If LCase(areaType) = "header" Then
            Set hdrFtr = sec.Headers(targetType)
        Else
            Set hdrFtr = sec.Footers(targetType)
        End If

        If hdrFtr.Exists Then
            For Each para In hdrFtr.Range.Paragraphs

                ' No para.Range.Select here (removed 2026-10-17): the test only reads text, and
                ' selecting a footer paragraph left Word in Draft view with the selection in the
                ' last footer (Section 141) for every later test, which made style reads 2.5x slower
                ' from Test 47 on (see the TestLaps.txt canary, review section 28).

                paraText = Replace(para.Range.Text, vbCr, "")
                paraText = Replace(paraText, vbLf, "")
                paraText = Trim(paraText)

                If paraText = vbTab Then
                    Count = Count + 1
                    If m_lastHint = "" Then _
                        m_lastHint = areaType & " Section " & sec.index
                End If
            Next para
        End If
    Next sec

    CountTabOnlyParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountTabOnlyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountTabOnlyParagraphs"
    Resume PROC_EXIT
End Function

'=========================================================================
' AuditNonPaletteStyleColors  (Public; wired at slot 44)
' Two-tier colour discipline (see EDSG/01-styles.md):
'   Tier 1 - default-text intent : Font.Color = wdColorAutomatic
'   Tier 2 - deliberate colour   : Font.Color = a palette-registered value
'
' Five-bucket classification:
'   1. Tier 1   - Font.Color = wdColorAutomatic
'   2. Tier 2   - Font.Color in palette (NameFromColor returns non-empty)
'   3. Theme    - Font.ObjectThemeColor <> wdThemeColorNone. Office theme
'                 colour reference. Reported separately - banned by the
'                 rule but not the same as a hand-typed off-palette
'                 anomaly.
'   4. Anomaly  - none of the above. The actual editorial concern: a
'                 hand-typed off-palette RGB value. Return-value
'                 contribution.
'   5. Skipped  - Table or List style (Font.Color not meaningful),
'                 Font.Color read errored, or built-in style when
'                 IncludeBuiltIn is False.
'
' Return value = Anomaly Count only (the editorial-discipline assertion).
'
' Optional IncludeBuiltIn (default False): skip Word built-in styles.
' Pass True for a one-off diagnostic that covers everything.
'
' Public so the Immediate-window stub in basStyleInspector can delegate
' in. Canonical body lives here per the class-encapsulation rule
' (EDSG/12-module-vs-class.md).
'=========================================================================
Public Function AuditNonPaletteStyleColors( _
        Optional ByVal IncludeBuiltIn As Boolean = False) As Long
    Const WD_THEME_NONE As Long = -1   ' wdThemeColorNone
    Dim oDoc        As Word.Document
    Dim oStyle      As Word.Style
    Dim c           As Long
    Dim themeIdx    As Long
    Dim paletteName As String
    Dim styleType   As Long
    Dim okColor     As Boolean
    Dim okTheme     As Boolean
    Dim isBuiltIn   As Boolean
    Dim total       As Long
    Dim autoN       As Long
    Dim paletteN    As Long
    Dim themeN      As Long
    Dim anomalyN    As Long
    Dim skippedN    As Long
    Dim biSkippedN  As Long

    Set oDoc = ActiveDocument
    Debug.Print "AuditNonPaletteStyleColors: classifying Font.Color across all styles" & _
                IIf(IncludeBuiltIn, " (including built-ins)", " (custom + linked only)") & "..."
    Debug.Print "Tier 1=Automatic OK; Tier 2=Palette OK; Theme=banned-but-built-in; Anomaly=hand-typed off-palette."

    For Each oStyle In oDoc.Styles
        styleType = oStyle.Type
        If styleType = wdStyleTypeTable Or styleType = wdStyleTypeList Then
            skippedN = skippedN + 1
        Else
            On Error Resume Next
            isBuiltIn = False
            isBuiltIn = oStyle.BuiltIn
            On Error GoTo 0

            If isBuiltIn And Not IncludeBuiltIn Then
                biSkippedN = biSkippedN + 1
            Else
                c = 0
                okColor = False
                themeIdx = WD_THEME_NONE
                okTheme = False
                On Error Resume Next
                c = oStyle.Font.Color
                okColor = (Err.Number = 0)
                Err.Clear
                ' Theme colour lives on Font.TextColor.ObjectThemeColor in
                ' Word's modern object model. The direct Font.ObjectThemeColor
                ' is not a member.
                themeIdx = oStyle.Font.TextColor.ObjectThemeColor
                okTheme = (Err.Number = 0)
                On Error GoTo 0

                If Not okColor Then
                    skippedN = skippedN + 1
                Else
                    total = total + 1
                    If okTheme And themeIdx <> WD_THEME_NONE Then
                        themeN = themeN + 1
                        Debug.Print "  THEME    style=[" & oStyle.NameLocal & "]" & _
                                    "  type=[" & StyleTypeName(styleType) & "]" & _
                                    "  builtin=" & isBuiltIn & _
                                    "  ObjectThemeColor=" & themeIdx & _
                                    "  Font.Color=" & c & _
                                    "  InUse=" & oStyle.InUse
                    ElseIf c = wdColorAutomatic Then
                        autoN = autoN + 1
                    Else
                        paletteName = NameFromColor(c)
                        If Len(paletteName) > 0 Then
                            paletteN = paletteN + 1
                        Else
                            anomalyN = anomalyN + 1
                            Debug.Print "  ANOMALY  style=[" & oStyle.NameLocal & "]" & _
                                        "  type=[" & StyleTypeName(styleType) & "]" & _
                                        "  builtin=" & isBuiltIn & _
                                        "  Font.Color=" & c & _
                                        ColorDisplay(c) & _
                                        "  InUse=" & oStyle.InUse
                        End If
                    End If
                End If
            End If
        End If
    Next oStyle

    Debug.Print "---"
    Debug.Print "AuditNonPaletteStyleColors summary: " & total & " styles classified."
    Debug.Print "  Tier 1 - Automatic (default text):    " & autoN
    Debug.Print "  Tier 2 - Palette (deliberate colour): " & paletteN
    Debug.Print "  Theme  (Office theme colour, banned): " & themeN
    Debug.Print "  Anomaly (hand-typed off-palette):     " & anomalyN & " <- return value"
    Debug.Print "  Skipped (Table/List/error):           " & skippedN
    Debug.Print "  BuiltIn skipped:                      " & biSkippedN
    AuditNonPaletteStyleColors = anomalyN
End Function

' Private helper for AuditNonPaletteStyleColors. Format Font.Color
' for readable output. When value is outside the [0, 0xFFFFFF] RGB
' range it is a sentinel or theme reference, not a real colour -
' label it as such rather than byte-decomposing the low bits.
Private Function ColorDisplay(ByVal c As Long) As String
    If c >= 0 And c <= &HFFFFFF Then
        ColorDisplay = " " & LongToHex(c)
    Else
        ColorDisplay = " (sentinel/theme-encoded)"
    End If
End Function

'=========================================================================
' AuditBookHyperlinkStyling  (Public; wired at slot 46)
' Verify every BookHyperlink-styled run in the document carries the
' expected character properties. Walks all primary StoryRanges and
' Finds runs by character style "BookHyperlink".
'
' For each match, verify:
'   - Font.Name      = "Carlito"
'   - Font.Size      = 9
'   - Font.Color     = ColorFromName("DarkBlue")  (= 8388608 = #000080)
'   - Font.Underline = wdUnderlineSingle
'
' Anomalies are reported per-property: each mismatched property shows
' in the output. Expected 0 after LockBookHyperlinks runs.
'
' BookHyperlink replaced the built-in Hyperlink style as the Doc's
' one-form hyperlink target. The built-in inherits font/size from
' paragraph context and so cannot be enforced uniformly; the custom
' style pins all four properties explicitly. See EDSG/01-styles.md
' "Companion rule: no clickable hyperlinks anywhere" for the rule.
'
' Public so the Immediate-window stub in basStyleInspector can
' delegate in: ?AuditBookHyperlinkStyling resolves via the stub.
' Canonical body lives here per the class-encapsulation rule
' (EDSG/12-module-vs-class.md).
'=========================================================================
Public Function AuditBookHyperlinkStyling() As Long
    Const EXPECTED_STYLE As String = "BookHyperlink"
    Const EXPECTED_FONT  As String = "Carlito"
    Const EXPECTED_SIZE  As Single = 9
    Const MAX_SNIP       As Long = 40
    Dim oDoc       As Word.Document
    Dim story      As Word.Range
    Dim probe      As Word.Range
    Dim runColor   As Long
    Dim runUL      As Long
    Dim runFont    As String
    Dim runSize    As Single
    Dim expected   As Long
    Dim pageNum    As Long
    Dim anomalies  As Long
    Dim total      As Long
    Dim snip       As String
    Dim storyName  As String
    Dim mismatch   As String

    Set oDoc = ActiveDocument
    expected = ColorFromName("DarkBlue")

    Debug.Print "AuditBookHyperlinkStyling: scanning all stories for """ & _
                EXPECTED_STYLE & """-styled runs; expecting font=" & EXPECTED_FONT & _
                " " & EXPECTED_SIZE & "pt + color=" & expected & " " & LongToHex(expected) & _
                " + underline single..."

    For Each story In oDoc.StoryRanges
        Set probe = story.Duplicate
        With probe.Find
            .ClearFormatting
            .Text = ""
            .Style = oDoc.Styles(EXPECTED_STYLE)
            .Forward = True
            .Wrap = wdFindStop
            .Format = True
            .MatchWildcards = False
        End With
        Do While probe.Find.Execute
            total = total + 1
            runColor = probe.Font.Color
            runUL = probe.Font.Underline
            runFont = probe.Font.Name
            runSize = probe.Font.Size

            mismatch = ""
            If runFont <> EXPECTED_FONT Then mismatch = mismatch & " font=[" & runFont & "]"
            If runSize <> EXPECTED_SIZE Then mismatch = mismatch & " size=" & runSize
            If runColor <> expected Then mismatch = mismatch & " color=" & runColor & " " & LongToHex(runColor)
            If runUL <> wdUnderlineSingle Then mismatch = mismatch & " underline=" & runUL

            If Len(mismatch) > 0 Then
                anomalies = anomalies + 1
                pageNum = PageNumberOf(probe)
                snip = probe.Text
                If Len(snip) > MAX_SNIP Then snip = Left$(snip, MAX_SNIP) & " ..."
                snip = Replace(Replace(snip, vbCr, " | "), vbLf, " | ")
                storyName = "StoryType=" & story.StoryType
                Debug.Print "  ANOMALY " & storyName & _
                            "  page=" & pageNum & _
                            "  mismatch:" & mismatch & _
                            "  text=[" & snip & "]"
            End If
            probe.Collapse wdCollapseEnd
        Loop
    Next story

    Debug.Print "AuditBookHyperlinkStyling: " & total & " " & EXPECTED_STYLE & _
                "-styled run(s) checked, " & anomalies & " anomaly/anomalies."
    AuditBookHyperlinkStyling = anomalies
End Function

'=========================================================================
' CountBuiltInHyperlinkStyleRuns  (Public; wired at slot 89)
' Counts every run anywhere in the document still styled with Word's
' built-in "Hyperlink" character style, regardless of whether it still
' carries an active (clickable) Hyperlink object. Walks all StoryRanges
' and Finds runs by character style "Hyperlink", same technique as
' LockBookHyperlinks' step 1 (basTEST_aeBibleTools.bas) and this class's
' own AuditBookHyperlinkStyling above.
'
' Added 2026-09-21 alongside LockBookHyperlinks' fullSweep parameter:
' that Sub's step 1 (migrate built-in Hyperlink-styled runs to
' BookHyperlink) became fullSweep-only, opt-in, to keep the
' Document_BeforeSave auto-save path fast (steps 1/3's full-document
' Find-by-style scans were the confirmed cause of a >1 minute save delay
' on this ~34,000-paragraph document). Before this test existed, that
' change would have created a genuine blind spot: neither
' CountActiveHyperlinks (slot 17, only checks the Hyperlinks collection,
' not character style) nor CountUnapprovedVisibleStyles (slot 45, only
' checks style DEFINITION visibility in the Styles gallery, not actual
' per-run text usage) would ever flag a run still carrying the built-in
' "Hyperlink" style with no active link object (e.g. one Word's own
' right-click "Remove Hyperlink" touched without anyone fixing the
' character style). This test closes that gap - expected 0 keeps
' RUN_THE_TESTS as the acceptance gate for style drift Step 1 used to
' silently fix, now that fixing it is manual-only
' (LockBookHyperlinks fullSweep:=True). See EDSG/01-styles.md's
' "Automatic enforcement" section for the full research writeup.
'=========================================================================
Public Function CountBuiltInHyperlinkStyleRuns() As Long
    Const BUILTIN_STYLE As String = "Hyperlink"
    Dim oDoc  As Word.Document
    Dim story As Word.Range
    Dim probe As Word.Range
    Dim total As Long

    Set oDoc = ActiveDocument

    For Each story In oDoc.StoryRanges
        Set probe = story.Duplicate
        With probe.Find
            .ClearFormatting
            .Text = ""
            .Style = oDoc.Styles(BUILTIN_STYLE)
            .Forward = True
            .Wrap = wdFindStop
            .Format = True
            .MatchWildcards = False
        End With
        Do While probe.Find.Execute
            total = total + 1
            probe.Collapse wdCollapseEnd
        Loop
    Next story

    Debug.Print "CountBuiltInHyperlinkStyleRuns: " & total & " run(s) still styled """ & _
                BUILTIN_STYLE & """ - run LockBookHyperlinks fullSweep:=True to migrate."
    CountBuiltInHyperlinkStyleRuns = total
End Function

'=========================================================================
' CountUnapprovedVisibleStyles  (Private; wired at slot 45)
' Walks ActiveDocument.Styles (paragraph + character + linked; skips
' wdStyleTypeTable and wdStyleTypeList) and counts styles that are
' visible-and-unapproved.
'
' Compliant if either:
'   - NameLocal is in the approved-styles SSOT
'     (basTEST_aeBibleConfig.GetApprovedStyles), or
'   - "properly hidden": Priority = 99 AND QuickStyle = False AND
'     UnhideWhenUsed = False. Applies regardless of BuiltIn.
'
' Returns Long Count of violations (expected 0 after a clean
' HideUnapprovedBuiltInStyles run). On violations > 0, prints the
' offending NameLocal list to Immediate; silent when 0.
'=========================================================================
Private Function CountUnapprovedVisibleStyles() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim approvedDict As Object
    Dim i As Long
    approved = GetApprovedStyles()
    Set approvedDict = CreateObject("Scripting.Dictionary")
    approvedDict.CompareMode = 1 ' TextCompare
    For i = LBound(approved) To UBound(approved)
        If Not approvedDict.Exists(CStr(approved(i))) Then
            approvedDict.Add CStr(approved(i)), True
        End If
    Next i

    Dim s As Word.Style
    Dim styleType As Long
    Dim violations As Long
    Dim hidden As Boolean
    Dim violationList As String
    violations = 0

    For Each s In ActiveDocument.Styles
        styleType = s.Type
        If styleType <> wdStyleTypeTable And styleType <> wdStyleTypeList Then
            If Not approvedDict.Exists(s.NameLocal) Then
                hidden = (s.Priority = 99) And (s.QuickStyle = False) And (s.UnhideWhenUsed = False)
                If Not hidden Then
                    violations = violations + 1
                    violationList = violationList & "  - " & s.NameLocal & vbCrLf
                End If
            End If
        End If
    Next s

    If violations > 0 Then
        Debug.Print "CountUnapprovedVisibleStyles: " & violations & " violation(s) -"
        Debug.Print violationList;
    End If

    CountUnapprovedVisibleStyles = violations

PROC_EXIT:
    Set approvedDict = Nothing
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountUnapprovedVisibleStyles | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountUnapprovedVisibleStyles"
    CountUnapprovedVisibleStyles = -1
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: IsWordResetOnLoadStyle
'
' True for the approved style(s) whose UnhideWhenUsed / Priority Word resets to
' its own defaults every time a document is loaded, so no document can persist
' them: "Default Paragraph Font" (Priority 2, UnhideWhenUsed True after any open;
' proven live 2026-10-15, rvw/Bug_rwb_export_default_paragraph_font_2026-10-15.md).
' Tests 77 and 78 skip it. Before 2026-10-15 they passed only in the session in
' which WordEditingConfig had just run. The approved list and its priorities are
' unchanged (the style keeps its position, 34). Mirrored in the JS port:
' auditApprovedStylesDetailedLive (aeBibleAddin taskpane/src/audit-scanner-styles.ts).
'=========================================================================
Private Function IsWordResetOnLoadStyle(ByVal StyleName As String) As Boolean
    IsWordResetOnLoadStyle = (StrComp(StyleName, "Default Paragraph Font", vbTextCompare) = 0)
End Function

'=========================================================================
' Function: CountApprovedStylesInGallery  (Test 5)
'
' Walks the approved-styles SSOT (GetApprovedStyles) and counts any
' style currently exposed in the Styles ribbon gallery
' (QuickStyle = True). Editorial policy: approved styles are applied
' deliberately per the style guide, not picked from the gallery, so
' the gallery should be empty of approved styles. Built-ins are
' separately governed by HideUnapprovedBuiltInStyles.
'
' Returns Long Count of violations (expected 0). On violations > 0,
' prints the offending NameLocal list to Immediate; silent when 0.
' Approved names not present in the document are skipped silently.
'=========================================================================
Private Function CountApprovedStylesInGallery() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim i As Long
    Dim s As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    violations = 0

    For i = LBound(approved) To UBound(approved)
        Set s = Nothing
        Set s = FindStyle(ActiveDocument, CStr(approved(i)))
        If Not s Is Nothing Then
            If s.QuickStyle Then
                violations = violations + 1
                violationList = violationList & "  - " & s.NameLocal & vbCrLf
            End If
        End If
    Next i

    If violations > 0 Then
        Debug.Print "CountApprovedStylesInGallery: " & violations & " violation(s) -"
        Debug.Print violationList;
    End If

    CountApprovedStylesInGallery = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountApprovedStylesInGallery | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountApprovedStylesInGallery"
    CountApprovedStylesInGallery = -1
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountApprovedStylesWithListParagraphRisk  (Test 75)
'
' Audits the universal QA-checklist rule that protects the document
' from Word's List Paragraph numbering-engine hang
' (EDSG/10-list-paragraph-bug.md). For every paragraph style in the
' approved-styles SSOT (GetApprovedStyles), asserts:
'
'   .BaseStyle = "" (no inheritance from List Paragraph or anything else)
'   no ListTemplate level links to this style (read via the
'     ActiveDocument.ListTemplates -> ListLevels -> LinkedStyle graph,
'     since Style.LinkToListTemplate is write-only and not directly
'     readable)
'
' Both must hold to keep the style outside the list-engine recompute
' graph that triggers the hang in long documents.
'
' Character styles are skipped (they legitimately base on
' "Default Paragraph Font"; the LP-bug rule applies to paragraph
' styles only). Approved names not present in the document are
' skipped silently (existence is Test 45's concern).
'
' Returns Long Count of property violations (so two failures on the
' same style Count as 2). Expected = 0. On violations > 0, prints the
' offending style + property list to Immediate; silent when 0.
' First violation populates m_lastHint for FAIL-report visibility.
'=========================================================================
Private Function CountApprovedStylesWithListParagraphRisk() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim i As Long
    Dim s As Word.Style
    Dim violations As Long
    Dim violationList As String
    Dim baseStr As String
    Dim lt As Word.ListTemplate
    Dim lvl As Word.ListLevel
    Dim linkedStyles As Object
    Dim lsName As String

    ' Pre-build a dictionary of style names referenced by any list level's
    ' LinkedStyle, across all of ActiveDocument.ListTemplates. This is the
    ' read-side equivalent of asking "does any list template attach to this
    ' style?" - the write-side API Style.LinkToListTemplate cannot be read
    ' back directly.
    Set linkedStyles = CreateObject("Scripting.Dictionary")
    linkedStyles.CompareMode = 1 ' TextCompare
    For Each lt In ActiveDocument.ListTemplates
        For Each lvl In lt.ListLevels
            lsName = ""
            On Error Resume Next
            lsName = lvl.LinkedStyle
            On Error GoTo PROC_ERR
            If Len(lsName) > 0 Then
                If Not linkedStyles.Exists(lsName) Then
                    linkedStyles.Add lsName, True
                End If
            End If
        Next lvl
    Next lt

    approved = GetApprovedStyles()
    violations = 0

    For i = LBound(approved) To UBound(approved)
        Set s = Nothing
        Set s = FindStyle(ActiveDocument, CStr(approved(i)))
        If Not s Is Nothing Then
            If s.Type = wdStyleTypeParagraph Then
                baseStr = StyleBaseName(s)
                If Len(baseStr) > 0 Then
                    violations = violations + 1
                    violationList = violationList & "  - " & s.NameLocal & " : BaseStyle='" & baseStr & "'" & vbCrLf
                    If m_lastHint = "" Then _
                        m_lastHint = s.NameLocal & " : BaseStyle='" & baseStr & "'"
                End If
                If linkedStyles.Exists(s.NameLocal) Then
                    violations = violations + 1
                    violationList = violationList & "  - " & s.NameLocal & " : linked from a ListTemplate level" & vbCrLf
                    If m_lastHint = "" Then _
                        m_lastHint = s.NameLocal & " : linked from a ListTemplate level"
                End If
            End If
        End If
    Next i

    If violations > 0 Then
        Debug.Print "CountApprovedStylesWithListParagraphRisk: " & violations & " violation(s) -"
        Debug.Print violationList;
    End If

    CountApprovedStylesWithListParagraphRisk = violations

PROC_EXIT:
    Set linkedStyles = Nothing
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountApprovedStylesWithListParagraphRisk | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountApprovedStylesWithListParagraphRisk"
    CountApprovedStylesWithListParagraphRisk = -1
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountApprovedStylesWithAutoUpdateOn  (Test 76)
'
' Audits the QA-checklist rule `AutomaticallyUpdate = False` on every
' approved paragraph style. When AutomaticallyUpdate is True, Word
' silently rewrites the style's definition each time a user modifies
' a paragraph that uses it - which means editorial mistakes propagate
' into the style and spread to every other paragraph using that style.
' That's the opposite of the discipline the approved-styles SSOT is
' supposed to enforce.
'
' Character styles are skipped (AutomaticallyUpdate is a paragraph-
' style property in Word's object model). Approved names not present
' in the document are skipped silently (existence is Test 45's
' concern).
'
' Returns Long Count of violations. Expected = 0. On violations > 0,
' prints the offending style names to Immediate; silent when 0.
' First violation populates m_lastHint.
'=========================================================================
Private Function CountApprovedStylesWithAutoUpdateOn() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim i As Long
    Dim s As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    violations = 0

    For i = LBound(approved) To UBound(approved)
        Set s = Nothing
        Set s = FindStyle(ActiveDocument, CStr(approved(i)))
        If Not s Is Nothing Then
            If s.Type = wdStyleTypeParagraph Then
                If s.AutomaticallyUpdate Then
                    violations = violations + 1
                    violationList = violationList & "  - " & s.NameLocal & vbCrLf
                    If m_lastHint = "" Then _
                        m_lastHint = s.NameLocal & " : AutomaticallyUpdate=True"
                End If
            End If
        End If
    Next i

    If violations > 0 Then
        Debug.Print "CountApprovedStylesWithAutoUpdateOn: " & violations & " violation(s) -"
        Debug.Print violationList;
    End If

    CountApprovedStylesWithAutoUpdateOn = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountApprovedStylesWithAutoUpdateOn | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountApprovedStylesWithAutoUpdateOn"
    CountApprovedStylesWithAutoUpdateOn = -1
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountApprovedStylesWithUnhideWhenUsedOn  (Test 77)
'
' Audits `UnhideWhenUsed = False` on the approved-styles cohort.
' Test 45 (CountUnapprovedVisibleStyles) covers the same property for
' the NON-approved cohort via the "properly hidden" predicate; this
' test closes the symmetric gap on the approved cohort.
'
' Failure mode: when UnhideWhenUsed is True, Word re-surfaces the
' style in the Styles gallery the moment any run touches it - including
' paste operations. That's the exact silent re-surface that put
' built-in `Hyperlink` back in the gallery before the 2026-05-15
' BookHyperlink refactor.
'
' Walks GetApprovedStyles(); checks both paragraph AND character styles
' (UnhideWhenUsed applies to both in Word's object model). Approved
' names not present in the document are skipped silently.
'
' Returns Long Count of violations. Expected = 0. On violations > 0,
' prints the offending style names to Immediate; silent when 0.
' First violation populates m_lastHint.
'=========================================================================
Private Function CountApprovedStylesWithUnhideWhenUsedOn() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim i As Long
    Dim s As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    violations = 0

    For i = LBound(approved) To UBound(approved)
        Set s = Nothing
        ' Word re-applies its defaults to this style on every load, so it cannot be checked (see IsWordResetOnLoadStyle).
        If Not IsWordResetOnLoadStyle(CStr(approved(i))) Then
            Set s = FindStyle(ActiveDocument, CStr(approved(i)))
        End If
        If Not s Is Nothing Then
            If s.UnhideWhenUsed Then
                violations = violations + 1
                violationList = violationList & "  - " & s.NameLocal & vbCrLf
                If m_lastHint = "" Then _
                    m_lastHint = s.NameLocal & " : UnhideWhenUsed=True - run WordEditingConfig, save, re-run"
            End If
        End If
    Next i

    If violations > 0 Then
        Debug.Print "CountApprovedStylesWithUnhideWhenUsedOn: " & violations & " violation(s) -"
        Debug.Print violationList;
    End If

    CountApprovedStylesWithUnhideWhenUsedOn = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountApprovedStylesWithUnhideWhenUsedOn | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountApprovedStylesWithUnhideWhenUsedOn"
    CountApprovedStylesWithUnhideWhenUsedOn = -1
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountApprovedStylesWithWrongPriority  (Test 78)
'
' Audits Priority drift on the approved cohort. PromoteApprovedStyles
' assigns each approved style a Priority equal to its 1-based position
' in GetApprovedStyles(), and the hide-sweep separately drives all
' non-approved styles to Priority = 99. Nothing currently verifies
' that the approved assignments survive between PromoteApprovedStyles
' runs - a user dragging styles in the gallery, a
' CopyStylesFromTemplate import, or paste-from-elsewhere can reorder
' silently.
'
' Walks GetApprovedStyles(); for each existing style, asserts
' s.Priority equals its expected position (i + 1 with 0-based
' approved array, or LBound-based offset). Approved names not present
' in the document are skipped silently.
'
' Returns Long Count of violations. Expected = 0. On violations > 0,
' prints the offending style + actual/expected priority to Immediate.
' First violation populates m_lastHint.
'=========================================================================
Private Function CountApprovedStylesWithWrongPriority() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim i As Long
    Dim expectedPriority As Long
    Dim s As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    violations = 0

    For i = LBound(approved) To UBound(approved)
        expectedPriority = i - LBound(approved) + 1
        Set s = Nothing
        ' Word re-applies its defaults to this style on every load, so it cannot be checked (see IsWordResetOnLoadStyle).
        If Not IsWordResetOnLoadStyle(CStr(approved(i))) Then
            Set s = FindStyle(ActiveDocument, CStr(approved(i)))
        End If
        If Not s Is Nothing Then
            If s.Priority <> expectedPriority Then
                violations = violations + 1
                violationList = violationList & "  - " & s.NameLocal & _
                    " : expected Priority=" & expectedPriority & _
                    " got " & s.Priority & vbCrLf
                If m_lastHint = "" Then _
                    m_lastHint = s.NameLocal & " : Priority " & s.Priority & " (expected " & expectedPriority & ") - run WordEditingConfig, save, re-run"
            End If
        End If
    Next i

    If violations > 0 Then
        Debug.Print "CountApprovedStylesWithWrongPriority: " & violations & " violation(s) -"
        Debug.Print violationList;
    End If

    CountApprovedStylesWithWrongPriority = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountApprovedStylesWithWrongPriority | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountApprovedStylesWithWrongPriority"
    CountApprovedStylesWithWrongPriority = -1
    Resume PROC_EXIT
End Function

Private Function TestSlotAvailable() As Long
    On Error GoTo PROC_ERR

    TestSlotAvailable = -1

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.TestSlotAvailable | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "TestSlotAvailable"
    Resume PROC_EXIT
End Function

Private Function CountParagraphMarksWithDarkRedFormatting()
    On Error GoTo PROC_ERR

    Dim p As Word.Paragraph
    Dim Count As Long
    Count = 0
    For Each p In ActiveDocument.Paragraphs
        With p.Range.Characters.Last.Font
            If .Color = wdColorDarkRed Then
                Count = Count + 1
            End If
        End With
    Next p
    'Debug.Print "Count = " & Count
    CountParagraphMarksWithDarkRedFormatting = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in CountParagraphMarksWithDarkRedFormatting | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountParagraphMarksWithDarkRedFormatting"
    Resume PROC_EXIT
End Function

' Test 88. Thin wrapper delegating to basBiblePalette.AuditColorConstants,
' which already owns the RGB/hex named-color SSOT for this project (see
' rvw/Plan_vba_color_constants_for_js_port_2026-09-19.md). Kept in the
' class only so it can be dispatched like every other numbered test.
Private Function AuditColorConstants() As Long
    AuditColorConstants = basBiblePalette.AuditColorConstants()
End Function

Private Function CountBoldFootnotesWordLevel()
    On Error GoTo PROC_ERR

    Dim ft As footnote
    Dim aword As Word.Range
    Dim boldCount As Long
    Dim hasBold As Boolean

    For Each ft In ActiveDocument.Footnotes
        hasBold = False

        If ft.Range.Style = "Footnote Text" Then
            For Each aword In ft.Range.words
                If aword.Font.Bold = True Then
                    boldCount = boldCount + 1
                    hasBold = True
                    Exit For
                End If
            Next aword
        End If
    Next ft

    If boldCount > 0 Then
        Debug.Print boldCount & " footnotes contain bold words in 'Footnote Text' style."
        Stop
    Else
        'MsgBox "No bold words found in 'Footnote Text' footnotes.", vbInformation
        CountBoldFootnotesWordLevel = 0
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountBoldFootnotesWordLevel | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountBoldFootnotesWordLevel"
    Resume PROC_EXIT
End Function

Private Function Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed()
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim totalCount As Long
    Dim foundFirst As Boolean
    Dim docRange As Word.Range

    Set docRange = ActiveDocument.Content
    totalCount = 0
    foundFirst = False

    Set rng = docRange.Duplicate

    With rng.Find
        .ClearFormatting
        .Style = ActiveDocument.Styles("Words of Jesus")
        .Font.Name = "Arial Black"
        .Font.Size = 8
        .Font.Color = wdColorDarkRed
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True

        Do While .Execute
            If rng.Characters(1).Style <> "EmphasisRed" Then
                totalCount = totalCount + 1

                If Not foundFirst Then
                    rng.Select
                    foundFirst = True
                End If
            End If
            rng.Collapse wdCollapseEnd
        Loop
    End With

    If foundFirst Then
        Debug.Print "First match selected. Total matches (excluding EmphasisRed): " & totalCount
        Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed = totalCount
    Else
        'MsgBox "No matching text found (excluding EmphasisRed or wrong color).", vbExclamation
        'Debug.Print "NotEmphasisRed totalCount = " & totalCount
        Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed = totalCount
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed"
    Resume PROC_EXIT
End Function

Private Function CountParagraphMarks_ArialBlackDarkRed() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim paraRange As Word.Range
    Dim totalCount As Long
    Dim foundFirst As Boolean
    Dim fontColor As WdColor

    totalCount = 0
    foundFirst = False

    For Each para In ActiveDocument.Paragraphs
        Set paraRange = para.Range
        paraRange.Start = paraRange.End - 1  ' Isolate the paragraph mark

        With paraRange.Font
            fontColor = .Color
            If .Name = "Arial Black" And _
               .Size = 8 And _
               (fontColor = wdColorDarkRed) Then

                totalCount = totalCount + 1
                If Not foundFirst Then
                    paraRange.Select
                    foundFirst = True
                    Stop
                End If
            End If
        End With
    Next para

    'MsgBox "Total matching paragraph marks: " & totalCount, vbInformation
    'Debug.Print "totalCount = " & totalCount
    CountParagraphMarks_ArialBlackDarkRed = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountParagraphMarks_ArialBlackDarkRed | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountParagraphMarks_ArialBlackDarkRed"
    Resume PROC_EXIT
End Function

Private Function CountParagraphMarks_ArialBlack() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim paraRange As Word.Range
    Dim totalCount As Long
    Dim foundFirst As Boolean
    Dim fontColor As WdColor

    totalCount = 0
    foundFirst = False

    For Each para In ActiveDocument.Paragraphs
        Set paraRange = para.Range
        paraRange.Start = paraRange.End - 1  ' Isolate the paragraph mark

        With paraRange.Font
            fontColor = .Color
            If .Name = "Arial Black" And _
               .Size = 8 And _
               (fontColor = wdColorAutomatic Or fontColor = wdColorBlack) Then

                totalCount = totalCount + 1
                If Not foundFirst Then
                    paraRange.Select
                    foundFirst = True
                    'Stop
                End If
            End If
        End With
    Next para

    'MsgBox "Total matching paragraph marks: " & totalCount, vbInformation
    'Debug.Print "totalCount = " & totalCount
    CountParagraphMarks_ArialBlack = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountParagraphMarks_ArialBlack | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountParagraphMarks_ArialBlack"
    Resume PROC_EXIT
End Function

Private Function CountEmptyParagraphs() As Long
    On Error GoTo PROC_ERR

    ' "Empty" here = paragraph range text is exactly Chr(13) (the pilcrow),
    ' length = 1. This is a baseline-style test (expected > 0), so a single
    ' first-hit hint is not diagnostic. Instead, emit one row per occurrence
    ' to rpt\EmptyParagraphs.txt (overwrite each run) so the operator can
    ' git-diff the file to find the new entry when the Count drifts.
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim idx As Long
    Dim prevText As String
    Dim folderPath As String
    Dim finalPath As String
    Dim oFSO As Object
    Dim oStream As Object

    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    finalPath = folderPath & "\EmptyParagraphs.txt"
    ' Use FSO.CreateTextFile instead of VBA "Open For Output" to avoid
    ' Err 55 ("File already open") when a previous run leaked a handle
    ' or another reader (WSL/editor/sync agent) holds an advisory share.
    ' FSO writes \r\n line terminators on Windows; ASCII (unicode=False)
    ' matches the byte layout of the prior Open-mode output, so the file
    ' diffs cleanly across the transition.
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set oStream = oFSO.CreateTextFile(finalPath, True, False)
    oStream.WriteLine "page" & vbTab & "paragraph_idx" & vbTab & "kind" & vbTab & "prev_snippet"

    Dim kind As String
    Dim prevChar As String
    Dim docEnd As Long
    docEnd = ActiveDocument.Content.End

    ' Pre-build section start position -> SectionStart enum map. Used to
    ' resolve the subtype when an empty paragraph is followed by Chr(12)
    ' (the section/page break character). A Chr(12) whose position+1 hits
    ' a section's Range.Start is a section break; otherwise a plain page
    ' break.
    Dim secCount As Long
    Dim secStartPos() As Long
    Dim secStartType() As Long
    Dim si As Long
    secCount = ActiveDocument.Sections.Count
    ReDim secStartPos(1 To secCount)
    ReDim secStartType(1 To secCount)
    For si = 1 To secCount
        secStartPos(si) = ActiveDocument.Sections(si).Range.Start
        secStartType(si) = ActiveDocument.Sections(si).PageSetup.SectionStart
    Next si

    ' Speed-up 2026-10-19: read each paragraph's Range/Text once (was Range.Text twice per paragraph) and carry the
    ' previous paragraph's text forward instead of ActiveDocument.Paragraphs(idx - 1), an O(idx) lookup per empty
    ' paragraph. Output (rpt\EmptyParagraphs.txt) is unchanged.
    Dim paraRng As Object
    Dim paraText As String
    Dim lastParaText As String
    Count = 0
    idx = 0
    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        Set paraRng = para.Range
        paraText = paraRng.Text
        If Len(paraText) = 1 And paraText = vbCr Then
            Count = Count + 1
            If idx > 1 Then
                prevText = Left(lastParaText, 60)
            Else
                prevText = "(start of document)"
            End If
            ' Sanitize snippet: strip embedded CR/LF/TAB so the TSV format
            ' stays one row per occurrence and lines end cleanly with CRLF.
            prevText = Replace(prevText, vbCr, " ")
            prevText = Replace(prevText, vbLf, " ")
            prevText = Replace(prevText, vbTab, " ")
            prevText = RTrim$(prevText)

            ' Classify - priority: PBB > Chr(12)-after (section vs page) >
            ' Chr(14)-after (column break) > Bare. Detection driven by the
            ' character at position para.Range.End (the byte after the
            ' paragraph's pilcrow), cross-referenced with section start
            ' positions to distinguish section breaks from plain page
            ' breaks. Labels match Word's Layout > Breaks menu:
            '   SBNP = Section Break (Next Page)        wdSectionNewPage
            '   SBC  = Section Break (Continuous)       wdSectionContinuous
            '   SBEP = Section Break (Even Page)        wdSectionEvenPage
            '   SBOP = Section Break (Odd Page)         wdSectionOddPage
            '   SBNC = Section Break (New Column)       wdSectionNewColumn
            '   PBB  = ParagraphFormat.PageBreakBefore = True
            '   PB   = followed by Chr(12) that is NOT a section boundary
            '   CB   = followed by Chr(14) column break
            '   Bare = none of the above
            Dim nxCode As Long
            Dim secMatch As Long
            kind = ""
            If para.Range.ParagraphFormat.PageBreakBefore Then
                kind = "PBB"
            ElseIf para.Range.End < docEnd Then
                nxCode = AscW(ActiveDocument.Range(para.Range.End, _
                                                   para.Range.End + 1).Text)
                If nxCode = 12 Then
                    secMatch = 0
                    For si = 2 To secCount
                        If secStartPos(si) = para.Range.End + 1 Then
                            secMatch = si
                            Exit For
                        End If
                    Next si
                    If secMatch > 0 Then
                        Select Case secStartType(secMatch)
                            Case wdSectionNewPage:    kind = "SBNP"
                            Case wdSectionContinuous: kind = "SBC"
                            Case wdSectionEvenPage:   kind = "SBEP"
                            Case wdSectionOddPage:    kind = "SBOP"
                            Case wdSectionNewColumn:  kind = "SBNC"
                            Case Else:                kind = "SB?"
                        End Select
                    Else
                        kind = "PB"
                    End If
                ElseIf nxCode = 14 Then
                    kind = "CB"
                Else
                    kind = "Bare"
                End If
            Else
                kind = "Bare"
            End If

            oStream.WriteLine para.Range.Information(wdActiveEndPageNumber) & _
                              vbTab & idx & vbTab & kind & vbTab & AnsiSafe(prevText)
        End If
        lastParaText = paraText
    Next para
    oStream.Close

    m_lastHint = Count & " empty paragraphs - see rpt\EmptyParagraphs.txt"
    CountEmptyParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountEmptyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    ' Close the FSO stream defensively, after the report (closing resets Err). Safe if oStream is Nothing or already closed.
    CloseStreamQuietly oStream
    NoteFunctionError "CountEmptyParagraphs"
    Resume PROC_EXIT
End Function

'====================================================================
' Function: CountBareEmptyParagraphs
'
' Purpose:
'   Counts the truly-bare subset of Test 38 - empty paragraphs whose
'   .Range.Text is Chr(13) AND which do NOT host any structural break
'   (Section break / Page break / Column break / PageBreakBefore).
'   Test 38 includes structural carriers in its baseline (~145+);
'   this test isolates the residual that warrants editorial cleanup.
'
' Classification predicate (matches the kind column in
' rpt\EmptyParagraphs.txt, Bare branch only):
'   - ParagraphFormat.PageBreakBefore = False
'   - Character at Range.End is neither Chr(12) nor Chr(14)
'   - Equivalently: nothing structural attaches to this paragraph.
'
' Returns:
'   Long - Count of bare empty paragraphs. Expected 0.
'
' Test: RUN_THE_TESTS(80)
'====================================================================
Private Function CountBareEmptyParagraphs() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim Count As Long
    Dim idx As Long
    Dim docEnd As Long
    Dim nxCode As Long
    Count = 0
    idx = 0
    docEnd = ActiveDocument.Content.End

    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        If Len(para.Range.Text) = 1 And para.Range.Text = vbCr Then
            If Not para.Range.ParagraphFormat.PageBreakBefore Then
                If para.Range.End < docEnd Then
                    nxCode = AscW(ActiveDocument.Range(para.Range.End, _
                                                       para.Range.End + 1).Text)
                    If nxCode <> 12 And nxCode <> 14 Then
                        Count = Count + 1
                        If m_lastHint = "" Then
                            m_lastHint = "page " & _
                                para.Range.Information(wdActiveEndPageNumber) & _
                                " : paragraph #" & idx
                        End If
                    End If
                Else
                    ' At end-of-document, no following char to inspect.
                    Count = Count + 1
                    If m_lastHint = "" Then
                        m_lastHint = "page " & _
                            para.Range.Information(wdActiveEndPageNumber) & _
                            " : paragraph #" & idx & " (EOD)"
                    End If
                End If
            End If
        End If
    Next para

    CountBareEmptyParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountBareEmptyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountBareEmptyParagraphs"
    Resume PROC_EXIT
End Function

Private Function CountDocTabOnlyParagraphs() As Long
    On Error GoTo PROC_ERR

' The final paragraph in a Word document always includes an extra paragraph mark that you can't delete.
' The extra Count is usually the final paragraph, which Word always includes and may contain leftover tab formatting.
' This code can filter that out.
    Dim para As Word.Paragraph
    Dim countTabOnly As Long
    Dim paraText As String

    countTabOnly = 0

    For Each para In ActiveDocument.Paragraphs
        paraText = para.Range.Text

        ' Skip final paragraph if it's the only one and contains just tab+CR
        If para.Range.End = ActiveDocument.Content.End And paraText = vbTab & vbCr Then
            ' Comment out to skip this one if desired
            countTabOnly = countTabOnly + 1
        Else
            ' Count if exactly tab + paragraph mark
            If paraText = vbTab & vbCr Then
                countTabOnly = countTabOnly + 1
            End If
        End If
    Next para

    'MsgBox "Paragraphs with only a tab and paragraph mark: " & countTabOnly, vbInformation
    'Debug.Print "Paragraphs with only a tab and paragraph mark: " & countTabOnly
    CountDocTabOnlyParagraphs = countTabOnly

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountDocTabOnlyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountDocTabOnlyParagraphs"
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountPlainTextStyleParagraphs  (Test 92)
'
' Rule: no paragraph anywhere carries the unapproved built-in "Plain Text"
' style. Found 2026-10-06 during the RadiantWordBible scripture-only
' export investigation - 8 occurrences, three kinds (none of which should
' ever carry "Plain Text"): deliberate tab+CR vertical-space markers,
' genuinely-bare Chr(13) paragraphs, and bare Chr(12) section-break-carrier
' paragraphs. Confirmed-correct style is "BodyText", via direct precedent
' at the unaffected Exodus title-to-body section boundary (same
' three-paragraph pattern, all BodyText there).
'
' Mechanically a single forward Paragraphs walk comparing
' Style.NameLocal - the fast idiom basVerseStructureAudit.GetMarkerTotals
' documents as "proven fast, seconds" versus the Range.Find-by-style
' anti-pattern ("correct but slow, 300-2700s" on this document's size).
'
' On any hit, writes one row to rpt\PlainTextStyleParagraphs.txt (page,
' paragraph_idx, content char codes, prev/next paragraph style AND a
' trimmed text snippet of each neighbor) so the operator can Ctrl+F the
' snippet text and land right next to an otherwise-invisible target -
' page number alone proved unreliable 2026-10-06 (style fixes upstream
' shift pagination for everything after them, and these paragraphs have
' no visible glyph to spot even on the right page). Also selects the
' FIRST remaining occurrence directly in Word (Range.Select) on every
' run, matching this class's established "jump to first hit" pattern
' (see CountParagraphMarks_ArialBlack/_ArialBlackDarkRed) - the most
' reliable navigation aid, since it needs no searching at all. Manual
' fix only, per this project's standing docm-content convention; this
' function never mutates the document.
'=========================================================================
Private Function CountPlainTextStyleParagraphs() As Long
    On Error GoTo PROC_ERR

    Const TARGET_STYLE As String = "Plain Text"
    Const SNIPPET_LEN As Long = 40
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim idx As Long
    Dim folderPath As String
    Dim finalPath As String
    Dim oFSO As Object
    Dim oStream As Object
    Dim codesStr As String
    Dim ch As Long
    Dim txt As String
    Dim prevStyle As String
    Dim nextStyle As String
    Dim prevSnippet As String
    Dim nextSnippet As String
    Dim foundFirst As Boolean

    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    finalPath = folderPath & "\PlainTextStyleParagraphs.txt"
    ' FSO.CreateTextFile, not "Open For Output" - avoids Err 55 ("File
    ' already open") when a previous run leaked a handle or another
    ' reader (WSL/editor/sync agent) holds an advisory share.
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set oStream = oFSO.CreateTextFile(finalPath, True, False)
    oStream.WriteLine "page" & vbTab & "paragraph_idx" & vbTab & "char_codes" & _
                      vbTab & "prev_style" & vbTab & "prev_snippet" & _
                      vbTab & "next_style" & vbTab & "next_snippet"

    Count = 0
    idx = 0
    foundFirst = False
    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        If para.Style.NameLocal = TARGET_STYLE Then
            Count = Count + 1

            txt = para.Range.Text
            codesStr = ""
            For ch = 1 To Len(txt)
                If codesStr <> "" Then codesStr = codesStr & ","
                codesStr = codesStr & AscW(Mid$(txt, ch, 1))
            Next ch

            prevStyle = ""
            prevSnippet = ""
            If idx > 1 Then
                prevStyle = ActiveDocument.Paragraphs(idx - 1).Style.NameLocal
                prevSnippet = Left$(ActiveDocument.Paragraphs(idx - 1).Range.Text, SNIPPET_LEN)
                prevSnippet = Replace(Replace(Replace(prevSnippet, vbCr, " "), vbLf, " "), vbTab, " ")
                prevSnippet = RTrim$(prevSnippet)
            End If
            nextStyle = ""
            nextSnippet = ""
            If idx < ActiveDocument.Paragraphs.Count Then
                nextStyle = ActiveDocument.Paragraphs(idx + 1).Style.NameLocal
                nextSnippet = Left$(ActiveDocument.Paragraphs(idx + 1).Range.Text, SNIPPET_LEN)
                nextSnippet = Replace(Replace(Replace(nextSnippet, vbCr, " "), vbLf, " "), vbTab, " ")
                nextSnippet = RTrim$(nextSnippet)
            End If

            oStream.WriteLine para.Range.Information(wdActiveEndPageNumber) & _
                              vbTab & idx & vbTab & codesStr & _
                              vbTab & prevStyle & vbTab & AnsiSafe(prevSnippet) & _
                              vbTab & nextStyle & vbTab & AnsiSafe(nextSnippet)

            If Not foundFirst Then
                para.Range.Select
                foundFirst = True
            End If
        End If
    Next para
    oStream.Close

    m_lastHint = Count & " paragraph(s) styled """ & TARGET_STYLE & _
                 """ - first occurrence now selected in Word; see also " & _
                 "rpt\PlainTextStyleParagraphs.txt"
    CountPlainTextStyleParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountPlainTextStyleParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountPlainTextStyleParagraphs"
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountNormalStyleParagraphs  (Test 93)
'
' Rule: no paragraph anywhere carries the unapproved built-in "Normal"
' style, EXCEPT 2 confirmed-structural exceptions - expected value is 2,
' not 0. Found 2026-10-07 during the RadiantWordBible scripture-only
' export's Pass 3 - originally 3 occurrences, surfaced one at a time
' since Pass 3 halts immediately on the first unclassified style it
' meets. 1 was a genuine residual (fixed via
' basFixDocxRoutines.ReplaceNormalWithBodyText, migrating it to
' "BodyText"). The other 2 are the paragraphs Word requires between/after
' the document's two adjacent Bible Index tables (Old Testament, New
' Testament) - confirmed, exhaustively, that their style cannot be
' changed away from "Normal" by direct VBA, an isolated Immediate-window
' repro, or the Word UI's Styles pane. Not a coding bug: ruled out
' document protection (ActiveDocument.ProtectionType = -1) and leftover
' floating-shape anchors (none found near either position). See
' EDSG/01-styles.md "Known exception, confirmed 2026-10-07" for the full
' diagnostic trail. This is a regression test, not a new fix mechanism:
' it exists so a THIRD (or more) occurrence stops being a silent
' export-blocking surprise and starts being something RUN_THE_TESTS
' catches on its own, in both the original docm and any derived/forked
' edition that inherits this same test dispatcher. Re-diagnose rather
' than assume regression if this Count ever changes - it's tied to the
' current 2-adjacent-tables layout, which a future table-structure change
' (e.g. a RadiantWordBible-style Index regeneration) could legitimately
' alter.
'
' Mechanically identical to CountPlainTextStyleParagraphs (Test 92) - a
' single forward Paragraphs walk comparing Style.NameLocal (the fast
' idiom basVerseStructureAudit.GetMarkerTotals documents as "proven
' fast, seconds" versus the Range.Find-by-style anti-pattern). On any
' hit, writes one row to rpt\NormalStyleParagraphs.txt (page,
' paragraph_idx, content char codes, prev/next paragraph style and a
' trimmed text snippet of each neighbor) and selects the FIRST remaining
' occurrence directly in Word (Range.Select) on every run, matching this
' class's established "jump to first hit" pattern. Manual fix only
' (ReplaceNormalWithBodyText, run by the operator against the original
' docm); this function never mutates the document.
'=========================================================================
Private Function CountNormalStyleParagraphs() As Long
    On Error GoTo PROC_ERR

    Const TARGET_STYLE As String = "Normal"
    Const SNIPPET_LEN As Long = 40
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim idx As Long
    Dim folderPath As String
    Dim finalPath As String
    Dim oFSO As Object
    Dim oStream As Object
    Dim codesStr As String
    Dim ch As Long
    Dim txt As String
    Dim prevStyle As String
    Dim nextStyle As String
    Dim prevSnippet As String
    Dim nextSnippet As String
    Dim foundFirst As Boolean

    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    finalPath = folderPath & "\NormalStyleParagraphs.txt"
    ' FSO.CreateTextFile, not "Open For Output" - avoids Err 55 ("File
    ' already open") when a previous run leaked a handle or another
    ' reader (WSL/editor/sync agent) holds an advisory share.
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set oStream = oFSO.CreateTextFile(finalPath, True, False)
    oStream.WriteLine "page" & vbTab & "paragraph_idx" & vbTab & "char_codes" & _
                      vbTab & "prev_style" & vbTab & "prev_snippet" & _
                      vbTab & "next_style" & vbTab & "next_snippet"

    Count = 0
    idx = 0
    foundFirst = False
    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        If para.Style.NameLocal = TARGET_STYLE Then
            Count = Count + 1

            txt = para.Range.Text
            codesStr = ""
            For ch = 1 To Len(txt)
                If codesStr <> "" Then codesStr = codesStr & ","
                codesStr = codesStr & AscW(Mid$(txt, ch, 1))
            Next ch

            prevStyle = ""
            prevSnippet = ""
            If idx > 1 Then
                prevStyle = ActiveDocument.Paragraphs(idx - 1).Style.NameLocal
                prevSnippet = Left$(ActiveDocument.Paragraphs(idx - 1).Range.Text, SNIPPET_LEN)
                prevSnippet = Replace(Replace(Replace(prevSnippet, vbCr, " "), vbLf, " "), vbTab, " ")
                prevSnippet = RTrim$(prevSnippet)
            End If
            nextStyle = ""
            nextSnippet = ""
            If idx < ActiveDocument.Paragraphs.Count Then
                nextStyle = ActiveDocument.Paragraphs(idx + 1).Style.NameLocal
                nextSnippet = Left$(ActiveDocument.Paragraphs(idx + 1).Range.Text, SNIPPET_LEN)
                nextSnippet = Replace(Replace(Replace(nextSnippet, vbCr, " "), vbLf, " "), vbTab, " ")
                nextSnippet = RTrim$(nextSnippet)
            End If

            oStream.WriteLine para.Range.Information(wdActiveEndPageNumber) & _
                              vbTab & idx & vbTab & codesStr & _
                              vbTab & prevStyle & vbTab & AnsiSafe(prevSnippet) & _
                              vbTab & nextStyle & vbTab & AnsiSafe(nextSnippet)

            If Not foundFirst Then
                para.Range.Select
                foundFirst = True
            End If
        End If
    Next para
    oStream.Close

    m_lastHint = Count & " paragraph(s) styled """ & TARGET_STYLE & _
                 """ - first occurrence now selected in Word. Run " & _
                 "ReplaceNormalWithBodyText (basFixDocxRoutines.bas) to fix, then re-run " & _
                 "RUN_THE_TESTS(93); see also rpt\NormalStyleParagraphs.txt"
    CountNormalStyleParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountNormalStyleParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountNormalStyleParagraphs"
    Resume PROC_EXIT
End Function

Private Function CountFooterParagraphsWithFooterStyle() As Long
    On Error GoTo PROC_ERR

    Dim sec As Word.Section
    Dim hdrFtr As HeaderFooter
    Dim para As Word.Paragraph
    Dim Count As Long

    Count = 0

    ' Loop through all sections in the document
    For Each sec In ActiveDocument.Sections
        ' Only check footers
        For Each hdrFtr In sec.Footers
            If hdrFtr.Exists Then
                For Each para In hdrFtr.Range.Paragraphs
                    If para.Style = "Footer" Then
                        Count = Count + 1
                    End If
                Next para
            End If
        Next hdrFtr
    Next sec

    'MsgBox "Number of paragraphs in footers with the style 'Footer': " & Count, vbInformation
    'Debug.Print "Number of paragraphs in footers with the style 'Footer': " & Count
    CountFooterParagraphsWithFooterStyle = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountFooterParagraphsWithFooterStyle | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountFooterParagraphsWithFooterStyle"
    Resume PROC_EXIT
End Function

Private Function CountManualLineBreaksAndWithSpace(Optional space As Variant) As Long
    On Error GoTo PROC_ERR

    Dim fn As footnote
    Dim totalBreaks As Long
    Dim breaksWithSpaceBefore As Long
    Dim i As Long
    Dim fnIdx As Long
    Dim content As String
    Dim currentChar As String
    Dim prevChar As String

    totalBreaks = 0
    breaksWithSpaceBefore = 0
    fnIdx = 0

    For Each fn In ActiveDocument.Footnotes
        fnIdx = fnIdx + 1
        content = fn.Range.Text
        For i = 1 To Len(content)
            currentChar = Mid$(content, i, 1)
            If Asc(currentChar) = 11 Then ' Chr(11) = manual line break
                totalBreaks = totalBreaks + 1
                If m_lastHint = "" Then _
                    m_lastHint = "Footnote " & fnIdx & ": " & Left(content, 50)
                If i > 1 Then
                    prevChar = Mid$(content, i - 1, 1)
                    If prevChar = " " Then
                        breaksWithSpaceBefore = breaksWithSpaceBefore + 1
                    End If
                End If
            End If
        Next i
    Next fn

    'MsgBox "Total manual line breaks: " & totalBreaks & vbCrLf & _
    '       " of which are preceded by a space: " & breaksWithSpaceBefore, vbInformation
    'Debug.Print "Total manual line breaks: " & totalBreaks & vbCrLf & _
    '       " of which are preceded by a space: " & breaksWithSpaceBefore
    If CStr(space) = " " Then
        'Debug.Print "Space"
        CountManualLineBreaksAndWithSpace = breaksWithSpaceBefore
        Exit Function
    End If
    If IsMissing(space) Then
        'Debug.Print "No Argument"
        CountManualLineBreaksAndWithSpace = totalBreaks
    Else
        Debug.Print "Invalid Argument"
        Stop
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountManualLineBreaksAndWithSpace | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountManualLineBreaksAndWithSpace"
    Resume PROC_EXIT
End Function

Private Function CountLinefeed(Optional space As Variant) As Long
    On Error GoTo PROC_ERR

' Search in Doc
    Dim Doc As Document
    Dim rng As Word.Range
    Dim findText As String
    Dim Count As Long

    If IsMissing(space) Then
        'Debug.Print "IsMissing space"
        findText = "^l"
    Else
        'Debug.Print "Space Is Not Missing"
        findText = " {1}^l"     ' space followed by linefeed
    End If
    
    ' Set the document
    Set Doc = ActiveDocument
       
    ' Search in the main document content
    Set rng = Doc.Content
    
    Application.ScreenUpdating = False
    With rng.Find
        .Text = findText
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = True
        
        ' Loop through all instances and Count them
        Do While .Execute
            Count = Count + 1
            If IsMissing(space) Then
                If m_lastHint = "" Then m_lastHint = "First match: " & Left(rng.Text, 60)
            End If
            ' Keep Word responsive every 50
            If Count Mod 500 = 0 Then DoEvents
        Loop
    End With

    ' Test 33 hint pass: surface the first linefeed NOT preceded by a space.
    ' The primary loop above can only ever match space-preceded linefeeds in
    ' this branch, so its hint is always a passing instance - useless when
    ' the test FAILs. Scan all ^l matches and record the first violation.
    If Not IsMissing(space) Then
        Dim scanRng As Word.Range
        Dim prevChar As String
        Set scanRng = Doc.Content
        With scanRng.Find
            .Text = "^l"
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchWildcards = False
            Do While .Execute
                If scanRng.Start > 0 Then
                    prevChar = Doc.Range(scanRng.Start - 1, scanRng.Start).Text
                    If prevChar <> " " Then
                        m_lastHint = "page " & scanRng.Information(wdActiveEndPageNumber) & _
                                     " : prev=" & Chr(34) & prevChar & Chr(34) & _
                                     " ctx=" & Left(Doc.Range(scanRng.Start - 20, _
                                         IIf(scanRng.End + 20 > Doc.Content.End, _
                                             Doc.Content.End, scanRng.End + 20)).Text, 60)
                        Exit Do
                    End If
                End If
                scanRng.Collapse wdCollapseEnd
            Loop
        End With
    End If
    Application.ScreenUpdating = True
    
    ' Display the Count
    'MsgBox "Number of matches found: " & Count
    'Debug.Print "Number of matches found: " & Count
    CountLinefeed = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountLinefeed | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountLinefeed"
    Resume PROC_EXIT
End Function

Private Function CountParagraphMarksPerHeaderSection() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim sectionIndex As Long
    Dim headerRange As Word.Range
    Dim paraCount As Long

    ' Set the document
    Set Doc = ActiveDocument
    paraCount = 1
    
    ' Loop through all sections
    For sectionIndex = 1 To Doc.Sections.Count
        ' Get the range of the header in the current section
        Set headerRange = Doc.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range
        
        ' Count the number of paragraphs in the header
        paraCount = headerRange.Paragraphs.Count
        
        ' Print the Result to the console
        'Debug.Print "Section " & sectionIndex & " header has " & paraCount & " paragraph(s)."
        
        ' Check if the paragraph Count is more than one
        If paraCount > 1 Then
            Debug.Print "Section " & sectionIndex & " header has more than one paragraph mark. Stopping at this section."
            Exit Function
        End If
    Next sectionIndex
    
    ' Display a message indicating the Count is complete
    'MsgBox "Count of paragraph marks per header section is " & paraCount
    'Debug.Print "Count of paragraph marks per header section is " & paraCount
    CountParagraphMarksPerHeaderSection = paraCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountParagraphMarksPerHeaderSection | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountParagraphMarksPerHeaderSection"
    Resume PROC_EXIT
End Function

Private Function CountHeaderStyleUsage() As Long
    On Error GoTo PROC_ERR

    ' Counts header paragraphs whose style is NOT "TheHeaders".
    ' Expected = 0: every paragraph in every primary header must use "TheHeaders".
    ' Searches header stories (not Doc.Content, which excludes headers/footers).

    Dim Doc As Document
    Dim sec As Word.Section
    Dim hdr As HeaderFooter
    Dim para As Word.Paragraph
    Dim Count As Long

    Set Doc = ActiveDocument
    Count = 0

    For Each sec In Doc.Sections
        Set hdr = sec.Headers(wdHeaderFooterPrimary)
        If hdr.Exists Then
            For Each para In hdr.Range.Paragraphs
                If para.Style.NameLocal <> "TheHeaders" Then
                    Count = Count + 1
                    If m_lastHint = "" Then _
                        m_lastHint = "Section " & sec.index & ": style='" & para.Style.NameLocal & "'"
                End If
            Next para
        End If
    Next sec

    CountHeaderStyleUsage = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountHeaderStyleUsage | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountHeaderStyleUsage"
    Resume PROC_EXIT
End Function

Private Function CountParagraphsWithoutTabInHeaders() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim sectionIndex As Long
    Dim headerRange As Word.Range
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim totalCount As Long

    ' Set the document
    Set Doc = ActiveDocument
    
    ' Initialize the total Count
    totalCount = 0
    
    ' Loop through all sections
    For sectionIndex = 1 To Doc.Sections.Count
        ' Get the range of the header in the current section
        Set headerRange = Doc.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range
        
        ' Initialize the Count for the current header
        Count = 0
        
        ' Loop through each paragraph in the header range
        For Each para In headerRange.Paragraphs
            ' Check if the paragraph does not contain a tab
            If InStr(para.Range.Text, vbTab) = 0 Then
                Count = Count + 1
            End If
        Next para

        ' Update the total Count
        totalCount = totalCount + Count

        ' Display the Count for the current header
        'MsgBox "Section " & sectionIndex & " header has " & Count & " paragraphs without a tab."
        'Debug.Print "Section " & sectionIndex & " header has " & Count & " paragraphs without a tab."
    Next sectionIndex

    ' A per-match "first hit" hint is not diagnostic here - a title-only
    ' header without a tab is the expected/normal case (see Tests 27/28's
    ' identical fix), so a drift against baseline is a Count-level fact,
    ' not a single anomalous instance. Report the totals instead, so a
    ' shortfall is traceable to Doc.Sections.Count (sections added/removed -
    ' see Test 27) rather than requiring a hunt through individual headers.
    m_lastHint = "Doc.Sections.Count = " & Doc.Sections.Count & _
        ", no-tab matches = " & totalCount & _
        " - if this is below the expected baseline, check whether Test 27's " & _
        "section-Count drift accounts for the shortfall"

    ' Display the total Count
    'MsgBox "Total paragraphs without a tab in all headers: " & totalCount
    'Debug.Print "Total paragraphs without a tab in all headers: " & totalCount
    CountParagraphsWithoutTabInHeaders = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountParagraphsWithoutTabInHeaders | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountParagraphsWithoutTabInHeaders"
    Resume PROC_EXIT
End Function

Private Function CountTabFollowedByParagraphMarkInHeaders() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim sectionIndex As Long
    Dim headerRange As Word.Range
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim totalCount As Long

    ' Set the document
    Set Doc = ActiveDocument
    
    ' Initialize the total Count
    totalCount = 0
    
    ' Loop through all sections
    For sectionIndex = 1 To Doc.Sections.Count
        ' Get the range of the header in the current section
        Set headerRange = Doc.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range
        
        ' Initialize the Count for the current header
        Count = 0
        
        ' Loop through each paragraph in the header range
        For Each para In headerRange.Paragraphs
            ' Check if the paragraph contains a tab followed by a paragraph mark
            If InStr(para.Range.Text, vbTab & vbCr) > 0 Then
                Count = Count + 1
            End If
        Next para

        ' Update the total Count
        totalCount = totalCount + Count

        ' Display the Count for the current header
        'MsgBox "Section " & sectionIndex & " header has " & Count & " paragraphs with a tab followed by a paragraph mark."
        'Debug.Print "Section " & sectionIndex & " header has " & Count & " paragraphs with a tab followed by a paragraph mark."
    Next sectionIndex

    ' A per-match "first hit" hint is not diagnostic here - a real match is
    ' the expected/normal case (see Test 27's identical fix), so a drift
    ' against baseline is a Count-level fact, not a single anomalous
    ' instance. Report the totals instead, so a shortfall is traceable to
    ' Doc.Sections.Count (sections added/removed - see Test 27) rather than
    ' requiring a hunt through individual header paragraphs.
    m_lastHint = "Doc.Sections.Count = " & Doc.Sections.Count & _
        ", tab+CR matches = " & totalCount & _
        " - if this is below the expected baseline, check whether Test 27's " & _
        "section-Count drift accounts for the shortfall"

    ' Display the total Count
    'MsgBox "Total paragraphs with a tab followed by a paragraph mark in all headers: " & totalCount
    'Debug.Print "Total paragraphs with a tab followed by a paragraph mark in all headers: " & totalCount
    CountTabFollowedByParagraphMarkInHeaders = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountTabFollowedByParagraphMarkInHeaders | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountTabFollowedByParagraphMarkInHeaders"
    Resume PROC_EXIT
End Function

Private Function CheckAllHeaders(EmptyOrNotEmpty As String) As Long
    On Error GoTo PROC_ERR

' Identifies headers with only paragraph marks as empty. Checks if the header contains any visible text or characters beyond just paragraph marks.
'1. Sets the active document.
'2. Initializes counters for empty headers, not empty headers, and total headers.
'3. Loops through all sections in the document.
'4. Defines the range of the header in each section.
'5. Checks if the header is empty by iterating through each paragraph in the header range and ensuring it contains more than just a paragraph mark.
'6. Updates the counters based on whether the header is empty or not.
'7. Displays a message box with the total number of headers, the number of empty headers, and the number of not empty headers.    Dim Doc As Document
    Dim sectionIndex As Long
    Dim headerRange As Word.Range
    Dim para As Word.Paragraph
    Dim IsEmpty As Boolean
    Dim emptyCount As Long
    Dim notEmptyCount As Long
    Dim totalHeaders As Long

    ' Set the document
    Dim Doc As Document
    Set Doc = ActiveDocument
    
    ' Initialize counters
    emptyCount = 0
    notEmptyCount = 0
    totalHeaders = 0
    
    ' Loop through all sections
    For sectionIndex = 1 To Doc.Sections.Count
        ' Get the range of the header in the current section
        Set headerRange = Doc.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range
        
        ' Check if the header is empty
        IsEmpty = True
        For Each para In headerRange.Paragraphs
            If Len(Trim(para.Range.Text)) > 1 Then ' Check if paragraph contains more than just a paragraph mark
                IsEmpty = False
                Exit For
            End If
        Next para
        
        ' Update counters
        totalHeaders = totalHeaders + 1
        If IsEmpty Then
            emptyCount = emptyCount + 1
            ' Always report the first empty header regardless of which mode is
            ' running: an empty header is the diagnostic fact for both the
            ' "Empty" test (its own violation) and the "NotEmpty" test (the
            ' drift explanation - a section expected to be populated is not).
            If m_lastHint = "" Then _
                m_lastHint = "First empty header: Section " & sectionIndex & _
                    " (page " & headerRange.Information(wdActiveEndAdjustedPageNumber) & ")"
        Else
            notEmptyCount = notEmptyCount + 1
        End If
    Next sectionIndex

    'Debug.Print "Total headers: " & totalHeaders & vbCrLf & _
    '       "Empty headers: " & emptyCount & vbCrLf & _
    '       "Not empty headers: " & notEmptyCount

    ' No empty header was found to explain a NotEmpty-Count drift against the
    ' baseline - report the raw totals so a shortfall is traceable to a
    ' changed section Count (sections added/removed) rather than emptied
    ' headers, which the per-section loop above already ruled out.
    If m_lastHint = "" Then _
        m_lastHint = "No empty headers found - Doc.Sections.Count = " & totalHeaders & _
            " (" & notEmptyCount & " non-empty, " & emptyCount & " empty) - " & _
            "if this is below the expected baseline, the drift is from a changed section Count, not newly-empty headers"

    If EmptyOrNotEmpty = "Empty" Then
        CheckAllHeaders = emptyCount
        GoTo PROC_EXIT
    ElseIf EmptyOrNotEmpty = "NotEmpty" Then
        CheckAllHeaders = notEmptyCount
        GoTo PROC_EXIT
    Else
        Debug.Print "Parameter not valid"; " ["; "CheckAllHeaders"; "]"
        Stop
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CheckAllHeaders | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CheckAllHeaders"
    Resume PROC_EXIT
End Function

Private Function CountFootnoteReferenceColors() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Set Doc = ActiveDocument

    Dim footnoteColors As Collection
    Set footnoteColors = New Collection
    
    Dim footnote As footnote
    Dim colorHex As String
    
    For Each footnote In Doc.Footnotes
        colorHex = ColorToHex(footnote.Reference.Font.Color)
        On Error Resume Next
        footnoteColors.Add colorHex, colorHex
        On Error GoTo 0
    Next footnote
       
    Dim colorList As String
    colorList = "Colors of Footnote References in Hex: "
    
    Dim color As Variant
    Dim colorCount As Long
    colorCount = 0
    For Each color In footnoteColors
        colorCount = colorCount + 1
        colorList = colorList & color & vbCrLf
    Next color
    
    'MsgBox colorList
    'Debug.Print colorList
    CountFootnoteReferenceColors = colorCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountFootnoteReferenceColors | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountFootnoteReferenceColors"
    Resume PROC_EXIT
End Function

Private Function ColorToHex(color As Long) As String
    On Error GoTo PROC_ERR

    ColorToHex = Right("000000" & Hex(color), 6)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.ColorToHex | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "ColorToHex"
    Resume PROC_EXIT
End Function

Private Function CountFootnoteReferences() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Set Doc = ActiveDocument

    Dim footnoteCount As Long
    footnoteCount = Doc.Footnotes.Count

    ' Display the results
    'MsgBox "Number of Footnote References: " & footnoteCount
    CountFootnoteReferences = footnoteCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountFootnoteReferences | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountFootnoteReferences"
    Resume PROC_EXIT
End Function

Private Function CountDeleteEmptyParagraphsBeforeHeading2() As Long
    On Error GoTo PROC_ERR

' Avoids indexing (.Item(i)) - slow in Word.
' Does not call .Style unless needed.
' Only trims the text once per loop.
' Dramatically faster!
    Dim para As Word.Paragraph
    Dim prevText As String
    Dim prevIsEmpty As Boolean
    Dim Count As Long
    Dim paraCount As Long

    Count = 0
    paraCount = 0
    prevIsEmpty = False

    Application.ScreenUpdating = False
    ' Loop through paragraphs only once
    For Each para In ActiveDocument.Range.Paragraphs
        paraCount = paraCount + 1
        If para.Style = "Heading 2" Then
            If prevIsEmpty Then
                Count = Count + 1
            End If
        End If

        ' Determine if current paragraph is empty (ignoring whitespace)
        prevText = Trim(para.Range.Text)
        prevIsEmpty = (prevText = "" Or prevText = Chr(13)) ' Chr(13) is vbCr
        ' Keep Word responsive every 500 paragraphs
        If paraCount Mod 500 = 0 Then DoEvents
    Next para
    Application.ScreenUpdating = True

    'MsgBox "Fast Count of 'Heading 2' paragraphs preceded by an empty paragraph: " & Count, vbInformation
    'Debug.Print "Fast Count of 'Heading 2' paragraphs preceded by an empty paragraph: " & Count
    CountDeleteEmptyParagraphsBeforeHeading2 = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountDeleteEmptyParagraphsBeforeHeading2 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountDeleteEmptyParagraphsBeforeHeading2"
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountWhitespacePaddedEmptyParagraphs  (Test 22)
'
' Counts paragraphs that are visually empty but carry leading/trailing
' spaces (Chr(32)) around the pilcrow. Mechanically: Range.Text length
' > 1 (so not the bare pilcrow case owned by Test 38) and
' Trim$(Replace(text, vbCr, "")) yields "".
'
' Editorial signal: cosmetic noise left by paste or hand-editing. The
' bare-pilcrow case is owned by Test 38 (CountEmptyParagraphs); the
' integrity case (visually-empty paragraphs carrying inline shapes,
' fields, or bookmarks) is owned by Test 74
' (CountEmptyParagraphsWithInlineContent). Together those three are
' disjoint over the population formerly bundled here as
' CountEmptyParagraphsWithFormatting.
'
' Speed: guard on Len(Range.Text) <= 16 - cheap (Word can return text
' length without materializing the BSTR) and skips the Replace/Trim
' chain for the ~30K long paragraphs that cannot possibly be
' whitespace-only. Tabs (Chr(9)) are NOT considered whitespace here
' because Trim only strips Chr(32); tab-only paragraphs are a parked
' question (could be intentional separators).
'=========================================================================
Private Function CountWhitespacePaddedEmptyParagraphs() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim Count As Long
    Dim paraCount As Long
    Dim txtLen As Long

    Count = 0
    Application.ScreenUpdating = False
    For Each para In ActiveDocument.Paragraphs
        paraCount = paraCount + 1
        txtLen = Len(para.Range.Text)
        If txtLen > 1 And txtLen <= 16 Then
            If LenB(Trim$(Replace(para.Range.Text, vbCr, ""))) = 0 Then
                Count = Count + 1
            End If
        End If
        If paraCount Mod 500 = 0 Then DoEvents
    Next para
    Application.ScreenUpdating = True

    CountWhitespacePaddedEmptyParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountWhitespacePaddedEmptyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountWhitespacePaddedEmptyParagraphs"
    Resume PROC_EXIT
End Function

'=========================================================================
' Function: CountEmptyParagraphsWithInlineContent  (Test 74)
'
' Integrity check: counts paragraphs whose visible text trims to empty
' but that carry inline objects (InlineShapes), fields (Fields), or
' bookmarks (Bookmarks). Such paragraphs are often artifacts:
'   - orphaned SEQ/REF/HYPERLINK fields whose target was deleted
'   - dangling bookmark anchors left after a content move
'   - tracked-deletion husks awaiting Accept
'   - inline shape anchors whose shape was removed
'
' Expected: 0. A non-zero Count indicates content-integrity drift, not
' spacing-discipline drift - the visually-empty paragraph is hiding a
' broken structure that would not be obvious in normal editing view.
'
' Disjoint from Test 22 (whitespace-padded) and Test 38 (bare empty):
' those predicates require text content to be only whitespace + CR,
' which excludes paragraphs carrying inline structures (those would
' have non-whitespace chars in Range.Text).
'=========================================================================
Private Function CountEmptyParagraphsWithInlineContent() As Long
    On Error GoTo PROC_ERR

' Performance: iterate the typically-small Fields / Bookmarks /
' InlineShapes collections once each, rather than asking every paragraph
' "do you contain any". The per-paragraph approach forces Word to scope
' each collection by Range, which is O(N x layout) on long docs.
    Dim Doc As Word.Document
    Dim para As Word.Paragraph
    Dim candidates As Object  ' dict keyed by paragraph Range.Start to dedup
    Dim fld As Word.Field
    Dim bm As Word.Bookmark
    Dim shp As Word.InlineShape
    Dim Count As Long
    Dim key As Variant

    Set Doc = ActiveDocument
    Set candidates = CreateObject("Scripting.Dictionary")

    For Each fld In Doc.Fields
        Set para = fld.Code.Paragraphs(1)
        If Not candidates.Exists(CStr(para.Range.Start)) Then
            candidates.Add CStr(para.Range.Start), para
        End If
    Next fld

    For Each bm In Doc.Bookmarks
        Set para = bm.Range.Paragraphs(1)
        If Not candidates.Exists(CStr(para.Range.Start)) Then
            candidates.Add CStr(para.Range.Start), para
        End If
    Next bm

    For Each shp In Doc.InlineShapes
        Set para = shp.Range.Paragraphs(1)
        If Not candidates.Exists(CStr(para.Range.Start)) Then
            candidates.Add CStr(para.Range.Start), para
        End If
    Next shp

    Count = 0
    For Each key In candidates.Keys
        Set para = candidates(key)
        If LenB(Trim$(Replace(para.Range.Text, vbCr, ""))) = 0 Then
            Count = Count + 1
        End If
    Next key

    CountEmptyParagraphsWithInlineContent = Count

PROC_EXIT:
    Set candidates = Nothing
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountEmptyParagraphsWithInlineContent | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountEmptyParagraphsWithInlineContent"
    CountEmptyParagraphsWithInlineContent = -1
    Resume PROC_EXIT
End Function

Private Function CountNotSpacesAfterFootnoteReferences() As Long
    On Error GoTo PROC_ERR

' Also shows Footnote References and Following Characters (ASCII Values)
    Dim Doc As Document
    Dim footnote As footnote
    Dim rng As Word.Range
    Dim spaceCount As Long
    Dim notSpaceCount As Long
    Dim debugInfo As String
    Dim asciiValue As Long
    Dim firstHitRng As Word.Range
    Dim firstHitIndex As Long
    Dim firstHitAscii As Long

    ' Initialize variables
    Set Doc = ActiveDocument
    spaceCount = 0
    notSpaceCount = 0
    debugInfo = "Footnote References and Following Characters (ASCII Values):" & vbCrLf
    
    ' Loop through each footnote in the document
    For Each footnote In Doc.Footnotes
        Set rng = footnote.Reference
        rng.Collapse wdCollapseEnd ' Collapse the range to the end of the footnote reference
        rng.MoveEnd wdCharacter, 1 ' Move the range to include the next character
        
        ' Get the ASCII value of the character
        asciiValue = Asc(rng.Text)
        
        ' Exclude ASCII value 13 (carriage return)
        If asciiValue <> 13 Then
            ' Add debug information
            If asciiValue <> 32 Then    ' space (ASCII value 32)
                debugInfo = debugInfo & "Fn " & footnote.index & ": '" & rng.Text & "' (ASC " & asciiValue & "), "
                'Debug.Print debugInfo
                notSpaceCount = notSpaceCount + 1
                ' Remember only the first hit; the page lookup forces layout (~20 s in this
                ' document), so it is done once after the loop, not per hit.
                If firstHitRng Is Nothing Then
                    Set firstHitRng = footnote.Reference
                    firstHitIndex = footnote.index
                    firstHitAscii = asciiValue
                End If
                'Stop
            End If
            
            If asciiValue = 32 Then
                spaceCount = spaceCount + 1
            End If
        End If
    Next footnote
    
    ' Display the Count of spaces after footnote references
    'MsgBox "Number of spaces after footnote references: " & spaceCount
    ' Display debug information
    'MsgBox debugInfo
    
    ' Print the Result to the console
    'Debug.Print "Number of spaces after footnote references: " & spaceCount
    'Debug.Print debugInfo
    If Not firstHitRng Is Nothing And m_lastHint = "" Then
        ' "page" = the status-bar page (Page N of M); "printed" = the adjusted number shown
        ' on the page, which differs when numbering restarts or front matter is unnumbered.
        m_lastHint = "page " & firstHitRng.Information(wdActiveEndPageNumber) & _
            " (printed " & firstHitRng.Information(wdActiveEndAdjustedPageNumber) & _
            "), footnote " & firstHitIndex & " is followed by ASC " & firstHitAscii & _
            " instead of a space (" & notSpaceCount & " in total)"
    End If
    CountNotSpacesAfterFootnoteReferences = notSpaceCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountNotSpacesAfterFootnoteReferences | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountNotSpacesAfterFootnoteReferences"
    Resume PROC_EXIT
End Function

Private Function CountFootnotesFollowedByDigit() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim footnote As footnote
    Dim rng As Word.Range
    Dim digitCount As Long
    Dim debugInfo As String
    Dim asciiValue As Long

    ' Initialize variables
    Set Doc = ActiveDocument
    digitCount = 0
    debugInfo = "Footnote References and Following Characters (ASCII Values):" & vbCrLf
    
    ' Loop through each footnote in the document
    For Each footnote In Doc.Footnotes
        Set rng = footnote.Reference
        rng.Collapse wdCollapseEnd ' Collapse the range to the end of the footnote reference
        rng.MoveEnd wdCharacter, 1 ' Move the range to include the next character
        
        ' Get the ASCII value of the character
        asciiValue = Asc(rng.Text)
        
        ' Check if the character after the footnote reference is a digit (ASCII values 48-57)
        If asciiValue >= 48 And asciiValue <= 57 Then
            digitCount = digitCount + 1
        End If
        
        ' Add debug information
        debugInfo = debugInfo & "Footnote " & footnote.index & ": '" & rng.Text & "' (ASCII: " & asciiValue & ")" & vbCrLf
    Next footnote
    
    ' Display the Count of footnote references followed by a digit
    'MsgBox "Number of footnote references followed by a digit: " & digitCount
    
    ' Display debug information
    'MsgBox debugInfo
    'Debug.Print debugInfo
 
    ' Print the Result to the console
    'Debug.Print "Number of footnote references followed by a digit: " & digitCount
    CountFootnotesFollowedByDigit = digitCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountFootnotesFollowedByDigit | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountFootnotesFollowedByDigit"
    Resume PROC_EXIT
End Function

Private Function CountEmptyParasAfterH2() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim emptyParaCount As Long
    Dim NextPara As Word.Paragraph

    ' Initialize the Count
    emptyParaCount = 0
    
    ' Loop through each paragraph in the document
    For Each para In ActiveDocument.Paragraphs
        ' Check if the paragraph style is Heading 2
        If para.Style = ActiveDocument.Styles("Heading 2") Then
            ' Check the next paragraph
            Set NextPara = para.Range.Next(Unit:=wdParagraph, Count:=1).Paragraphs(1)
            If Not NextPara Is Nothing Then
                ' Check if the next paragraph is empty
                If Len(Trim(NextPara.Range.Text)) = 1 Then ' Adjusted to check for a single paragraph mark
                    emptyParaCount = emptyParaCount + 1
                End If
            End If
        End If
    Next para
    
    ' Print the Count to the console
    'Debug.Print "Number of empty paragraphs immediately after Heading 2: " & emptyParaCount
    CountEmptyParasAfterH2 = emptyParaCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountEmptyParasAfterH2 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountEmptyParasAfterH2"
    Resume PROC_EXIT
End Function

Private Function CountHeading1() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim heading1Count As Long

    ' Initialize the Count
    heading1Count = 0
    
    ' Loop through each paragraph in the document
    For Each para In ActiveDocument.Paragraphs
        ' Check if the paragraph style is Heading 1
        If para.Style Like "*Heading 1*" Then   'para.style = ActiveDocument.Styles("Heading 1") Then
            heading1Count = heading1Count + 1
            'Debug.Print heading1Count & "[" & Replace(para.Range.Text, vbCr, "") & "]",
        End If
    Next para

    ' Print the Count to the console
    'Debug.Print "Number of Heading 1 paragraphs: " & heading1Count
    CountHeading1 = heading1Count
    'Stop

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountHeading1 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountHeading1"
    Resume PROC_EXIT
End Function

' CountHeading2
' -------------
' Count of paragraphs styled Heading 2, read-only. Formerly bundled
' inside CountAndCreateDefinitionForH2, which also mutated the Heading 2
' style's KeepWithNext and every H2 paragraph's WidowControl/KeepTogether
' as a side effect of the test - split 2026-09-24 so this Case is a pure
' audit like every other one; the formatting fix moved to
' basTEST_aeBibleConfig.EnforceHeading2WidowControl, run via
' WordEditingConfig like the rest of the style-remediation routines.
Private Function CountHeading2() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim heading2Count As Long
    heading2Count = 0

    For Each para In ActiveDocument.Paragraphs
        If para.Style Like "*Heading 2*" Then
            heading2Count = heading2Count + 1
        End If
    Next para

    CountHeading2 = heading2Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountHeading2 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountHeading2"
    Resume PROC_EXIT
End Function

' CountActiveHyperlinks
' ---------------------
' Editorial rule: no clickable hyperlinks anywhere in the Doc. Returns
' the sum of collection-Hyperlink objects across all StoryRanges
' (MainText, Footnotes, headers/footers, etc.). Expected value is 0;
' any non-zero Result is a rule violation - operator runs
' LockHyperlinksToPalette (which calls UnlinkActiveHyperlinks) to bring
' it back to 0.
'
' Replaces CountFootnoteHyperlinks (footnote-story only, 2026-05-14)
' which itself replaced CountRedFootnoteReferences (dead, 2026-05-14).
' The no-hyperlinks-in-footnotes rule is subsumed: zero across all
' stories implies zero in footnotes.
'
' Print is the primary target; clickability is a future-mode concern
' addressed at online-edition build time, not in this Doc. See
' EDSG/01-styles.md "No clickable hyperlinks anywhere" for the
' editorial rule.
Private Function CountActiveHyperlinks() As Long
    On Error GoTo PROC_ERR

    Dim story As Word.Range
    Dim n     As Long
    n = 0
    For Each story In ActiveDocument.StoryRanges
        n = n + story.Hyperlinks.Count
    Next story
    CountActiveHyperlinks = n

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountActiveHyperlinks | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountActiveHyperlinks"
    Resume PROC_EXIT
End Function

Private Function CountTotalParagraphs() As Long
    On Error GoTo PROC_ERR

    CountTotalParagraphs = ActiveDocument.Paragraphs.Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountTotalParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountTotalParagraphs"
    Resume PROC_EXIT
End Function

Private Function CountSectionsWithDifferentFirstPage() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim sec As Word.Section
    Dim Count As Long
    Dim secIndex As Long

    Application.ScreenUpdating = False

    Set Doc = ActiveDocument
    Count = 0
    secIndex = 0

    ' Loop through each section in the document
    For Each sec In Doc.Sections
        secIndex = secIndex + 1
        ' Check if the section does not have "Different First Page" selected
        If sec.PageSetup.DifferentFirstPageHeaderFooter Then
            Count = Count + 1
            If m_lastHint = "" Then _
                m_lastHint = "Section " & secIndex & " (page " & _
                    sec.Range.Information(wdActiveEndAdjustedPageNumber) & _
                    "): DifferentFirstPageHeaderFooter=True"
        End If
    Next sec

    Application.ScreenUpdating = True
    
    'MsgBox "Number of sections with 'Different First Page' selected: " & Count
    CountSectionsWithDifferentFirstPage = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSectionsWithDifferentFirstPage | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountSectionsWithDifferentFirstPage"
    Resume PROC_EXIT
End Function

Private Function CountWhiteParagraphMarks() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim rng As Word.Range
    Dim Count As Long
    Dim firstFound As Boolean

    Set Doc = ActiveDocument
    Count = 0
    firstFound = False
    
    ' Initialize the range to search the entire document
    Set rng = Doc.Content
    
    ' Use the Find method to locate white paragraph marks
    With rng.Find
        .ClearFormatting
        .Font.Color = RGB(255, 255, 255) ' RGB value for white
        .Text = "^p"
        .Forward = True
        .Wrap = wdFindStop
        
        ' Loop through all occurrences
        Do While .Execute
            ' Check if the found paragraph mark has the white color
            If rng.Font.Color = RGB(255, 255, 255) Then
                Count = Count + 1
                ' Go to the first white paragraph mark found
                If Not firstFound Then
                    rng.Select
                    firstFound = True
                End If
            End If
        Loop
    End With
    
    ' Display the Count of white paragraph marks
    'MsgBox "Number of white paragraph marks: " & Count
    CountWhiteParagraphMarks = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountWhiteParagraphMarks | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountWhiteParagraphMarks"
    Resume PROC_EXIT
End Function

Private Function CountEmptyParasWithNoThemeColor()
    On Error GoTo PROC_ERR

' The value of wdNotThemeColor is -1. This constant indicates that no theme color is applied.
    Dim para As Word.Paragraph
    Dim rng As Word.Range
    Dim emptyParaCount As Long
    Dim themeColorUsed As Boolean
    Dim colorCounts As Object
    Dim colorKey As String

    Set colorCounts = CreateObject("Scripting.Dictionary")
    emptyParaCount = 0

    For Each para In ActiveDocument.Paragraphs
        Set rng = para.Range
        themeColorUsed = False
        
        ' Check if the paragraph is empty
        If Len(rng.Text) = 1 Then ' Only the paragraph mark
            ' Check if the theme color is used
            If rng.Font.TextColor.ObjectThemeColor <> wdNotThemeColor Then
                themeColorUsed = True
                colorKey = CStr(rng.Font.TextColor.ObjectThemeColor)
                
                If Not colorCounts.Exists(colorKey) Then
                    colorCounts.Add colorKey, 0
                End If
                
                colorCounts(colorKey) = colorCounts(colorKey) + 1
                emptyParaCount = emptyParaCount + 1
            End If
        End If
    Next para
    
    'Debug.Print "Total number of paragraphs: " & totalParaCount
    'Debug.Print "Number of empty paragraphs using theme color: " & emptyParaCount

    ' Print out the color Count for each empty paragraph
    'Dim key As Variant
    'For Each key In colorCounts.Keys
    '    Debug.Print "Theme color " & key & " used in " & colorCounts(key) & " empty paragraphs."
    'Next key
    CountEmptyParasWithNoThemeColor = emptyParaCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountEmptyParasWithNoThemeColor | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountEmptyParasWithNoThemeColor"
    Resume PROC_EXIT
End Function

Private Function CountNumberDashNumberInFootnotes() As Long
    On Error GoTo PROC_ERR

    Dim fn As footnote
    Dim regex As Object
    Dim matches As Object
    Dim matchCount As Long

    matchCount = 0

    ' Create RegExp object
    Set regex = CreateObject("VBScript.RegExp")
    With regex
        .pattern = "\b\d{1,4}-\d{1,4}\b" ' Match numbers separated by a dash (e.g., 12-34)
        .Global = True
        .IgnoreCase = True
    End With

    ' Loop through all footnotes
    For Each fn In ActiveDocument.Footnotes
        Set matches = regex.Execute(fn.Range.Text)
        matchCount = matchCount + matches.Count
    Next fn

    'MsgBox "Number of number-dash-number patterns in footnotes: " & matchCount, vbInformation
    'Debug.Print "Number of number-dash-number patterns in footnotes: " & matchCount
    CountNumberDashNumberInFootnotes = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountNumberDashNumberInFootnotes | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountNumberDashNumberInFootnotes"
    Resume PROC_EXIT
End Function

Private Function CountFindNumberDashNumber() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim searchPattern As String
    Dim userInterrupt As VbMsgBoxResult
    Dim Count As Long

    searchPattern = "[0-9]{1,}-[0-9]{1,}" ' Pattern to find number-dash-number
    Count = 0

    Set rng = ActiveDocument.Content
    With rng.Find
        .Text = searchPattern
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop

        Do While .Execute
            ' Move the selection to the found text
            rng.Select
            Count = Count + 1

            If m_lastHint = "" Then _
                m_lastHint = "page " & rng.Information(wdActiveEndPageNumber) & _
                             " : " & rng.Text
            'userInterrupt = MsgBox("Found: " & rng.Text, vbOKCancel)

            ' Check for user interruption
            'If userInterrupt = vbCancel Then
            '    MsgBox "Search interrupted. Total found: " & Count
            '    Exit Function
            'End If

            ' Collapse the range to the end of the found text
            rng.Collapse Direction:=wdCollapseEnd
            rng.End = ActiveDocument.Content.End
        
            If Count Mod 50 = 0 Then
                DoEvents  ' Keep UI responsive every 50 updates
            End If
        Loop
    End With

    CountFindNumberDashNumber = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountFindNumberDashNumber | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountFindNumberDashNumber"
    Resume PROC_EXIT
End Function

Private Function CountNonBreakingSpaces() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim Count As Long

    Set rng = ActiveDocument.Content
    rng.Find.ClearFormatting

    With rng.Find
        .Text = "^s"
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
    End With

    Count = 0
    Do While rng.Find.Execute
        Count = Count + 1
        rng.Collapse wdCollapseEnd
    
        If Count Mod 50 = 0 Then
            DoEvents  ' Keep UI responsive every 50 updates
        End If
    Loop

    CountNonBreakingSpaces = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountNonBreakingSpaces | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountNonBreakingSpaces"
    Resume PROC_EXIT
End Function

Private Function CountPeriodSpaceLeftParenthesis() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim Count As Long

    Set rng = ActiveDocument.Content
    rng.Find.ClearFormatting
    
    With rng.Find
        .Text = ". ("
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
    End With
    
    Count = 0
    Do While rng.Find.Execute
        Count = Count + 1
        rng.Collapse wdCollapseEnd
    
        If Count Mod 50 = 0 Then
            DoEvents  ' Keep UI responsive every 50 updates
        End If
    Loop
    
    CountPeriodSpaceLeftParenthesis = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountPeriodSpaceLeftParenthesis | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountPeriodSpaceLeftParenthesis"
    Resume PROC_EXIT
End Function

Private Function CountStyleWithNumberAndSpace() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim Count As Long
    Dim StyleName As String

    StyleName = "Verse marker"

    Set rng = ActiveDocument.Content
    rng.Find.ClearFormatting
    rng.Find.Style = StyleName

    With rng.Find
        .Text = "[0-9] "
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .MatchWildcards = True
    End With

    Count = 0
    Do While rng.Find.Execute
        Count = Count + 1
        rng.Collapse wdCollapseEnd
        
        If Count Mod 50 = 0 Then
            DoEvents  ' Keep UI responsive every 50 updates
        End If
    Loop

    CountStyleWithNumberAndSpace = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountStyleWithNumberAndSpace | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountStyleWithNumberAndSpace"
    Resume PROC_EXIT
End Function

Private Function CountStyleWithSpaceAndNumber() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim Count As Long
    Dim StyleName As String
    Dim firstFound As Boolean

    StyleName = "Chapter Verse marker"

    Set rng = ActiveDocument.Content
    rng.Find.ClearFormatting
    rng.Find.Style = StyleName
    firstFound = False

    With rng.Find
        .Text = " [0-9]"
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .MatchWildcards = True
    End With

    Count = 0
    Do While rng.Find.Execute
        Count = Count + 1
            If Not firstFound Then
                rng.Select
                firstFound = True
                'Stop
                Exit Do ' Exit the loop after finding the first match
            End If
        rng.Collapse wdCollapseEnd
    
        If Count Mod 50 = 0 Then
            DoEvents  ' Keep UI responsive every 50 updates
        End If
    Loop

    CountStyleWithSpaceAndNumber = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountStyleWithSpaceAndNumber | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountStyleWithSpaceAndNumber"
    Resume PROC_EXIT
End Function

'====================================================================
' Function: CountConsecutiveEmptyParagraphsNotPrecedingBreak
'
' Rule: An empty paragraph followed by a break (page / column /
' section) is permitted vertical spacing. Anything else - two or
' more consecutive empty paragraphs in a row not terminating in a
' break - is a violation introduced by an author using CRLF as
' vertical spacing.
'
' Detection: walk Document.Paragraphs, find runs of consecutive
' empty paragraphs (Range.Text length 1, paragraph mark only).
' For each run of length >= 2 ending at a content paragraph, allow
' the run iff any of the following exceptions holds:
'   1. The next content paragraph has PageBreakBefore = True.
'   2. The last empty paragraph in the run contains Chr(12) (page
'      break) or Chr(14) (column break) inline.
'   3. The last empty paragraph terminates a section (its
'      wdActiveEndSectionNumber differs from the next paragraph's).
' A run trailing the document end is always counted (no following
' content to justify it).
'
' Returns: Count of offending runs. 0 = clean.
' On first violation: m_lastHint records page and line of the run
' start, plus run length, so the FAIL line is actionable.
'
' Test: RUN_THE_TESTS(6)
'====================================================================
Private Function CountConsecutiveEmptyParagraphsNotPrecedingBreak() As Long
    On Error GoTo PROC_ERR

    Dim p As Word.Paragraph
    Dim runStartPara As Word.Paragraph
    Dim runLastPara As Word.Paragraph
    Dim runLen As Long
    Dim Count As Long

    runLen = 0
    Count = 0

    ' For Each over Paragraphs is O(n); indexed Paragraphs(i) access
    ' is O(n) per lookup and would make this loop O(n^2) - never use
    ' indexed access here on Bible-sized documents.
    For Each p In ActiveDocument.Paragraphs
        If Len(p.Range.Text) = 1 Then
            If runLen = 0 Then Set runStartPara = p
            Set runLastPara = p
            runLen = runLen + 1
        Else
            If runLen >= 2 Then
                If Not HasBreakAtRunBoundary(runLastPara, p) Then
                    Count = Count + 1
                    If m_lastHint = "" Then m_lastHint = FormatEmptyRunHint(runStartPara, runLen)
                End If
            End If
            runLen = 0
        End If
    Next p

    ' Trailing run at document end - no next content to justify it.
    If runLen >= 2 Then
        Count = Count + 1
        If m_lastHint = "" Then m_lastHint = FormatEmptyRunHint(runStartPara, runLen) & " (document end)"
    End If

    CountConsecutiveEmptyParagraphsNotPrecedingBreak = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountConsecutiveEmptyParagraphsNotPrecedingBreak | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountConsecutiveEmptyParagraphsNotPrecedingBreak"
    Resume PROC_EXIT
End Function

Private Function HasBreakAtRunBoundary(lastEmpty As Word.Paragraph, nextContent As Word.Paragraph) As Boolean
    Dim t As String

    If nextContent.PageBreakBefore Then
        HasBreakAtRunBoundary = True
        Exit Function
    End If

    t = lastEmpty.Range.Text
    If InStr(t, Chr(12)) > 0 Or InStr(t, Chr(14)) > 0 Then
        HasBreakAtRunBoundary = True
        Exit Function
    End If

    If lastEmpty.Range.Information(wdActiveEndSectionNumber) <> _
       nextContent.Range.Information(wdActiveEndSectionNumber) Then
        HasBreakAtRunBoundary = True
        Exit Function
    End If

    HasBreakAtRunBoundary = False
End Function

Private Function FormatEmptyRunHint(runStartPara As Word.Paragraph, runLen As Long) As String
    Dim r As Word.Range
    Set r = runStartPara.Range
    FormatEmptyRunHint = "Page " & r.Information(wdActiveEndAdjustedPageNumber) _
        & ", line " & r.Information(wdFirstCharacterLineNumber) _
        & ": " & runLen & " consecutive empty paragraphs"
End Function

Private Function CountDoubleTabs() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim rng As Word.Range
    Dim Count As Long

    Count = 0
    Set Doc = ActiveDocument
    Set rng = Doc.Content

    Do While rng.Find.Execute(findText:="^t^t", Forward:=True, Wrap:=wdFindStop)
        Count = Count + 1
        rng.Collapse Direction:=wdCollapseEnd ' Move the range to the end of the found text
    Loop

    CountDoubleTabs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountDoubleTabs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountDoubleTabs"
    Resume PROC_EXIT
End Function

Private Function CountSpaceFollowedByCarriageReturn() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim rng As Word.Range
    Dim Count As Long

    Count = 0
    Set Doc = ActiveDocument
    Set rng = Doc.Content

    Do While rng.Find.Execute(findText:=" ^13", Forward:=True, Wrap:=wdFindStop)
        Count = Count + 1
        If m_lastHint = "" Then m_lastHint = Left(rng.Paragraphs(1).Range.Text, 60)
        rng.Collapse Direction:=wdCollapseEnd ' Move the range to the end of the found text
    Loop

    CountSpaceFollowedByCarriageReturn = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSpaceFollowedByCarriageReturn | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountSpaceFollowedByCarriageReturn"
    Resume PROC_EXIT
End Function

' RT-146a: the text of every range of one story type (footnotes and endnotes come as one story each). Empty when the story does not exist.
Private Function StoryTextOf(ByVal wantedStory As WdStoryType) As String
    Dim rng As Word.Range
    On Error Resume Next
    Set rng = ActiveDocument.StoryRanges(wantedStory)
    If Err.Number <> 0 Then Err.Clear: Exit Function
    On Error GoTo 0
    Do While Not rng Is Nothing
        StoryTextOf = StoryTextOf & rng.Text
        Set rng = rng.NextStoryRange
    Loop
End Function

' Non-overlapping occurrences, left to right, binary compare: the count UBound(Split(haystack, needle)) gave, without
' Split's copy of the whole text into an array (2026-11-30). Binary compare matters: the module has Option Compare Text.
Private Function OccurrencesOf(ByVal haystack As String, ByVal needle As String) As Long
    Dim foundAt As Long
    If Len(haystack) = 0 Or Len(needle) = 0 Then Exit Function
    foundAt = InStr(1, haystack, needle, vbBinaryCompare)
    Do While foundAt > 0
        OccurrencesOf = OccurrencesOf + 1
        foundAt = InStr(foundAt + Len(needle), haystack, needle, vbBinaryCompare)
    Loop
End Function

' Test 104: C1 control characters and the replacement character in the body, footnote and endnote stories.
Private Function CountEncodingDamage() As Long
    On Error GoTo PROC_ERR
    Dim storyAll As String
    Dim c1Code As Long
    storyAll = StoryTextOf(wdMainTextStory) & vbCr & StoryTextOf(wdFootnotesStory) & vbCr & StoryTextOf(wdEndnotesStory)
    For c1Code = C1_FIRST_CODE To C1_LAST_CODE
        CountEncodingDamage = CountEncodingDamage + OccurrencesOf(storyAll, ChrW(c1Code))
    Next c1Code
    CountEncodingDamage = CountEncodingDamage + OccurrencesOf(storyAll, ChrW(REPLACEMENT_CHARACTER_CODE))
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountEncodingDamage | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountEncodingDamage"
    Resume PROC_EXIT
End Function

' Test 103: em dashes with a space or a no-break space right before or right after them, in the body, footnote and endnote stories.
Private Function CountSpacedEmDashes() As Long
    On Error GoTo PROC_ERR
    Dim storyAll As String
    Dim dashAt As Long
    Dim charBefore As String
    Dim charAfter As String
    storyAll = StoryTextOf(wdMainTextStory) & vbCr & StoryTextOf(wdFootnotesStory) & vbCr & StoryTextOf(wdEndnotesStory)
    ' Binary compare (2026-11-30): the module's Option Compare Text made each InStr a slow text comparison
    ' (12.3 s, now 4.6 s on the bench copy; 296 em dashes found either way).
    dashAt = InStr(1, storyAll, ChrW(EM_DASH_CODE), vbBinaryCompare)
    Do While dashAt > 0
        charBefore = "": charAfter = ""
        If dashAt > 1 Then charBefore = Mid$(storyAll, dashAt - 1, 1)
        If dashAt < Len(storyAll) Then charAfter = Mid$(storyAll, dashAt + 1, 1)
        If IsSpaceBesideDash(charBefore) Or IsSpaceBesideDash(charAfter) Then CountSpacedEmDashes = CountSpacedEmDashes + 1
        dashAt = InStr(dashAt + 1, storyAll, ChrW(EM_DASH_CODE), vbBinaryCompare)
    Loop
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSpacedEmDashes | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountSpacedEmDashes"
    Resume PROC_EXIT
End Function

Private Function IsSpaceBesideDash(ByVal oneChar As String) As Boolean
    IsSpaceBesideDash = (oneChar = " " Or oneChar = ChrW(NO_BREAK_SPACE_CODE))
End Function

' Test 101 (V-1): double spaces in the footnote and endnote stories.
Private Function CountNoteDoubleSpaces() As Long
    On Error GoTo PROC_ERR
    CountNoteDoubleSpaces = OccurrencesOf(StoryTextOf(wdFootnotesStory), "  ") + OccurrencesOf(StoryTextOf(wdEndnotesStory), "  ")
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountNoteDoubleSpaces | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountNoteDoubleSpaces"
    Resume PROC_EXIT
End Function

' Test 102 (V-2): Word's optional hyphen Chr(31) in the main story plus the footnotes; the split is kept for the FAIL hint.
Private Function CountSoftHyphens() As Long
    On Error GoTo PROC_ERR
    Dim mainCount As Long
    Dim noteCount As Long
    mainCount = OccurrencesOf(StoryTextOf(wdMainTextStory), Chr(31))
    noteCount = OccurrencesOf(StoryTextOf(wdFootnotesStory), Chr(31))
    m_softHyphenSplit = "main " & mainCount & " (baseline 7513), footnotes " & noteCount & " (baseline 41)"
    CountSoftHyphens = mainCount + noteCount
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSoftHyphens | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountSoftHyphens"
    Resume PROC_EXIT
End Function

Private Function CountDoubleSpaces() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim rng As Word.Range
    Dim doubleSpaceCount As Long

    doubleSpaceCount = 0
    Set Doc = ActiveDocument
    Set rng = Doc.Content
    
    With rng.Find
        .Text = "  " ' Double space
        .Format = False
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        
        Do While .Execute
            doubleSpaceCount = doubleSpaceCount + 1
            rng.Collapse wdCollapseEnd
        Loop
    End With
    
    CountDoubleSpaces = doubleSpaceCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountDoubleSpaces | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountDoubleSpaces"
    Resume PROC_EXIT
End Function

'=========================================================================
' CountSpaceBeforePunctuation  (Test 90)
'
' Rule: no space immediately before a closing punctuation mark anywhere
' in the document - , . : ; ! ? or a closing paren. Caught as a recurring
' typo pattern during R15 WEBU review (Isaiah 36:1, 39:3 both had
' "King Hezekiah , Sennacherib"/"King Hezekiah , and asked" - a stray
' space left behind by an edit). Opening marks ("(", curly open-quotes)
' and apostrophes are deliberately NOT checked here - a space before
' those is often legitimate, and apostrophe-spacing is already covered
' by the separate contractions tests (56-65).
'
' Returns Long Count of violations. Expected = 0. First violation
' populates m_lastHint with the offending mark and page/snippet context,
' so a FAIL is immediately actionable with Word's own Find (Ctrl+F,
' paste the snippet) - same convention as every other Count* test here.
'=========================================================================
Private Function CountSpaceBeforePunctuation() As Long
    On Error GoTo PROC_ERR

    Dim Doc As Document
    Dim rng As Word.Range
    Dim Count As Long
    Dim marks As Variant
    Dim i As Long

    marks = Array(",", ".", ":", ";", "!", "?", ")")
    Count = 0
    Set Doc = ActiveDocument

    For i = 0 To UBound(marks)
        Set rng = Doc.Content

        With rng.Find
            .Text = " " & marks(i)
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = False
            .MatchWholeWord = False
            .MatchWildcards = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
        End With

        Do While rng.Find.Execute
            Count = Count + 1
            If m_lastHint = "" Then
                m_lastHint = "page " & rng.Information(wdActiveEndPageNumber) & _
                    ": space before '" & marks(i) & "' - " & Left(rng.Paragraphs(1).Range.Text, 60)
            End If
            rng.Collapse wdCollapseEnd

            If Count Mod 50 = 0 Then DoEvents  ' Keep UI responsive every 50 updates
        Loop
    Next i

    CountSpaceBeforePunctuation = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSpaceBeforePunctuation | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountSpaceBeforePunctuation"
    Resume PROC_EXIT
End Function

'=========================================================================
' CountSequentialVerseNumberViolations  (Test 91)
'
' Thin wrapper delegating to basVerseStructureAudit.FindSequentialVerseNumberViolations
' (feedback_class_encapsulation: stateless specs stay in modules) - the
' fifth CVM/VM integrity invariant, validating marker CONTENT (does every
' VerseText paragraph's parsed verse number match an expected-next-verse
' counter, per chapter) rather than just presence/Count like Tests
' 82/83/87. See rvw/Bug_jeremiah_37_10_stray_cvm_marker_2026-10-04.md and
' rvw/Plan_cvm_content_validation_2026-10-04.md for the full design and
' why neither existing check could have caught the real defect that
' motivated this one. Expected = 0, deliberately not a hardcoded
' per-edition verse Count (see the plan's section 4a) - i18n-ready by
' construction.
'=========================================================================
Private Function CountSequentialVerseNumberViolations() As Long
    On Error GoTo PROC_ERR
    Dim violationCount As Long
    Dim hint As String
    basVerseStructureAudit.FindSequentialVerseNumberViolations violationCount, hint, True
    If m_lastHint = "" Then
        If violationCount > 0 Then
            m_lastHint = hint & " - see rpt\SequentialVerseNumberViolations.txt for the full list"
        Else
            m_lastHint = "0 sequential-verse-number violations found"
        End If
    End If
    CountSequentialVerseNumberViolations = violationCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSequentialVerseNumberViolations | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountSequentialVerseNumberViolations"
End Function

' Function to Count occurrences of a substring in a string
Private Function CountOccurrences(ByVal text As String, ByVal substring As String) As Long
    Dim pos, Count As Long
    pos = 1
    Count = 0
    Do While InStr(pos, text, substring) > 0
        pos = InStr(pos, text, substring) + Len(substring)
        Count = Count + 1
    Loop
    
    CountOccurrences = Count
End Function

' Count double spaces inside shapes, including those within groups, with error handling
Private Function CountDoubleSpacesInShapes() As Long
    Dim Doc As Document
    Dim shp As shape
    Dim groupShp As shape
    Dim doubleSpaceCount As Long

    doubleSpaceCount = 0
    Set Doc = ActiveDocument
    
    On Error Resume Next  ' Ignore errors and continue
    For Each shp In Doc.Shapes
        Call ProcessShape(shp, doubleSpaceCount)
    Next shp
    On Error GoTo 0  ' Turn off error handling
    
    ' Display the Count of double spaces in shapes
    CountDoubleSpacesInShapes = doubleSpaceCount
End Function

Private Sub ProcessShape(ByVal shp As shape, ByRef doubleSpaceCount As Long)
    Dim textRange As Word.Range
    Dim shapeText As String
    
    ' Check if the shape has a text frame
    If shp.Type = msoGroup Then
        ' Process each shape within the group
        Dim groupShp As shape
        For Each groupShp In shp.GroupItems
            Call ProcessShape(groupShp, doubleSpaceCount)
        Next groupShp
    Else
        If Not shp.TextFrame Is Nothing Then
            If shp.TextFrame.HasText Then
                ' Get the text range within the shape
                Set textRange = shp.TextFrame.textRange
                ' Get the text content of the shape
                shapeText = textRange.Text
                ' Count double spaces in the shape's text
                doubleSpaceCount = doubleSpaceCount + CountOccurrences(shapeText, "  ")
            End If
        ElseIf Not shp.TextFrame2 Is Nothing Then
            If shp.TextFrame2.HasText Then
                ' Get the text range within the shape
                Set textRange = shp.TextFrame2.textRange
                ' Get the text content of the shape
                shapeText = textRange.Text
                ' Count double spaces in the shape's text
                doubleSpaceCount = doubleSpaceCount + CountOccurrences(shapeText, "  ")
            End If
        End If
    End If
End Sub

'===============================================================================
' Procedure : CountNumericOrdinals
' Author    : Peter Ennis
'
' Purpose   :
'   Counts numeric ordinal abbreviations in the active Word document
'   (e.g., 1st, 2nd, 3rd, 4th, etc.), where the ordinal suffix is formatted
'   as superscript.
'
'   Only the suffix characters are counted:
'       st, nd, rd, th
'
'   The numeric portion itself is not counted.
'
' Design    :
'   This routine is optimized for very large documents (e.g., Bible or
'   scholarly texts) containing thousands of numeric references such as
'   chapter and verse numbers.
'
'   To ensure acceptable performance and prevent "Word Not Responding"
'   behavior, the code:
'     - Searches ONLY for superscripted ordinal suffixes (rare text)
'     - Avoids character-by-character scanning
'     - Avoids wildcard searches combined with formatting
'     - Uses Word's Find engine in its most efficient configuration
'
' Method    :
'   1. Iterates through the literal suffixes: "st", "nd", "rd", "th"
'   2. Uses Find with formatting enabled to locate superscripted matches
'   3. Verifies the immediately preceding character is a digit (0-9)
'   4. Tallies counts per suffix and maintains a grand total
'
' Review Mode:
'   Controlled by the Boolean variable "showReview" within the procedure.
'
'     True  - Each found ordinal is selected and displayed with a Yes/No
'             confirmation dialog for manual review.
'     False - Silent, high-performance counting only (recommended for
'             large documents and required when called from the test
'             runner via GetPassFail).
'
' Output    :
'   Returns the grand total as a Long for the Test 79 framework slot.
'   Sets m_lastHint to "page <N> : <digit><suffix>" on the first match
'   so the standard FAIL hint emission in RunTest points the operator
'   at the first offender.
'
' Notes     :
'   - Superscript formatting is required for a match.
'   - Non-superscript ordinals are intentionally ignored.
'   - Roman numerals and spelled-out ordinals (e.g., "first") are not matched.
'   - The document is not modified.
'
'===============================================================================
Private Function CountNumericOrdinals() As Long
    On Error GoTo PROC_ERR

    Dim cntST As Long, cntND As Long, cntRD As Long, cntTH As Long
    Dim total As Long
    Dim showReview As Boolean

    ' ===== TOGGLE REVIEW MODE =====
    showReview = False
    ' ==============================

    Application.ScreenUpdating = False
    Application.StatusBar = "Counting numeric ordinals..."

    Dim suffixes As Variant
    suffixes = Array("st", "nd", "rd", "th")

    Dim Doc As Document
    Set Doc = ActiveDocument

    Dim i As Long
    For i = LBound(suffixes) To UBound(suffixes)

        Application.StatusBar = "Scanning superscript '" & suffixes(i) & "'..."
        DoEvents

        Dim rng As Word.Range
        Set rng = Doc.Content

        With rng.Find
            .ClearFormatting
            .Text = suffixes(i)
            .MatchWildcards = False
            .Forward = True
            .Wrap = wdFindStop
            .Format = True
            .Font.Superscript = True   ' REQUIRED
        End With

        Do While rng.Find.Execute

            ' Check preceding character ONLY
            If rng.Start > Doc.Content.Start Then
                If Doc.Range(rng.Start - 1, rng.Start).Text Like "[0-9]" Then

                    Select Case suffixes(i)
                        Case "st": cntST = cntST + 1
                        Case "nd": cntND = cntND + 1
                        Case "rd": cntRD = cntRD + 1
                        Case "th": cntTH = cntTH + 1
                    End Select

                    total = total + 1

                    If m_lastHint = "" Then _
                        m_lastHint = "page " & rng.Information(wdActiveEndPageNumber) & _
                                     " : " & Doc.Range(rng.Start - 1, rng.End).Text

                    If showReview Then
                        rng.Select
                        If MsgBox("Found ordinal: " & _
                                  Doc.Range(rng.Start - 1, rng.End).Text & vbCrLf & _
                                  "Continue?", _
                                  vbYesNo + vbQuestion, _
                                  "Review Ordinal") = vbNo Then GoTo Done
                    End If
                End If
            End If

            rng.Collapse wdCollapseEnd
            DoEvents   ' keeps Word responsive
        Loop
    Next i

Done:
    Application.ScreenUpdating = True
    Application.StatusBar = False

    'Debug.Print _
        "Numeric Ordinal Suffix Counts:" & vbCrLf & _
        "st: " & cntST, "nd: " & cntND, "rd: " & cntRD; "th: " & cntTH, "TOTAL: " & total

    CountNumericOrdinals = total

PROC_EXIT:
    Exit Function
PROC_ERR:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Debug.Print "ERROR in aeBibleClass.CountNumericOrdinals | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    NoteFunctionError "CountNumericOrdinals"
    Resume PROC_EXIT
End Function

