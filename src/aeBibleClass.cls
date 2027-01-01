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
Private Const CARTS As Long = 52    ' Contraction Array RunTest Start
Private UnicodeString As String        ' A string of up to 3 code points
Private UnicodeLabelU As String        ' The UnicodeString label in U+ form
Private OneVersePerPara As Boolean     ' Main branch has this set True and v59 or other branch set False
Private m_ReportBuf As String          ' Accumulates TestReport lines; flushed once at end of run
Private m_lapRunStart As Double        ' Timer at the start of the run (LogTestLap)
Private m_verseScanDone As Boolean     ' True after EnsureVerseMarkerCounts has walked the Doc this run
Private m_verseMarkerCount As Long     ' Count of "Verse marker"-styled runs found in VerseText paragraphs
Private m_chapterVerseMarkerCount As Long  ' Count of "Chapter Verse marker"-styled runs found in VerseText paragraphs
Private m_HintArray(1 To MaxTests) As String  ' Per-test first-hit hint; printed in RunTest on FAIL
Private m_ErrorArray(1 To MaxTests) As String  ' per test: its function error, listed after the summary line (owner bug 2026-12-27)

' The test list (R1217-19 MP-2, owner decisions MPD-1 and MPD-3, 2026-12-31): data/tests.tsv and data/tests.<tag>.txt beside the
' docm hold each test's expected value, condition, report label, description and fixed First-hit hint (LoadTestList).
Private Const TEST_DATA_FOLDER As String = "data"
Private Const TEST_LIST_FILE As String = "tests.tsv"
Private Const TEST_TEXT_STEM As String = "tests."
Private Const TEST_TEXT_TAG As String = "en-US"
Private Const TEST_TEXT_EXTENSION As String = ".txt"
Private Const TEST_LIST_COLUMNS As Long = 5         ' number, expected, condition, call, label
Private Const COLUMN_NUMBER As Long = 0
Private Const COLUMN_EXPECTED As Long = 1
Private Const COLUMN_CONDITION As Long = 2
Private Const COLUMN_LABEL As Long = 4
Private Const NO_CONDITION As String = "-"
Private Const CONDITION_ONE_VERSE As String = "OneVersePerPara"
Private Const HINT_SUFFIX As String = ".hint"
Private Const HINT_SPLIT As String = "{split}"
Private Const LABEL_CONTRACTION As String = "{contraction}"
Private Const LABEL_UNICODE_LABEL As String = "{unicodeLabel}"
Private Const LABEL_UNICODE_STRING As String = "{unicodeString}"
Private m_TestCondition(1 To MaxTests) As String
Private m_TestLabel(1 To MaxTests) As String
Private m_TestText As Object                         ' tests.<tag>.txt as a Scripting.Dictionary; Nothing until read

' The test families (R1217-19 MP-3b; classes since MPD-10, owner 2026-12-31: test code stays in classes,
' EDSG/12-module-vs-class.md). Made once in Class_Initialize (MakeTestFamilies); DispatchTest calls their tests, and all of
' them write the hint and function error of a test into the one m_testState that GetPassFail reads.
Private m_testState As aeTestStateClass
Private m_notesTests As aeTestsNotesClass
Private m_headersTests As aeTestsHeadersClass
Private m_textTests As aeTestsTextClass
Private m_paragraphsTests As aeTestsParagraphsClass
Private m_stylesTests As aeTestsStylesClass
'==================================================================

Private Sub Class_Initialize()
    MakeTestFamilies              ' first: every PROC_ERR below notes its error in m_testState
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
    m_testState.NoteFunctionError "Class_Initialize"
    Resume PROC_EXIT
End Sub

' The shared test state and one instance of every test family, each told to use that state.
Private Sub MakeTestFamilies()
    Set m_testState = New aeTestStateClass
    Set m_notesTests = New aeTestsNotesClass
    m_notesTests.UseState m_testState
    Set m_headersTests = New aeTestsHeadersClass
    m_headersTests.UseState m_testState
    Set m_textTests = New aeTestsTextClass
    m_textTests.UseState m_testState
    Set m_paragraphsTests = New aeTestsParagraphsClass
    m_paragraphsTests.UseState m_testState
    Set m_stylesTests = New aeTestsStylesClass
    m_stylesTests.UseState m_testState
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
    m_testState.NoteFunctionError "Class_Terminate"
    Resume PROC_EXIT
End Sub

Public Property Get TheBibleClassTests(Optional ByVal varDebug As Variant) As Long
    Dim bFullSuite As Boolean
    On Error GoTo PROC_ERR
    PrepareTestSession
    ' A full suite: no argument, or one that is not a test number (a single test is an Integer).
    bFullSuite = IsMissing(varDebug)
    If Not bFullSuite Then bFullSuite = (VarType(varDebug) <> vbInteger)
    If Not SuiteMayStart(bFullSuite) Then
        TheBibleClassTests = -1
        GoTo PROC_EXIT
    End If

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
    m_testState.NoteFunctionError "TheBibleClassTests"
    Resume PROC_EXIT
End Property

' The start of every run (full suite or single test): keep Windows awake (released at the PROC_EXIT of TheBibleClassTests),
' warn on battery, and stop when Show/Hide is off.
Private Sub PrepareTestSession()
    Debug.Print "keep-awake: " & IIf(StartKeepAwake, "ON", "FAILED (the machine may sleep on its idle timer)")
    ' keep-awake does not stop Modern Standby on battery: 2026-10-18 an unattended full run on battery
    ' entered standby three times (one stall of 9,140 s) and ran about 3x slower. Plug in for long runs.
    If InStr(PowerStateLabel, "BATTERY") > 0 Then Debug.Print "WARNING: running on BATTERY (" & PowerStateLabel & _
        ") - the screen turns off and Windows enters Modern Standby despite keep-awake, and the CPU is throttled; " & _
        "plug in AC for a full run."
    If Not CheckShowHideStatus Then
        ' Make sure all hidden characters are visible
        Debug.Print "Show/Hide is NOT set!"; " ["; "HALT!"; "]"
        Stop
    End If
End Sub

' False, with the reason on the Immediate window, when a full suite must not start; always True for a single test.
' A full-suite run takes 15-20+ minutes, but an approved-style Priority/UnhideWhenUsed drift (Tests 77/78, "Default Paragraph
' Font" re-surfacing after any run touches it - see CountApprovedStylesWithUnhideWhenUsedOn's header comment) is only ever
' discovered at Test 77, near the end. Check it here instead, using the exact same Count functions Tests 77/78 use, so a run
' that would fail those two bails in seconds, not after the full suite. Skipped for single-test runs (RUN_THE_TESTS(77) etc.) -
' gating those would make it impossible to debug 77/78 directly.
Private Function SuiteMayStart(ByVal bFullSuite As Boolean) As Boolean
    If Not bFullSuite Then
        SuiteMayStart = True
        Exit Function
    End If
    ' Full suite refuses to start on battery (owner decision 2026-10-18): on battery the screen and
    ' Windows go to Modern Standby despite keep-awake (a 9,140 s stall in one run) and the CPU is
    ' throttled (about 3x slower), so the run is slow and its timings are meaningless. Single-test
    ' runs are still allowed (they print the warning of PrepareTestSession).
    If InStr(PowerStateLabel, "BATTERY") > 0 Then
        Debug.Print "HALT - full suite refused: running on BATTERY (" & PowerStateLabel & "). Plug in AC and run again."
        Debug.Print "Running on battery (" & PowerStateLabel & ")." & vbCrLf & vbCrLf & _
               "A full run takes up to an hour: on battery Windows enters Modern Standby despite keep-awake " & _
               "and the CPU is throttled, so the run stalls or crawls and its timings are meaningless." & vbCrLf & vbCrLf & _
               "Plug in AC power and run again."; " ["; "HALT - full suite refused (battery)"; "]"
        Exit Function
    End If
    If Not CheckApprovedStylesReady Then
        Debug.Print "HALT - full suite skipped: approved-style Priority/UnhideWhenUsed drift detected (would fail Tests 77/78):"
        Debug.Print "  " & m_testState.TestHint
        Debug.Print "Approved-style Priority/UnhideWhenUsed drift detected - " & _
               "this would fail Tests 77/78." & vbCrLf & vbCrLf & _
               m_testState.TestHint & vbCrLf & vbCrLf & _
               "(Full suite skipped)"; " ["; "HALT - full suite skipped"; "]"
        Exit Function
    End If
    SuiteMayStart = True
End Function

Private Function CheckShowHideStatus() As Boolean
    CheckShowHideStatus = ActiveWindow.View.ShowAll
End Function

' Pre-flight check for the full-suite gate above - reuses Tests 77/78's own
' Count functions directly, so this can never drift out of sync with what
' those tests actually check. True = clean (both counts are 0).
Private Function CheckApprovedStylesReady() As Boolean
    CheckApprovedStylesReady = (m_stylesTests.CountApprovedStylesWithUnhideWhenUsedOn = 0) _
        And (m_stylesTests.CountApprovedStylesWithWrongPriority = 0)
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
    m_testState.NoteFunctionError "FileNameStartsWithV59"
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
    m_testState.TestHint = ""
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
    m_testState.NoteFunctionError "InitializeGlobalResultArrayToMinusOne"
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
    m_testState.NoteFunctionError "ConvertToOneBasedArray"
    Resume PROC_EXIT
End Function

' Test 97: the theme font slots and the style font slots together (both from basDocmHygiene; 0 = clean).
Private Function CountThemeAndStyleSlotFontsOutsideAllowlist() As Long
    CountThemeAndStyleSlotFontsOutsideAllowlist = CountThemeFontsOutsideAllowlist + CountStyleSlotFontsOutsideAllowlist
End Function

' Sets the report file and reads the test list. False stops the run: a missing or malformed list is reported on the Immediate
' window and no test runs.
Private Function Expected1BasedArray() As Boolean
    Dim Doc As Document

    On Error GoTo PROC_ERR

    Set Doc = ActiveDocument
    If Len(Doc.Path) = 0 Then
        Debug.Print "ActiveDocument has not been saved. Cannot set TestReportFileName."
        Stop
        Exit Function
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
    
    ' The expected values, conditions and labels are in data/tests.tsv (R1217-19 MP-2); its comment lines keep the baseline
    ' history that stood here above the old Array.
    Expected1BasedArray = LoadTestList(Doc.Path)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.Expected1BasedArray | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "Expected1BasedArray"
    Resume PROC_EXIT
End Function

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
    m_testState.NoteFunctionError "MakeSkipTestArray"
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
    m_testState.NoteFunctionError "IsSkipTest"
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
    m_testState.NoteFunctionError "HexToUnicodeLabel"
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
    m_testState.NoteFunctionError "MakeUnicodeSeq"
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
    m_testState.NoteFunctionError "ContractionArrayU"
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
    m_testState.NoteFunctionError "CreateContractionArray"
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
    m_testState.NoteFunctionError "LogMessage"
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
    m_testState.NoteFunctionError "GenerateSessionID"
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
    m_testState.NoteFunctionError "RunTotalTimeTestSession"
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
    m_testState.NoteFunctionError "DebugAndReportHeader"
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
    Dim objComponent As Object
    startTime = Timer           ' the start time of the run
    On Error GoTo PROC_ERR
    Set objComponent = ThisDocument.VBProject.VBComponents
    Debug.Print "RunBibleClassTests"
    If IsMissing(varDebug) Then
        Debug.Print , "varDebug IS missing so blnDebug of RunBibleClassTests is set to False"
        Debug.Print , "DEBUGGING IS OFF"
    ElseIf varDebug = "varDebug" Then
        Debug.Print , "varDebug = " & """varDebug""" & " and IS NOT missing so blnDebug is set to True"
        Debug.Print , "NOW DEBUGGING..."
    ElseIf VarType(varDebug) = vbInteger And OneTest <> 0 Then
        Debug.Print ">>Running Test "
    End If
    If MsgBox("Run Bible Class Tests", vbYesNo + vbQuestion, "RunBibleClassTests") = vbNo Then
        Debug.Print ">>>RunBibleClassTests = NO"
        Exit Function
    End If
    Debug.Print ">>>RunBibleClassTests = YES"
    If Not PrepareTestArrays Then Exit Function
    DebugAndReportHeader
    If OneTest <> 0 Then
        m_lapRunStart = Timer   ' single test: lap appended to rpt/TestLaps.txt, file not restarted
        Call RunTest(OneTest)
        Exit Function
    End If
    StartFullRunReport
    RunAllTests
    FinishFullRun startTime
    RunBibleClassTests = True
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.RunBibleClassTests | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "RunBibleClassTests"
    Resume PROC_EXIT
End Function

' The arrays of a run: results at -1, the skip list, the test list (False when it cannot be read: the run stops) and the
' contractions of Tests 52 to 65.
Private Function PrepareTestArrays() As Boolean
    Call InitializeGlobalResultArrayToMinusOne
    Call MakeSkipTestArray
    If Not Expected1BasedArray Then Exit Function
    Call CreateContractionArray
    PrepareTestArrays = True
End Function

' A line to the Immediate window and, in a full run, to the report.
Private Sub PrintAndReport(ByVal sLine As String)
    Debug.Print sLine
    If TestReportFlag And OneTest = 0 Then BufAppend sLine
End Sub

' The head of the report of a full run: the lap file restarted, the column ruler, the column names, the tested document.
Private Sub StartFullRunReport()
    Call StartTestLaps
    If TestReportFlag And OneTest = 0 Then BufAppend "1234567890123412345678901234123456789012341234567890123412345678901234"
    If TestReportFlag And OneTest = 0 Then BufAppend "Pass/Fail" & Space(5) & "Copy ()" & Space(7) & "Test Num" & Space(6) & _
        "Result" & Space(8) & "Expected" & Space(6) & "Function"
    PrintAndReport TestedDocumentLine
End Sub

' Every test in number order. Tests 42 and 51 keep their old skip check (SkipTestArray). Tests 74-86 ran together in a full
' suite for the first time as of the 2026-09-13 fix (they were previously unreachable - see the 2026-09-13 review). DoEvents
' after them lets Word's message pump and COM cleanup keep up across this COM-heavy tail instead of letting pressure build
' unchecked; the same after Tests 87 and 94 to 108.
Private Sub RunAllTests()
    Dim TestNum As Long
    For TestNum = 1 To MaxTests
        If TestHasSkipCheck(TestNum) And IsSkipTest(TestNum) Then
            Call RunTest(TestNum, "SKIP")
        Else
            RunTest (TestNum)
        End If
        If TestYieldsAfter(TestNum) Then DoEvents
    Next TestNum
End Sub

Private Function TestHasSkipCheck(ByVal TestNum As Long) As Boolean
    Select Case TestNum
    Case 42, 51: TestHasSkipCheck = True
    End Select
End Function

Private Function TestYieldsAfter(ByVal TestNum As Long) As Boolean
    Select Case TestNum
    Case 74 To 87, 94 To 108: TestYieldsAfter = True
    End Select
End Function

' The tail of the report of a full run: the runtime, the summary, the failed tests, the lap log state, the tested document, the
' time, the class version and the Word build; then the report is written.
Private Sub FinishFullRun(ByVal startTime As Double)
    Dim TheTotalRuntime As String
    Dim sFailed As String
    ' The runtime in seconds and hundredths of a second
    TheTotalRuntime = Format(Timer - startTime, "0.00")
    Debug.Print "The Total Runtime: " & TheTotalRuntime & " seconds"
    If TestReportFlag And OneTest = 0 Then Call RunTotalTimeTestSession(TheTotalRuntime)
    If TestReportFlag And OneTest = 0 Then BufAppend "The Total Runtime: " & TheTotalRuntime & " seconds"
    PrintAndReport ResultSummaryLine
    sFailed = FailedTestsLines
    If Len(sFailed) > 0 Then PrintAndReport sFailed
    PrintAndReport LapWriteSummaryLine
    PrintAndReport TestedDocumentLine
    PrintAndReport LogMessage("Completed")
    PrintAndReport "BibleClass VERSION: " & BibleClassVERSION
    PrintAndReport "BibleClass VERSION_DATE: " & BibleClassVERSION_DATE
    PrintAndReport LogWordBuildInfo
    If TestReportFlag And OneTest = 0 Then FlushReportBuf
    PrintAuditReminder
End Sub

' Full-suite-only reminder (2026-09-16, still valid after adding Test 87 the same day) - AuditVerseMarkerStructure
' (basVerseStructureAudit.bas) is NOT one of the tests just run: it does a canonical per-chapter B/C/V check RUN_THE_TESTS
' cannot. Tests 82/83 only sum whole-document totals, and Test 87 (CountMarkerStyleOutsideVerseText) only catches a
' marker-styled run parented under the wrong paragraph style - neither is a substitute for AuditVerseMarkerStructure's
' per-chapter canonical cross-reference (see rvw/Bug_docm_verse_export_skip_duplicate_2026-09-16.md). Release process:
' adaept5tudio/docs/aeBibleClass-word-addin-conversion-plan.md section 10.5/6a.
Private Sub PrintAuditReminder()
    Debug.Print "Note: AuditVerseMarkerStructure is Test 94 (automated 2026-10-16); Tests 82/83 run in the full suite " & _
        "(un-skipped 2026-10-17), so a complete RUN_THE_TESTS covers them."
End Sub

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
    m_testState.NoteFunctionError "LogWordBuildInfo"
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
    m_testState.NoteFunctionError "U"
    Resume PROC_EXIT
End Function

'====================================================================
' Function: GetTestDescription
'
' Purpose:
'   The one-line description of a test, printed under its PASS/FAIL line in
'   RUN_THE_TESTS output and rpt/TestReport.txt. The text is in
'   data/tests.<tag>.txt beside the docm (R1217-19 MP-2, 2026-12-31): the
'   key is the test number. Returns "" for a test with no description;
'   callers then print no line. Public: tools/word-com/compile-check.vbs
'   calls it as its compile probe.
'====================================================================
Public Function GetTestDescription(num As Long) As String
    GetTestDescription = TestText(CStr(num))
End Function

Private Function GetPassFail(TestNum As Long) As Boolean
    On Error GoTo PROC_ERR
    
    ' Set explicit skip if the test is skipped
    If IsSkipTest(TestNum) Then
        GetPassFailArray(TestNum) = "SKIP!!!!"
        Exit Function
    End If

    m_testState.ClearTestState              ' no hint and no function error before calling any Count function (aeTestStateClass)
    m_ErrorArray(TestNum) = ""

    RunTestFunction TestNum

    ' If any Count function errored, override Result with sentinel so test shows FAIL
    If m_testState.FunctionErrorRaised Then
        ResultArray(TestNum) = -1
        m_ErrorArray(TestNum) = m_testState.LastFunctionError
        m_HintArray(TestNum) = "function error: " & m_testState.LastFunctionError
        If Len(m_testState.TestHint) > 0 Then m_HintArray(TestNum) = m_HintArray(TestNum) & " | " & m_testState.TestHint
        Debug.Print "!! Test " & TestNum & " Result overridden to -1 (function error: " & m_testState.LastFunctionError & ")"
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
    m_testState.NoteFunctionError "GetPassFail"
    Resume PROC_EXIT
End Function

' Runs the test's function (unless its condition is off) and keeps its First-hit hint: the function's own, or the fixed
' hint of tests.<tag>.txt (Tests 94 to 109; {split} is the main and footnote counts of Test 102).
Private Sub RunTestFunction(ByVal TestNum As Long)
    Dim sHint As String
    If TestNum < 1 Or TestNum > MaxTests Then
        Debug.Print "TestNum = " & TestNum & " >The test number is outside the accepted range"
        Exit Sub
    End If
    If Not TestApplies(TestNum) Then Exit Sub
    DispatchTest TestNum
    m_HintArray(TestNum) = m_testState.TestHint
    sHint = TestText(TestNum & HINT_SUFFIX)
    If Len(sHint) > 0 Then m_HintArray(TestNum) = Replace(sHint, HINT_SPLIT, m_testState.SoftHyphenSplit)
End Sub

' The one place that names each test's function (R1217-19 MP-2, owner decision MPD-1 A): one line per test. The column
' "call" of data/tests.tsv names the same expression (tools/check-test-list.mjs); the VBA ratchet counts a one-line Case
' as table data, not as procedure length.
Private Sub DispatchTest(ByVal TestNum As Long)
    Select Case TestNum
    Case 1: ResultArray(TestNum) = m_textTests.CountDoubleSpaces
    Case 2: ResultArray(TestNum) = m_textTests.CountDoubleSpacesInShapes
    Case 3: ResultArray(TestNum) = m_textTests.CountSpaceFollowedByCarriageReturn
    Case 4: ResultArray(TestNum) = m_textTests.CountDoubleTabs
    Case 5: ResultArray(TestNum) = m_stylesTests.CountApprovedStylesInGallery
    Case 6: ResultArray(TestNum) = m_paragraphsTests.CountConsecutiveEmptyParagraphsNotPrecedingBreak
    Case 7: ResultArray(TestNum) = m_stylesTests.CountStyleWithSpaceAndNumber
    Case 8: ResultArray(TestNum) = m_stylesTests.CountStyleWithNumberAndSpace
    Case 9: ResultArray(TestNum) = m_textTests.CountPeriodSpaceLeftParenthesis
    Case 10: ResultArray(TestNum) = m_textTests.CountNonBreakingSpaces
    Case 11: ResultArray(TestNum) = m_textTests.CountFindNumberDashNumber
    Case 12: ResultArray(TestNum) = m_notesTests.CountNumberDashNumberInFootnotes
    Case 13: ResultArray(TestNum) = CountEmptyParasWithNoThemeColor
    Case 14: ResultArray(TestNum) = CountWhiteParagraphMarks
    Case 15: ResultArray(TestNum) = CountSectionsWithDifferentFirstPage
    Case 16: ResultArray(TestNum) = CountTotalParagraphs
    Case 17: ResultArray(TestNum) = CountActiveHyperlinks
    Case 18: ResultArray(TestNum) = CountHeading1
    Case 19: ResultArray(TestNum) = m_paragraphsTests.CountEmptyParasAfterH2
    Case 20: ResultArray(TestNum) = m_notesTests.CountFootnotesFollowedByDigit
    Case 21: ResultArray(TestNum) = m_notesTests.CountNotSpacesAfterFootnoteReferences
    Case 22: ResultArray(TestNum) = m_paragraphsTests.CountWhitespacePaddedEmptyParagraphs
    Case 23: ResultArray(TestNum) = m_paragraphsTests.CountDeleteEmptyParagraphsBeforeHeading2
    Case 24: ResultArray(TestNum) = m_notesTests.CountFootnoteReferences
    Case 25: ResultArray(TestNum) = m_notesTests.CountFootnoteReferenceColors
    Case 26: ResultArray(TestNum) = m_headersTests.CheckAllHeaders("Empty")
    Case 27: ResultArray(TestNum) = m_headersTests.CheckAllHeaders("NotEmpty")
    Case 28: ResultArray(TestNum) = m_headersTests.CountTabFollowedByParagraphMarkInHeaders
    Case 29: ResultArray(TestNum) = m_headersTests.CountParagraphsWithoutTabInHeaders
    Case 30: ResultArray(TestNum) = m_headersTests.CountHeaderStyleUsage
    Case 31: ResultArray(TestNum) = m_headersTests.CountParagraphMarksPerHeaderSection
    Case 32: ResultArray(TestNum) = m_textTests.CountLinefeed
    Case 33: ResultArray(TestNum) = m_textTests.CountLinefeed(" ")
    Case 34: ResultArray(TestNum) = m_textTests.CountManualLineBreaksAndWithSpace
    Case 35: ResultArray(TestNum) = m_textTests.CountManualLineBreaksAndWithSpace(" ")
    Case 36: ResultArray(TestNum) = m_headersTests.CountFooterParagraphsWithFooterStyle
    Case 37: ResultArray(TestNum) = CountDocTabOnlyParagraphs
    Case 38: ResultArray(TestNum) = m_paragraphsTests.CountEmptyParagraphs
    Case 39: ResultArray(TestNum) = CountParagraphMarks_ArialBlack
    Case 40: ResultArray(TestNum) = CountParagraphMarks_ArialBlackDarkRed
    Case 41: ResultArray(TestNum) = Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed
    Case 42: ResultArray(TestNum) = m_notesTests.CountBoldFootnotesWordLevel
    Case 43: ResultArray(TestNum) = CountParagraphMarksWithDarkRedFormatting
    Case 44: ResultArray(TestNum) = m_stylesTests.AuditNonPaletteStyleColors
    Case 45: ResultArray(TestNum) = m_stylesTests.CountUnapprovedVisibleStyles
    Case 46: ResultArray(TestNum) = m_stylesTests.AuditBookHyperlinkStyling
    Case 47: ResultArray(TestNum) = m_headersTests.CountTabOnlyParagraphs("Footer")
    Case 48: ResultArray(TestNum) = m_stylesTests.AuditLiberationSansNarrowStyleDetails
    Case 49: ResultArray(TestNum) = m_stylesTests.CountAuditStyles_ToFile
    Case 50: ResultArray(TestNum) = m_headersTests.SummarizeHeaderFooterAuditToFile
    Case 51: ResultArray(TestNum) = CountHeading2
    Case 52: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 53: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 54: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 55: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 56: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 57: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 58: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 59: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 60: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 61: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 62: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 63: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 64: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 65: ResultArray(TestNum) = CountContraction(ContractionArrayU(TestNum - CARTS + 1))
    Case 66: ResultArray(TestNum) = CountUnicodeSequence(&H20, &H2019)
    Case 67: ResultArray(TestNum) = CountUnicodeSequence(&H20, &H201D)
    Case 68: ResultArray(TestNum) = CountUnicodeSequence(&H202F, &H2019)
    Case 69: ResultArray(TestNum) = CountUnicodeSequence(&H202F, &H201D)
    Case 70: ResultArray(TestNum) = CountUnicodeSequence(&H201C, &H2018, &H201C)
    Case 71: ResultArray(TestNum) = CountUnicodeSequence(&H201D, &H2019, &H201D)
    Case 72: ResultArray(TestNum) = m_stylesTests.CountStyleParagraphsNotAligned("VerseText", wdAlignParagraphJustify)
    Case 73: ResultArray(TestNum) = m_textTests.CountInvisibleCharacters()
    Case 74: ResultArray(TestNum) = m_paragraphsTests.CountEmptyParagraphsWithInlineContent
    Case 75: ResultArray(TestNum) = m_stylesTests.CountApprovedStylesWithListParagraphRisk
    Case 76: ResultArray(TestNum) = m_stylesTests.CountApprovedStylesWithAutoUpdateOn
    Case 77: ResultArray(TestNum) = m_stylesTests.CountApprovedStylesWithUnhideWhenUsedOn
    Case 78: ResultArray(TestNum) = m_stylesTests.CountApprovedStylesWithWrongPriority
    Case 79: ResultArray(TestNum) = CountNumericOrdinals
    Case 80: ResultArray(TestNum) = m_paragraphsTests.CountBareEmptyParagraphs
    Case 81: ResultArray(TestNum) = m_stylesTests.CountAuditCharacterStyles_ToFile
    Case 82: ResultArray(TestNum) = CountVerseMarker
    Case 83: ResultArray(TestNum) = CountChapterVerseMarker
    Case 84: ResultArray(TestNum) = m_headersTests.CountHeaderFooterStyleViolations
    Case 85: ResultArray(TestNum) = m_stylesTests.CountStyleParagraphsNotAligned("PsalmSuperscription", wdAlignParagraphLeft)
    Case 86: ResultArray(TestNum) = m_stylesTests.CountStyleParagraphsNotAligned("Psalms BOOK", wdAlignParagraphLeft)
    Case 87: ResultArray(TestNum) = CountMarkerStyleOutsideVerseText
    Case 88: ResultArray(TestNum) = AuditColorConstants
    Case 89: ResultArray(TestNum) = m_stylesTests.CountBuiltInHyperlinkStyleRuns
    Case 90: ResultArray(TestNum) = m_textTests.CountSpaceBeforePunctuation
    Case 91: ResultArray(TestNum) = CountSequentialVerseNumberViolations
    Case 92: ResultArray(TestNum) = m_stylesTests.CountPlainTextStyleParagraphs
    Case 93: ResultArray(TestNum) = m_stylesTests.CountNormalStyleParagraphs
    Case 94: ResultArray(TestNum) = AuditVerseMarkerStructureIssueCount
    Case 95: ResultArray(TestNum) = CountFontRunsOutsideAllowlist
    Case 96: ResultArray(TestNum) = CountVerseRunsNotEnglish
    Case 97: ResultArray(TestNum) = CountThemeAndStyleSlotFontsOutsideAllowlist
    Case 98: ResultArray(TestNum) = CountStrayDirectFormattingRuns
    Case 99: ResultArray(TestNum) = CountFrontMatterSeparationViolations
    Case 100: ResultArray(TestNum) = basFormalVoice.CountContractions
    Case 101: ResultArray(TestNum) = m_textTests.CountNoteDoubleSpaces
    Case 102: ResultArray(TestNum) = m_textTests.CountSoftHyphens
    Case 103: ResultArray(TestNum) = m_textTests.CountSpacedEmDashes
    Case 104: ResultArray(TestNum) = m_textTests.CountEncodingDamage
    Case 105: ResultArray(TestNum) = CountBackMatterMismatches
    Case 106: ResultArray(TestNum) = CountBibleIndexPageMismatches
    Case 107: ResultArray(TestNum) = CountContentsPageMismatches
    Case 108: ResultArray(TestNum) = CountDivineNamePlaceMismatches
    Case 109: ResultArray(TestNum) = CountParallelsTimelineMismatches
    End Select
End Sub

' Tests 66 to 71: count a sequence of up to three code points; UnicodeString and UnicodeLabelU keep it for the report line.
Private Function CountUnicodeSequence(ByVal cp1 As Long, Optional ByVal cp2 As Long = 0, Optional ByVal cp3 As Long = 0) As Long
    UnicodeString = ProcessUnicode(MakeUnicodeSeq(cp1, cp2, cp3))
    CountUnicodeSequence = CountContraction(UnicodeString)
End Function

' The condition column of the test list: "-" always; OneVersePerPara only on the one-verse-per-paragraph branch (Test 72).
Private Function TestApplies(ByVal num As Long) As Boolean
    Select Case m_TestCondition(num)
    Case NO_CONDITION: TestApplies = True
    Case CONDITION_ONE_VERSE: TestApplies = OneVersePerPara
    Case Else: Debug.Print "test list: unknown condition '" & m_TestCondition(num) & "' of Test " & num
    End Select
End Function

' The function text of a test's report line: the label column, with the contraction (Tests 52 to 65) or the code points
' (Tests 66 to 71) of this run filled in.
Private Function TestLabel(ByVal num As Long) As String
    Dim sLabel As String
    sLabel = m_TestLabel(num)
    If InStr(sLabel, LABEL_CONTRACTION) > 0 Then sLabel = Replace(sLabel, LABEL_CONTRACTION, ContractionArrayU(num - CARTS + 1))
    sLabel = Replace(sLabel, LABEL_UNICODE_LABEL, UnicodeLabelU)
    TestLabel = Replace(sLabel, LABEL_UNICODE_STRING, UnicodeString)
End Function

' A text of tests.<tag>.txt (a description, or a hint with the key <number>.hint); "" when there is none. Reads the file
' on first use, so GetTestDescription works before a run too.
Private Function TestText(ByVal sKey As String) As String
    If m_TestText Is Nothing Then
        If Len(ActiveDocument.Path) > 0 Then LoadTestTexts TestDataFolder(ActiveDocument.Path)
    End If
    If m_TestText Is Nothing Then Exit Function
    If m_TestText.Exists(sKey) Then TestText = m_TestText(sKey)
End Function

' <docm folder>/data/ with its separator.
Private Function TestDataFolder(ByVal sDocFolder As String) As String
    TestDataFolder = sDocFolder & Application.PathSeparator & TEST_DATA_FOLDER & Application.PathSeparator
End Function

' Reads data/tests.tsv (one row per test, in order, TEST_LIST_COLUMNS columns each), then data/tests.<tag>.txt. False, with
' the reason on the Immediate window, when either is missing or a row is wrong.
Private Function LoadTestList(ByVal sDocFolder As String) As Boolean
    Dim sFolder As String
    Dim oRows As Collection
    Dim sExpected() As String
    Dim nTest As Long
    sFolder = TestDataFolder(sDocFolder)
    Set oRows = basDataFiles.ReadTsvRows(sFolder & TEST_LIST_FILE)
    If oRows Is Nothing Then
        Debug.Print "HALT - no test list: " & sFolder & TEST_LIST_FILE
        Exit Function
    End If
    If oRows.Count <> MaxTests Then
        Debug.Print "HALT - the test list has " & oRows.Count & " rows; MaxTests is " & MaxTests
        Exit Function
    End If
    ReDim sExpected(1 To MaxTests)
    For nTest = 1 To MaxTests
        If Not StoreTestRow(nTest, oRows(nTest), sExpected) Then Exit Function
    Next nTest
    oneBasedExpectedArray = sExpected
    LoadTestList = LoadTestTexts(sFolder)
End Function

' One row of the test list into the arrays; False, with the reason, when it is not test nTest with TEST_LIST_COLUMNS columns.
Private Function StoreTestRow(ByVal nTest As Long, ByVal vRow As Variant, ByRef sExpected() As String) As Boolean
    Dim nColumns As Long
    nColumns = UBound(vRow) - LBound(vRow) + 1
    If nColumns <> TEST_LIST_COLUMNS Then
        Debug.Print "HALT - test list row " & nTest & " has " & nColumns & " columns, not " & TEST_LIST_COLUMNS
        Exit Function
    End If
    If vRow(COLUMN_NUMBER) <> CStr(nTest) Then
        Debug.Print "HALT - test list row " & nTest & " is test " & vRow(COLUMN_NUMBER)
        Exit Function
    End If
    sExpected(nTest) = vRow(COLUMN_EXPECTED)
    m_TestCondition(nTest) = vRow(COLUMN_CONDITION)
    m_TestLabel(nTest) = vRow(COLUMN_LABEL)
    StoreTestRow = True
End Function

' Reads data/tests.<tag>.txt (key = value): the descriptions and the fixed First-hit hints.
Private Function LoadTestTexts(ByVal sFolder As String) As Boolean
    Dim sPath As String
    sPath = sFolder & TEST_TEXT_STEM & TEST_TEXT_TAG & TEST_TEXT_EXTENSION
    Set m_TestText = basDataFiles.ReadKeyValueFile(sPath)
    If m_TestText Is Nothing Then Debug.Print "HALT - no test descriptions: " & sPath
    LoadTestTexts = Not m_TestText Is Nothing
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
    m_testState.NoteFunctionError "Fixed14Str"
    Resume PROC_EXIT
End Function

Private Function RunTest(num As Long, Optional SkipTest As Variant) As Boolean
    Dim startTime As Double
    startTime = Timer           ' the start time of this test
    On Error GoTo PROC_ERR

    Debug.Print ">> Starting Test " & num
    DoEvents
    ' 2026-11-30: in a full run, put the cursor back at the start of the document before each test. A test that
    ' selects its first hit (Test 93 always does: 2 Normal paragraphs are expected) left Word about 20x slower on
    ' style reads (canary 0.9 to 18-20 ms), and Test 94 then took 1,177 s instead of 260 s (owner's Word, same
    ' docm, same session; only the selection differed). A single-test run keeps the jump to its first hit.
    If OneTest = 0 Then ActiveDocument.Range(0, 0).Select
    GetPassFail (num)
    PrintTestResult num
    If TestReportFlag And OneTest = 0 And IsMissing(SkipTest) Then
        Call OutputTestReport(num)
    ElseIf TestReportFlag And OneTest = 0 And Not IsMissing(SkipTest) Then
        Call OutputTestReport(num, SkipTest)
    End If
    LogTestTime num, startTime

PROC_EXIT:
    Exit Function
PROC_ERR:
    Dim answer As Long
    answer = MsgBox("Err = " & Err.Number & " " & Err.Description & vbCrLf & "Do you want to continue?", vbQuestion + vbYesNo, _
        "Continue or Stop")
    If answer = vbYes Then Resume
    Debug.Print "!!! Error in Test num = " & num, "Function RunTest !!!"
    If num = 1 Then PrintTestOneState num
    m_testState.NoteFunctionError "RunTest"
    Resume PROC_EXIT
End Function

' The Immediate-window lines of one test: its result line, its First hit on FAIL and its description.
Private Sub PrintTestResult(ByVal num As Long)
    If num < 1 Or num > MaxTests Then
        Debug.Print "num = " & num & " >>The test number is outside the accepted range"
    ElseIf TestApplies(num) Then
        Debug.Print GetPassFailArray(num), "Copy ()", "Test = " & num, ResultArray(num), oneBasedExpectedArray(num), TestLabel(num)
    End If
    ' Unified First-hit emission on FAIL. Standard across all slots.
    ' Always emit on FAIL; placeholder text where the test function has
    ' not populated TestHint flags the gap as a future enrichment TODO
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
End Sub

' The runtime of one test in seconds and hundredths, to the Immediate window and the lap file (a run past midnight adds a day).
Private Sub LogTestTime(ByVal num As Long, ByVal startTime As Double)
    Dim runTime As Double
    runTime = Timer - startTime
    If bTimeAllTests Then Debug.Print "Routine Runtime: " & Format(runTime, "0.00") & " seconds"
    If runTime < 0 Then runTime = runTime + 86400
    LogTestLap num, runTime
End Sub

' RunTest's error path for Test 1: the state of the test, to the Immediate window.
Private Sub PrintTestOneState(ByVal num As Long)
    Debug.Print ">(1)"
    Debug.Print GetPassFail(1)
    Debug.Print "num = " & num
    Debug.Print "ResultArray(1) = " & ResultArray(1)
    Debug.Print "oneBasedExpectedArray(1) = " & oneBasedExpectedArray
    Debug.Print GetPassFail(1), "Copy ()", "Test = " & num, ResultArray(1), oneBasedExpectedArray(1), "CountDoubleSpaces"
End Sub

Private Function OutputTestReport(num As Long, Optional SkipTest As Variant) As Boolean
    On Error GoTo PROC_ERR
    
    If num < 1 Or num > MaxTests Then
        Debug.Print "num = " & num & " >>>The test number is outside the accepted range"
    ElseIf TestApplies(num) Then
        BufAppend GetPassFailArray(num) & Space(10) & "Copy ()" & Space(7) & Fixed14Str("Test = " & num) & _
            Fixed14Str(CStr(ResultArray(num))) & Fixed14Str(CStr(oneBasedExpectedArray(num))) & TestLabel(num)
    End If

    ' Unified First-hit emission on FAIL. Standard across all slots.
    ' Always emit on FAIL; placeholder text where the test function has
    ' not populated TestHint flags the gap as a future enrichment TODO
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
    m_testState.NoteFunctionError "OutputTestReport"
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
    m_testState.NoteFunctionError "CountContraction"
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

    If Not firstHitRng Is Nothing And m_testState.TestHint = "" Then
        m_testState.TestHint = "page " & firstHitRng.Information(wdActiveEndAdjustedPageNumber) & _
            ": " & Left(firstHitRng.Text, 60)
    End If

    CountInStory = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountInStory | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "CountInStory"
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
    m_testState.NoteFunctionError "EnsureVerseMarkerCounts"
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
    If m_testState.TestHint = "" Then m_testState.TestHint = m_verseMarkerCount & " Verse marker runs in document"
    CountVerseMarker = m_verseMarkerCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountVerseMarker | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "CountVerseMarker"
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
    If m_testState.TestHint = "" Then m_testState.TestHint = m_chapterVerseMarkerCount & " Chapter Verse marker runs in document"
    CountChapterVerseMarker = m_chapterVerseMarkerCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountChapterVerseMarker | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "CountChapterVerseMarker"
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
    If m_testState.TestHint = "" Then m_testState.TestHint = hitCount & _
        " marker-styled run(s) found outside VerseText paragraphs - see rpt\MarkerStyleOutsideVerseText.txt"
    CountMarkerStyleOutsideVerseText = hitCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountMarkerStyleOutsideVerseText | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "CountMarkerStyleOutsideVerseText"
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
    m_testState.NoteFunctionError "CountParagraphMarksWithDarkRedFormatting"
    Resume PROC_EXIT
End Function

' Test 88. Thin wrapper delegating to basBiblePalette.AuditColorConstants,
' which already owns the RGB/hex named-color SSOT for this project (see
' rvw/Plan_vba_color_constants_for_js_port_2026-09-19.md). Kept in the
' class only so it can be dispatched like every other numbered test.
Private Function AuditColorConstants() As Long
    AuditColorConstants = basBiblePalette.AuditColorConstants()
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
    m_testState.NoteFunctionError "Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed"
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
    m_testState.NoteFunctionError "CountParagraphMarks_ArialBlackDarkRed"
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
    m_testState.NoteFunctionError "CountParagraphMarks_ArialBlack"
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
    m_testState.NoteFunctionError "CountDocTabOnlyParagraphs"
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
    m_testState.NoteFunctionError "CountHeading1"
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
    m_testState.NoteFunctionError "CountHeading2"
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
    m_testState.NoteFunctionError "CountActiveHyperlinks"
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
    m_testState.NoteFunctionError "CountTotalParagraphs"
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
            If m_testState.TestHint = "" Then _
                m_testState.TestHint = "Section " & secIndex & " (page " & _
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
    m_testState.NoteFunctionError "CountSectionsWithDifferentFirstPage"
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
    m_testState.NoteFunctionError "CountWhiteParagraphMarks"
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
    m_testState.NoteFunctionError "CountEmptyParasWithNoThemeColor"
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
    If m_testState.TestHint = "" Then
        If violationCount > 0 Then
            m_testState.TestHint = hint & " - see rpt\SequentialVerseNumberViolations.txt for the full list"
        Else
            m_testState.TestHint = "0 sequential-verse-number violations found"
        End If
    End If
    CountSequentialVerseNumberViolations = violationCount
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeBibleClass.CountSequentialVerseNumberViolations | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_testState.NoteFunctionError "CountSequentialVerseNumberViolations"
End Function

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
'   Sets TestHint to "page <N> : <digit><suffix>" on the first match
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

                    If m_testState.TestHint = "" Then _
                        m_testState.TestHint = "page " & rng.Information(wdActiveEndPageNumber) & _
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
    m_testState.NoteFunctionError "CountNumericOrdinals"
    Resume PROC_EXIT
End Function

