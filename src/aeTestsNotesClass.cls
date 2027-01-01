VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeTestsNotesClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

' Classification: QA / test (RUN_THE_TESTS). Not used by runtime ribbon navigation.
'
' aeTestsNotesClass - the footnote family of the aeBibleClass tests (R1217-19 MP-3b batch 1, 2026-12-31): Tests 12, 20, 21, 24, 25
' and 42, moved from aeBibleClass.cls unchanged in what they count (Test 42 then fixed, FU-185). aeBibleClass makes one
' instance and its DispatchTest calls them (a one-line Case each, owner decision 2026-12-31); their expected values, labels and
' descriptions stay in data/tests.tsv and data/tests.<tag>.txt. A First-hit hint and a function error go to aeTestStateClass.

Private m_sharedState As aeTestStateClass   ' the First-hit hint and the function error (aeBibleClass shares its own: UseState)

Private Const ASC_CARRIAGE_RETURN As Long = 13
Private Const ASC_SPACE As Long = 32
Private Const ASC_DIGIT_ZERO As Long = 48
Private Const ASC_DIGIT_NINE As Long = 57
Private Const NUMBER_DASH_NUMBER As String = "\b\d{1,4}-\d{1,4}\b"   ' numbers separated by a dash (e.g., 12-34)

' Test 12: number-dash-number patterns in the footnote text.
Public Function CountNumberDashNumberInFootnotes() As Long
    On Error GoTo PROC_ERR
    Dim oNote As footnote
    Dim oRegex As Object
    Dim matchCount As Long
    Set oRegex = CreateObject("VBScript.RegExp")
    oRegex.pattern = NUMBER_DASH_NUMBER
    oRegex.Global = True
    oRegex.IgnoreCase = True
    For Each oNote In ActiveDocument.Footnotes
        matchCount = matchCount + oRegex.Execute(oNote.Range.Text).Count
    Next oNote
    CountNumberDashNumberInFootnotes = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.CountNumberDashNumberInFootnotes | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountNumberDashNumberInFootnotes"
    Resume PROC_EXIT
End Function

' Test 20: footnote references followed by a digit.
Public Function CountFootnotesFollowedByDigit() As Long
    On Error GoTo PROC_ERR
    Dim oNote As footnote
    Dim asciiValue As Long
    Dim digitCount As Long
    For Each oNote In ActiveDocument.Footnotes
        asciiValue = AscAfterReference(oNote)
        If asciiValue >= ASC_DIGIT_ZERO And asciiValue <= ASC_DIGIT_NINE Then digitCount = digitCount + 1
    Next oNote
    CountFootnotesFollowedByDigit = digitCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.CountFootnotesFollowedByDigit | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountFootnotesFollowedByDigit"
    Resume PROC_EXIT
End Function

' Test 21: footnote references followed by a character other than a space; a paragraph mark after the reference is allowed.
' The First-hit hint names the first one (its page lookup forces layout, about 20 s in this document, so it is done once).
Public Function CountNotSpacesAfterFootnoteReferences() As Long
    On Error GoTo PROC_ERR
    Dim oNote As footnote
    Dim oFirstHit As footnote
    Dim asciiValue As Long
    Dim firstHitAscii As Long
    Dim notSpaceCount As Long
    For Each oNote In ActiveDocument.Footnotes
        asciiValue = AscAfterReference(oNote)
        If asciiValue <> ASC_CARRIAGE_RETURN And asciiValue <> ASC_SPACE Then
            notSpaceCount = notSpaceCount + 1
            If oFirstHit Is Nothing Then
                Set oFirstHit = oNote
                firstHitAscii = asciiValue
            End If
        End If
    Next oNote
    If Not oFirstHit Is Nothing And m_sharedState.TestHint = "" Then _
        m_sharedState.TestHint = NotSpaceHint(oFirstHit, firstHitAscii, notSpaceCount)
    CountNotSpacesAfterFootnoteReferences = notSpaceCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.CountNotSpacesAfterFootnoteReferences | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountNotSpacesAfterFootnoteReferences"
    Resume PROC_EXIT
End Function

' The character code right after a footnote reference (Tests 20 and 21).
Private Function AscAfterReference(ByVal oNote As footnote) As Long
    Dim oFollower As Word.Range
    Set oFollower = oNote.Reference
    oFollower.Collapse wdCollapseEnd    ' to the end of the footnote reference
    oFollower.MoveEnd wdCharacter, 1    ' take in the next character
    AscAfterReference = Asc(oFollower.Text)
End Function

' Test 21's First-hit hint. "page" = the status-bar page (Page N of M); "printed" = the adjusted number shown on the page, which
' differs when numbering restarts or front matter is unnumbered.
Private Function NotSpaceHint(ByVal oNote As footnote, ByVal asciiValue As Long, ByVal notSpaceCount As Long) As String
    Dim oReference As Word.Range
    Set oReference = oNote.Reference
    NotSpaceHint = "page " & oReference.Information(wdActiveEndPageNumber) & _
        " (printed " & oReference.Information(wdActiveEndAdjustedPageNumber) & _
        "), footnote " & oNote.index & " is followed by ASC " & asciiValue & _
        " instead of a space (" & notSpaceCount & " in total)"
End Function

' Test 24: the number of footnote references.
Public Function CountFootnoteReferences() As Long
    On Error GoTo PROC_ERR
    CountFootnoteReferences = ActiveDocument.Footnotes.Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.CountFootnoteReferences | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountFootnoteReferences"
    Resume PROC_EXIT
End Function

' Test 25: the number of different colours of the footnote references.
Public Function CountFootnoteReferenceColors() As Long
    On Error GoTo PROC_ERR
    Dim oNote As footnote
    Dim oColors As Object
    Dim colorHex As String
    Set oColors = CreateObject("Scripting.Dictionary")
    oColors.CompareMode = vbTextCompare     ' as the keys of the Collection used before
    For Each oNote In ActiveDocument.Footnotes
        colorHex = ColorToHex(oNote.Reference.Font.Color)
        If Not oColors.Exists(colorHex) Then oColors.Add colorHex, True
    Next oNote
    CountFootnoteReferenceColors = oColors.Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.CountFootnoteReferenceColors | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountFootnoteReferenceColors"
    Resume PROC_EXIT
End Function

' Hex() of a colour Long, six digits (BGR order, see basBiblePalette.LongToHex; enough to tell colours apart).
Private Function ColorToHex(ByVal colorValue As Long) As String
    On Error GoTo PROC_ERR
    ColorToHex = Right("000000" & Hex(colorValue), 6)

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.ColorToHex | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "ColorToHex"
    Resume PROC_EXIT
End Function

' Test 42: footnotes in the style Footnote Text with a bold word, one per footnote; the First-hit hint names the first one.
' FU-185 (owner 2026-12-31): a hit is counted, so the test FAILs like every other test. Before, a hit printed the count and ran
' Stop, and the function (no return type) then returned Empty, which the report showed as 0 = PASS. The JS port has returned
' the count since 2026-09-22 (countBoldFootnotesWordLevelLive).
Public Function CountBoldFootnotesWordLevel() As Long
    On Error GoTo PROC_ERR
    Dim oNote As footnote
    Dim boldWord As String
    Dim boldCount As Long
    For Each oNote In ActiveDocument.Footnotes
        If oNote.Range.Style = "Footnote Text" Then
            boldWord = FirstBoldWord(oNote)
            If Len(boldWord) > 0 Then
                boldCount = boldCount + 1
                If m_sharedState.TestHint = "" Then _
                    m_sharedState.TestHint = "footnote " & oNote.index & " has the bold word '" & Trim$(boldWord) & "'"
            End If
        End If
    Next oNote
    If boldCount > 0 Then Debug.Print boldCount & " footnotes contain bold words in 'Footnote Text' style."
    CountBoldFootnotesWordLevel = boldCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsNotesClass.CountBoldFootnotesWordLevel | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountBoldFootnotesWordLevel"
    Resume PROC_EXIT
End Function

' The first bold word of a footnote (Test 42); "" when it has none.
Private Function FirstBoldWord(ByVal oNote As footnote) As String
    Dim oWord As Word.Range
    For Each oWord In oNote.Range.words
        If oWord.Font.Bold = True Then
            FirstBoldWord = oWord.Text
            Exit Function
        End If
    Next oWord
End Function

' Alone (a basStyleInspector stub, a probe) the class keeps its own state; the runner replaces it with the shared one.
Private Sub Class_Initialize()
    Set m_sharedState = New aeTestStateClass
End Sub

' aeBibleClass: the hint and error of every test go to the runner's one aeTestStateClass.
Friend Sub UseState(ByVal sharedState As aeTestStateClass)
    Set m_sharedState = sharedState
End Sub
