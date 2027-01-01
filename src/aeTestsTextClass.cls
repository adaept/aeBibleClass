VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeTestsTextClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

' Classification: QA / test (RUN_THE_TESTS). Not used by runtime ribbon navigation.
'
' aeTestsTextClass - the text family of the aeBibleClass tests (R1217-19 MP-3b batch 3, 2026-12-31): Tests 1 to 4, 9 to 11, 32 to 35,
' 73, 90 and 101 to 104, moved from aeBibleClass.cls unchanged in what they count. aeBibleClass makes one instance and its
' DispatchTest calls them; a First-hit hint, a function error and Test 102's split go to aeTestStateClass.
' Word's Find keeps its options from one Execute to the next, so every Find below sets exactly the options it set before the
' move, and no two tests share a Find helper.

Private m_sharedState As aeTestStateClass   ' the First-hit hint and the function error (aeBibleClass shares its own: UseState)
Private Const INVALID_ARGUMENT_ERROR As Long = 513   ' Err.Raise vbObjectError + this: an argument the function does not accept

Private Const EM_DASH_CODE As Long = &H2014                 ' Test 103
Private Const NO_BREAK_SPACE_CODE As Long = 160             ' Test 103
Private Const C1_FIRST_CODE As Long = &H80                  ' Test 104: the C1 control characters U+0080 ...
Private Const C1_LAST_CODE As Long = &H9F                   ' ... to U+009F
Private Const REPLACEMENT_CHARACTER_CODE As Long = &HFFFD    ' Test 104
Private Const SOFT_HYPHEN_CODE As Long = 31                 ' Test 102: Word's optional hyphen
Private Const MANUAL_LINE_BREAK_CODE As Long = 11           ' Tests 34 and 35
Private Const UI_YIELD_EVERY As Long = 50                   ' DoEvents after this many hits
Private Const LINEFEED_YIELD_EVERY As Long = 500            ' Tests 32 and 33
Private Const HINT_TEXT_LENGTH As Long = 60
Private Const NOTE_HINT_LENGTH As Long = 50
Private Const CONTEXT_CHARACTERS As Long = 20               ' Test 33's hint: characters on each side of the linefeed

' Test 1: double spaces in the main text.
Public Function CountDoubleSpaces() As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim doubleSpaceCount As Long
    Set oRange = ActiveDocument.Content
    With oRange.Find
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
            oRange.Collapse wdCollapseEnd
        Loop
    End With
    CountDoubleSpaces = doubleSpaceCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountDoubleSpaces | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountDoubleSpaces"
    Resume PROC_EXIT
End Function

' Test 2: double spaces inside shapes, the shapes of groups included. A shape whose text cannot be read is skipped: the handler
' resumes with the next shape, as the On Error Resume Next before the move did (an error inside ProcessShape also ends that
' shape there, with the counts made so far kept).
Public Function CountDoubleSpacesInShapes() As Long
    Dim oShape As shape
    Dim doubleSpaceCount As Long
    On Error GoTo SKIP_SHAPE
    For Each oShape In ActiveDocument.Shapes
        ProcessShape oShape, doubleSpaceCount
    Next oShape
    On Error GoTo 0
    CountDoubleSpacesInShapes = doubleSpaceCount
    Exit Function
SKIP_SHAPE:
    Resume Next
End Function

Private Sub ProcessShape(ByVal oShape As shape, ByRef doubleSpaceCount As Long)
    Dim oMember As shape
    If oShape.Type = msoGroup Then
        For Each oMember In oShape.GroupItems
            ProcessShape oMember, doubleSpaceCount
        Next oMember
    ElseIf Not oShape.TextFrame Is Nothing Then
        If oShape.TextFrame.HasText Then
            doubleSpaceCount = doubleSpaceCount + CountOccurrences(oShape.TextFrame.textRange.Text, "  ")
        End If
    ElseIf Not oShape.TextFrame2 Is Nothing Then
        If oShape.TextFrame2.HasText Then
            doubleSpaceCount = doubleSpaceCount + CountOccurrences(oShape.TextFrame2.textRange.Text, "  ")
        End If
    End If
End Sub

' Occurrences of a substring, left to right, with the module's text compare (Test 2; OccurrencesOf compares binary).
Private Function CountOccurrences(ByVal haystack As String, ByVal needle As String) As Long
    Dim foundAt As Long
    foundAt = 1
    Do While InStr(foundAt, haystack, needle) > 0
        foundAt = InStr(foundAt, haystack, needle) + Len(needle)
        CountOccurrences = CountOccurrences + 1
    Loop
End Function

' Test 3: a space right before a paragraph mark; the hint is the start of the first such paragraph.
Public Function CountSpaceFollowedByCarriageReturn() As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim matchCount As Long
    Set oRange = ActiveDocument.Content
    Do While oRange.Find.Execute(findText:=" ^13", Forward:=True, Wrap:=wdFindStop)
        matchCount = matchCount + 1
        If m_sharedState.TestHint = "" Then m_sharedState.TestHint = Left(oRange.Paragraphs(1).Range.Text, HINT_TEXT_LENGTH)
        oRange.Collapse Direction:=wdCollapseEnd ' Move the range to the end of the found text
    Loop
    CountSpaceFollowedByCarriageReturn = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountSpaceFollowedByCarriageReturn | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountSpaceFollowedByCarriageReturn"
    Resume PROC_EXIT
End Function

' Test 4: two tabs in a row.
Public Function CountDoubleTabs() As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim matchCount As Long
    Set oRange = ActiveDocument.Content
    Do While oRange.Find.Execute(findText:="^t^t", Forward:=True, Wrap:=wdFindStop)
        matchCount = matchCount + 1
        oRange.Collapse Direction:=wdCollapseEnd ' Move the range to the end of the found text
    Loop
    CountDoubleTabs = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountDoubleTabs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountDoubleTabs"
    Resume PROC_EXIT
End Function

' Test 9: a period, a space and a left parenthesis.
Public Function CountPeriodSpaceLeftParenthesis() As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim matchCount As Long
    Set oRange = ActiveDocument.Content
    oRange.Find.ClearFormatting
    With oRange.Find
        .Text = ". ("
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
    End With
    Do While oRange.Find.Execute
        matchCount = matchCount + 1
        oRange.Collapse wdCollapseEnd
        If matchCount Mod UI_YIELD_EVERY = 0 Then DoEvents   ' Keep UI responsive
    Loop
    CountPeriodSpaceLeftParenthesis = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountPeriodSpaceLeftParenthesis | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountPeriodSpaceLeftParenthesis"
    Resume PROC_EXIT
End Function

' Test 10: no-break spaces (^s).
Public Function CountNonBreakingSpaces() As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim matchCount As Long
    Set oRange = ActiveDocument.Content
    oRange.Find.ClearFormatting
    With oRange.Find
        .Text = "^s"
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
    End With
    Do While oRange.Find.Execute
        matchCount = matchCount + 1
        oRange.Collapse wdCollapseEnd
        If matchCount Mod UI_YIELD_EVERY = 0 Then DoEvents   ' Keep UI responsive
    Loop
    CountNonBreakingSpaces = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountNonBreakingSpaces | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountNonBreakingSpaces"
    Resume PROC_EXIT
End Function

' Test 11: number-dash-number in the main text (wildcards); the hint is the page and the first match. It selects each match,
' as before the move.
Public Function CountFindNumberDashNumber() As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim matchCount As Long
    Set oRange = ActiveDocument.Content
    With oRange.Find
        .Text = "[0-9]{1,}-[0-9]{1,}"  ' Pattern to find number-dash-number
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            oRange.Select
            matchCount = matchCount + 1
            If m_sharedState.TestHint = "" Then _
                m_sharedState.TestHint = "page " & oRange.Information(wdActiveEndPageNumber) & " : " & oRange.Text
            oRange.Collapse Direction:=wdCollapseEnd
            oRange.End = ActiveDocument.Content.End
            If matchCount Mod UI_YIELD_EVERY = 0 Then DoEvents   ' Keep UI responsive
        Loop
    End With
    CountFindNumberDashNumber = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountFindNumberDashNumber | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountFindNumberDashNumber"
    Resume PROC_EXIT
End Function

' Test 32 (no argument): manual line breaks (^l) in the main text. Test 33 (" "): a space followed by a manual line break
' (wildcards); its hint comes from Test33Hint.
Public Function CountLinefeed(Optional spaceMode As Variant) As Long
    On Error GoTo PROC_ERR
    Dim oRange As Word.Range
    Dim matchCount As Long
    Set oRange = ActiveDocument.Content
    Application.ScreenUpdating = False
    With oRange.Find
        If IsMissing(spaceMode) Then .Text = "^l" Else .Text = " {1}^l"     ' space followed by linefeed
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = True
        Do While .Execute
            matchCount = matchCount + 1
            If IsMissing(spaceMode) Then
                If m_sharedState.TestHint = "" Then m_sharedState.TestHint = "First match: " & Left(oRange.Text, HINT_TEXT_LENGTH)
            End If
            If matchCount Mod LINEFEED_YIELD_EVERY = 0 Then DoEvents   ' Keep Word responsive
        Loop
    End With
    If Not IsMissing(spaceMode) Then Test33Hint
    Application.ScreenUpdating = True
    CountLinefeed = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountLinefeed | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountLinefeed"
    Resume PROC_EXIT
End Function

' Test 33's hint: the first linefeed NOT preceded by a space. Test 33's own loop can only match space-preceded linefeeds, so its
' hint would always be a passing instance, useless when the test FAILs; this scans all ^l matches for the first violation.
Private Sub Test33Hint()
    Dim oScan As Word.Range
    Dim prevChar As String
    Dim contextEnd As Long
    Set oScan = ActiveDocument.Content
    With oScan.Find
        .Text = "^l"
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchWildcards = False
        Do While .Execute
            If oScan.Start > 0 Then
                prevChar = ActiveDocument.Range(oScan.Start - 1, oScan.Start).Text
                If prevChar <> " " Then
                    contextEnd = IIf(oScan.End + CONTEXT_CHARACTERS > ActiveDocument.Content.End, _
                        ActiveDocument.Content.End, oScan.End + CONTEXT_CHARACTERS)
                    m_sharedState.TestHint = "page " & oScan.Information(wdActiveEndPageNumber) & _
                        " : prev=" & Chr(34) & prevChar & Chr(34) & _
                        " ctx=" & Left(ActiveDocument.Range(oScan.Start - CONTEXT_CHARACTERS, contextEnd).Text, HINT_TEXT_LENGTH)
                    Exit Sub
                End If
            End If
            oScan.Collapse wdCollapseEnd
        Loop
    End With
End Sub

' Test 34 (no argument): manual line breaks in the footnotes. Test 35 (" "): those preceded by a space. The hint is the first
' footnote with a manual line break. Any other argument is a function error (the test FAILs with -1; R1217-19 MP-3d).
Public Function CountManualLineBreaksAndWithSpace(Optional spaceMode As Variant) As Long
    On Error GoTo PROC_ERR
    Dim totalBreaks As Long
    Dim breaksWithSpaceBefore As Long
    CountNoteLineBreaks totalBreaks, breaksWithSpaceBefore
    If CStr(spaceMode) = " " Then
        CountManualLineBreaksAndWithSpace = breaksWithSpaceBefore
        Exit Function
    End If
    If IsMissing(spaceMode) Then
        CountManualLineBreaksAndWithSpace = totalBreaks
    Else
        Err.Raise vbObjectError + INVALID_ARGUMENT_ERROR, "CountManualLineBreaksAndWithSpace", _
            "spaceMode must be missing or "" """
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountManualLineBreaksAndWithSpace | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountManualLineBreaksAndWithSpace"
    Resume PROC_EXIT
End Function

' Tests 34 and 35: the manual line breaks (Chr(11)) of every footnote, and those with a space right before them.
Private Sub CountNoteLineBreaks(ByRef totalBreaks As Long, ByRef breaksWithSpaceBefore As Long)
    Dim oNote As footnote
    Dim noteIndex As Long
    Dim noteText As String
    Dim charIndex As Long
    For Each oNote In ActiveDocument.Footnotes
        noteIndex = noteIndex + 1
        noteText = oNote.Range.Text
        For charIndex = 1 To Len(noteText)
            If Asc(Mid$(noteText, charIndex, 1)) = MANUAL_LINE_BREAK_CODE Then
                totalBreaks = totalBreaks + 1
                If m_sharedState.TestHint = "" Then _
                    m_sharedState.TestHint = "Footnote " & noteIndex & ": " & Left(noteText, NOTE_HINT_LENGTH)
                If charIndex > 1 Then
                    If Mid$(noteText, charIndex - 1, 1) = " " Then breaksWithSpaceBefore = breaksWithSpaceBefore + 1
                End If
            End If
        Next charIndex
    Next oNote
End Sub

'====================================================================
' Test 73: CountInvisibleCharacters - invisible Unicode characters across all document stories. They are visually silent but
' can corrupt search results, style normalization, and USFM export if present. Checked: U+200B ZERO WIDTH SPACE, U+200C ZERO
' WIDTH NON-JOINER, U+200D ZERO WIDTH JOINER, U+FEFF ZERO WIDTH NO-BREAK SPACE (byte-order mark), U+2060 WORD JOINER, then the
' direction marks (2026-11-29): U+200E, U+200F, U+202A to U+202E, U+2066 to U+2069, U+061C. Returns the total across all story
' ranges: 0 = clean (expected pass); > 0 = violations found (fail). Test: RUN_THE_TESTS(73)
'====================================================================
Public Function CountInvisibleCharacters() As Long
    On Error GoTo PROC_ERR
    Dim oStory As Word.Range
    Dim storyText As String
    Dim targets As Variant
    Dim targetIndex As Long
    targets = Array(ChrW(&H200B), ChrW(&H200C), ChrW(&H200D), ChrW(&HFEFF), ChrW(&H2060), _
        ChrW(&H200E), ChrW(&H200F), ChrW(&H202A), ChrW(&H202B), ChrW(&H202C), ChrW(&H202D), ChrW(&H202E), _
        ChrW(&H2066), ChrW(&H2067), ChrW(&H2068), ChrW(&H2069), ChrW(&H61C))
    ' Speed-up 2026-11-30: read each story's text ONCE (was r.Text once per character, 17 copies of the whole story
    ' out of Word: 76 s in the owner's Word, 70 s on the bench copy; now 4.6 s). Same stories, same characters,
    ' same count (OccurrencesOf: binary compare, as Split did).
    For Each oStory In ActiveDocument.StoryRanges
        storyText = oStory.Text
        For targetIndex = 0 To UBound(targets)
            CountInvisibleCharacters = CountInvisibleCharacters + OccurrencesOf(storyText, targets(targetIndex))
        Next targetIndex
    Next oStory

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountInvisibleCharacters | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountInvisibleCharacters"
    Resume PROC_EXIT
End Function

'=========================================================================
' Test 90: CountSpaceBeforePunctuation - no space immediately before a closing punctuation mark anywhere in the document
' (, . : ; ! ? or a closing paren). Caught as a recurring typo pattern during R15 WEBU review (Isaiah 36:1, 39:3 both had
' "King Hezekiah , Sennacherib"/"King Hezekiah , and asked" - a stray space left behind by an edit). Opening marks ("(",
' curly open-quotes) and apostrophes are deliberately NOT checked here - a space before those is often legitimate, and
' apostrophe-spacing is already covered by the separate contractions tests (56-65). Expected = 0. The first violation
' populates TestHint with the offending mark and page/snippet context, so a FAIL is immediately actionable with Word's own
' Find (Ctrl+F, paste the snippet).
'=========================================================================
Public Function CountSpaceBeforePunctuation() As Long
    On Error GoTo PROC_ERR
    Dim marks As Variant
    Dim markIndex As Long
    marks = Array(",", ".", ":", ";", "!", "?", ")")
    For markIndex = 0 To UBound(marks)
        CountSpaceBeforePunctuation = CountSpaceBeforePunctuation + CountSpaceBeforeMark(CStr(marks(markIndex)))
    Next markIndex

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountSpaceBeforePunctuation | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountSpaceBeforePunctuation"
    Resume PROC_EXIT
End Function

' Test 90, one mark: a space right before it, in the main text.
Private Function CountSpaceBeforeMark(ByVal mark As String) As Long
    Dim oRange As Word.Range
    Set oRange = ActiveDocument.Content
    With oRange.Find
        .Text = " " & mark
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
    Do While oRange.Find.Execute
        CountSpaceBeforeMark = CountSpaceBeforeMark + 1
        If m_sharedState.TestHint = "" Then
            m_sharedState.TestHint = "page " & oRange.Information(wdActiveEndPageNumber) & _
                ": space before '" & mark & "' - " & Left(oRange.Paragraphs(1).Range.Text, HINT_TEXT_LENGTH)
        End If
        oRange.Collapse wdCollapseEnd
        If CountSpaceBeforeMark Mod UI_YIELD_EVERY = 0 Then DoEvents  ' Keep UI responsive
    Loop
End Function

' Test 101 (V-1): double spaces in the footnote and endnote stories.
Public Function CountNoteDoubleSpaces() As Long
    On Error GoTo PROC_ERR
    CountNoteDoubleSpaces = OccurrencesOf(StoryTextOf(wdFootnotesStory), "  ") + OccurrencesOf(StoryTextOf(wdEndnotesStory), "  ")
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountNoteDoubleSpaces | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountNoteDoubleSpaces"
    Resume PROC_EXIT
End Function

' Test 102 (V-2): Word's optional hyphen Chr(31) in the main story plus the footnotes; the split is kept for the FAIL hint
' (aeTestStateClass.SoftHyphenSplit, the {split} of the hint in data/tests.<tag>.txt).
Public Function CountSoftHyphens() As Long
    On Error GoTo PROC_ERR
    Dim mainCount As Long
    Dim noteCount As Long
    mainCount = OccurrencesOf(StoryTextOf(wdMainTextStory), Chr(SOFT_HYPHEN_CODE))
    noteCount = OccurrencesOf(StoryTextOf(wdFootnotesStory), Chr(SOFT_HYPHEN_CODE))
    m_sharedState.SoftHyphenSplit = "main " & mainCount & " (baseline 7513), footnotes " & noteCount & " (baseline 41)"
    CountSoftHyphens = mainCount + noteCount
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsTextClass.CountSoftHyphens | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountSoftHyphens"
    Resume PROC_EXIT
End Function

' Test 103: em dashes with a space or a no-break space right before or right after them, in the body, footnote and endnote
' stories.
Public Function CountSpacedEmDashes() As Long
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
    Debug.Print "ERROR in aeTestsTextClass.CountSpacedEmDashes | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountSpacedEmDashes"
    Resume PROC_EXIT
End Function

Private Function IsSpaceBesideDash(ByVal oneChar As String) As Boolean
    IsSpaceBesideDash = (oneChar = " " Or oneChar = ChrW(NO_BREAK_SPACE_CODE))
End Function

' Test 104: C1 control characters and the replacement character in the body, footnote and endnote stories.
Public Function CountEncodingDamage() As Long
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
    Debug.Print "ERROR in aeTestsTextClass.CountEncodingDamage | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountEncodingDamage"
    Resume PROC_EXIT
End Function

' RT-146a: the text of every range of one story type (footnotes and endnotes come as one story each). Empty when the story
' does not exist.
Private Function StoryTextOf(ByVal wantedStory As WdStoryType) As String
    Dim oStory As Word.Range
    Set oStory = FirstStoryRange(wantedStory)
    Do While Not oStory Is Nothing
        StoryTextOf = StoryTextOf & oStory.Text
        Set oStory = oStory.NextStoryRange
    Loop
End Function

' The first range of a story; Nothing when the document has no such story (StoryRanges raises an error then; the On Error
' Resume Next before the move did the same check).
Private Function FirstStoryRange(ByVal wantedStory As WdStoryType) As Word.Range
    On Error GoTo NO_STORY
    Set FirstStoryRange = ActiveDocument.StoryRanges(wantedStory)
    Exit Function
NO_STORY:
    Set FirstStoryRange = Nothing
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

' Alone (a basStyleInspector stub, a probe) the class keeps its own state; the runner replaces it with the shared one.
Private Sub Class_Initialize()
    Set m_sharedState = New aeTestStateClass
End Sub

' aeBibleClass: the hint and error of every test go to the runner's one aeTestStateClass.
Friend Sub UseState(ByVal sharedState As aeTestStateClass)
    Set m_sharedState = sharedState
End Sub
