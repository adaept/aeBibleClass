VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeTestsParagraphsClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

' Classification: QA / test (RUN_THE_TESTS). Not used by runtime ribbon navigation.
'
' aeTestsParagraphsClass - the paragraph family of the aeBibleClass tests, moved from aeBibleClass.cls unchanged in what they
' count and in the files they write (R1217-19 MP-3b, 2026-12-31): the empty paragraphs, Tests 6, 19, 22, 23, 38, 74 and 80
' (batch 4), and the paragraph marks, headings, sections, hyperlinks and ordinals, Tests 13 to 18, 37, 39 to 41, 43, 51 and
' 79 (batch 6). aeBibleClass makes one instance and its DispatchTest calls them; a First-hit hint and a function error go to
' aeTestStateClass.

Private m_sharedState As aeTestStateClass   ' the First-hit hint and the function error (aeBibleClass shares its own: UseState)

Private Const NO_THEME_COLOR As Long = -1      ' Test 13: ObjectThemeColor when no theme colour is applied (wdNotThemeColor)
Private Const SNIPPET_LENGTH As Long = 60      ' Test 38: characters of the paragraph before an empty one
Private Const PAGE_BREAK_CODE As Long = 12     ' Chr(12): a page or section break
Private Const COLUMN_BREAK_CODE As Long = 14   ' Chr(14): a column break
Private m_secCount As Long                     ' Test 38: the sections of the document ...
Private m_secStartPos() As Long                ' ... where each starts ...
Private m_secStartType() As Long               ' ... and its SectionStart (LoadSectionStarts)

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
' On first violation: TestHint records page and line of the run
' start, plus run length, so the FAIL line is actionable.
'
' Test: RUN_THE_TESTS(6)
'====================================================================
Public Function CountConsecutiveEmptyParagraphsNotPrecedingBreak() As Long
    On Error GoTo PROC_ERR
    Dim oPara As Word.Paragraph
    Dim runStartPara As Word.Paragraph
    Dim runLastPara As Word.Paragraph
    Dim runLen As Long
    Dim runCount As Long
    ' For Each over Paragraphs is O(n); indexed Paragraphs(i) access
    ' is O(n) per lookup and would make this loop O(n^2) - never use
    ' indexed access here on Bible-sized documents.
    For Each oPara In ActiveDocument.Paragraphs
        If Len(oPara.Range.Text) = 1 Then
            If runLen = 0 Then Set runStartPara = oPara
            Set runLastPara = oPara
            runLen = runLen + 1
        Else
            If runLen >= 2 Then
                If Not HasBreakAtRunBoundary(runLastPara, oPara) Then
                    runCount = runCount + 1
                    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = FormatEmptyRunHint(runStartPara, runLen)
                End If
            End If
            runLen = 0
        End If
    Next oPara
    ' Trailing run at document end - no next content to justify it.
    If runLen >= 2 Then
        runCount = runCount + 1
        If m_sharedState.TestHint = "" Then m_sharedState.TestHint = FormatEmptyRunHint(runStartPara, runLen) & " (document end)"
    End If
    CountConsecutiveEmptyParagraphsNotPrecedingBreak = runCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountConsecutiveEmptyParagraphsNotPrecedingBreak | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountConsecutiveEmptyParagraphsNotPrecedingBreak"
    Resume PROC_EXIT
End Function

Public Function CountEmptyParasAfterH2() As Long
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
    Debug.Print "ERROR in aeTestsParagraphsClass.CountEmptyParasAfterH2 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountEmptyParasAfterH2"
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
Public Function CountWhitespacePaddedEmptyParagraphs() As Long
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
    Debug.Print "ERROR in aeTestsParagraphsClass.CountWhitespacePaddedEmptyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountWhitespacePaddedEmptyParagraphs"
    Resume PROC_EXIT
End Function

' Test 23: Heading 2 paragraphs preceded by an empty paragraph. Avoids indexing (.Item(i)) - slow in Word; only trims the text
' once per loop.
Public Function CountDeleteEmptyParagraphsBeforeHeading2() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim prevText As String
    Dim prevIsEmpty As Boolean
    Dim matchCount As Long
    Dim paraCount As Long
    Application.ScreenUpdating = False
    ' Loop through paragraphs only once
    For Each para In ActiveDocument.Range.Paragraphs
        paraCount = paraCount + 1
        If para.Style = "Heading 2" Then
            If prevIsEmpty Then matchCount = matchCount + 1
        End If
        ' Determine if current paragraph is empty (ignoring whitespace)
        prevText = Trim(para.Range.Text)
        prevIsEmpty = (prevText = "" Or prevText = Chr(13)) ' Chr(13) is vbCr
        ' Keep Word responsive every 500 paragraphs
        If paraCount Mod 500 = 0 Then DoEvents
    Next para
    Application.ScreenUpdating = True
    CountDeleteEmptyParagraphsBeforeHeading2 = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountDeleteEmptyParagraphsBeforeHeading2 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountDeleteEmptyParagraphsBeforeHeading2"
    Resume PROC_EXIT
End Function

' Test 38: "Empty" here = paragraph range text is exactly Chr(13) (the pilcrow), length = 1. This is a baseline-style test
' (expected > 0), so a single first-hit hint is not diagnostic. Instead, emit one row per occurrence to rpt\EmptyParagraphs.txt
' (overwrite each run) so the operator can git-diff the file to find the new entry when the Count drifts.
' Speed-up 2026-10-19: read each paragraph's Range/Text once (was Range.Text twice per paragraph) and carry the previous
' paragraph's text forward instead of ActiveDocument.Paragraphs(idx - 1), an O(idx) lookup per empty paragraph. Output
' (rpt\EmptyParagraphs.txt) is unchanged.
Public Function CountEmptyParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim emptyCount As Long
    Dim idx As Long
    Dim paraText As String
    Dim lastParaText As String
    Dim docEnd As Long
    Dim oStream As Object
    Set oStream = OpenEmptyParagraphsReport
    docEnd = ActiveDocument.Content.End
    LoadSectionStarts
    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        paraText = para.Range.Text
        If Len(paraText) = 1 And paraText = vbCr Then
            emptyCount = emptyCount + 1
            oStream.WriteLine para.Range.Information(wdActiveEndPageNumber) & _
                vbTab & idx & vbTab & EmptyParagraphKind(para, docEnd) & vbTab & AnsiSafe(PreviousSnippet(lastParaText, idx))
        End If
        lastParaText = paraText
    Next para
    oStream.Close
    m_sharedState.TestHint = emptyCount & " empty paragraphs - see rpt\EmptyParagraphs.txt"
    CountEmptyParagraphs = emptyCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountEmptyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    ' Close the FSO stream defensively, after the report (closing resets Err). Safe if oStream is Nothing or already closed.
    CloseStreamQuietly oStream
    m_sharedState.NoteFunctionError "CountEmptyParagraphs"
    Resume PROC_EXIT
End Function

' Test 38's report file with its header line. FSO.CreateTextFile instead of VBA "Open For Output" avoids Err 55 ("File already
' open") when a previous run leaked a handle or another reader (WSL/editor/sync agent) holds an advisory share. FSO writes
' CRLF line terminators on Windows; ASCII (unicode=False) matches the byte layout of the prior Open-mode output, so the file
' diffs cleanly across the transition.
Private Function OpenEmptyParagraphsReport() As Object
    Dim folderPath As String
    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    Set OpenEmptyParagraphsReport = CreateObject("Scripting.FileSystemObject").CreateTextFile( _
        folderPath & "\EmptyParagraphs.txt", True, False)
    OpenEmptyParagraphsReport.WriteLine "page" & vbTab & "paragraph_idx" & vbTab & "kind" & vbTab & "prev_snippet"
End Function

' Pre-built section start position -> SectionStart map (Test 38). Used to resolve the subtype when an empty paragraph is
' followed by Chr(12) (the section/page break character): a Chr(12) whose position+1 hits a section's Range.Start is a
' section break; otherwise a plain page break.
Private Sub LoadSectionStarts()
    Dim si As Long
    m_secCount = ActiveDocument.Sections.Count
    ReDim m_secStartPos(1 To m_secCount)
    ReDim m_secStartType(1 To m_secCount)
    For si = 1 To m_secCount
        m_secStartPos(si) = ActiveDocument.Sections(si).Range.Start
        m_secStartType(si) = ActiveDocument.Sections(si).PageSetup.SectionStart
    Next si
End Sub

' The snippet of the paragraph before an empty one (Test 38), sanitized: embedded CR/LF/TAB stripped so the TSV format stays
' one row per occurrence and lines end cleanly with CRLF.
Private Function PreviousSnippet(ByVal lastParaText As String, ByVal idx As Long) As String
    If idx > 1 Then
        PreviousSnippet = Left(lastParaText, SNIPPET_LENGTH)
    Else
        PreviousSnippet = "(start of document)"
    End If
    PreviousSnippet = RTrim$(Replace(Replace(Replace(PreviousSnippet, vbCr, " "), vbLf, " "), vbTab, " "))
End Function

' Test 38's kind column. Priority: PBB > Chr(12)-after (section vs page) > Chr(14)-after (column break) > Bare. Detection is
' driven by the character at position para.Range.End (the byte after the paragraph's pilcrow), cross-referenced with section
' start positions to distinguish section breaks from plain page breaks. Labels match Word's Layout > Breaks menu:
'   SBNP = Section Break (Next Page)        wdSectionNewPage
'   SBC  = Section Break (Continuous)       wdSectionContinuous
'   SBEP = Section Break (Even Page)        wdSectionEvenPage
'   SBOP = Section Break (Odd Page)         wdSectionOddPage
'   SBNC = Section Break (New Column)       wdSectionNewColumn
'   PBB  = ParagraphFormat.PageBreakBefore = True
'   PB   = followed by Chr(12) that is NOT a section boundary
'   CB   = followed by Chr(14) column break
'   Bare = none of the above
Private Function EmptyParagraphKind(ByVal para As Word.Paragraph, ByVal docEnd As Long) As String
    Dim nxCode As Long
    If para.Range.ParagraphFormat.PageBreakBefore Then
        EmptyParagraphKind = "PBB"
    ElseIf para.Range.End < docEnd Then
        nxCode = AscW(ActiveDocument.Range(para.Range.End, para.Range.End + 1).Text)
        If nxCode = PAGE_BREAK_CODE Then
            EmptyParagraphKind = PageBreakKind(para.Range.End + 1)
        ElseIf nxCode = COLUMN_BREAK_CODE Then
            EmptyParagraphKind = "CB"
        Else
            EmptyParagraphKind = "Bare"
        End If
    Else
        EmptyParagraphKind = "Bare"
    End If
End Function

' A Chr(12) right before position afterBreak: the section break kind when a section (after the first) starts there, else PB.
Private Function PageBreakKind(ByVal afterBreak As Long) As String
    Dim si As Long
    PageBreakKind = "PB"
    For si = 2 To m_secCount
        If m_secStartPos(si) = afterBreak Then
            Select Case m_secStartType(si)
                Case wdSectionNewPage:    PageBreakKind = "SBNP"
                Case wdSectionContinuous: PageBreakKind = "SBC"
                Case wdSectionEvenPage:   PageBreakKind = "SBEP"
                Case wdSectionOddPage:    PageBreakKind = "SBOP"
                Case wdSectionNewColumn:  PageBreakKind = "SBNC"
                Case Else:                PageBreakKind = "SB?"
            End Select
            Exit Function
        End If
    Next si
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
Public Function CountEmptyParagraphsWithInlineContent() As Long
    On Error GoTo PROC_ERR
' Performance: iterate the typically-small Fields / Bookmarks /
' InlineShapes collections once each, rather than asking every paragraph
' "do you contain any". The per-paragraph approach forces Word to scope
' each collection by Range, which is O(N x layout) on long docs.
    Dim candidates As Object  ' dict keyed by paragraph Range.Start to dedup
    Dim fld As Word.Field
    Dim bm As Word.Bookmark
    Dim shp As Word.InlineShape
    Dim key As Variant
    Dim emptyCount As Long
    Set candidates = CreateObject("Scripting.Dictionary")
    For Each fld In ActiveDocument.Fields
        AddCandidate candidates, fld.Code.Paragraphs(1)
    Next fld
    For Each bm In ActiveDocument.Bookmarks
        AddCandidate candidates, bm.Range.Paragraphs(1)
    Next bm
    For Each shp In ActiveDocument.InlineShapes
        AddCandidate candidates, shp.Range.Paragraphs(1)
    Next shp
    For Each key In candidates.Keys
        If LenB(Trim$(Replace(candidates(key).Range.Text, vbCr, ""))) = 0 Then emptyCount = emptyCount + 1
    Next key
    CountEmptyParagraphsWithInlineContent = emptyCount

PROC_EXIT:
    Set candidates = Nothing
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountEmptyParagraphsWithInlineContent | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountEmptyParagraphsWithInlineContent"
    CountEmptyParagraphsWithInlineContent = -1
    Resume PROC_EXIT
End Function

' Test 74: a paragraph once, keyed by its start.
Private Sub AddCandidate(ByVal candidates As Object, ByVal para As Word.Paragraph)
    If Not candidates.Exists(CStr(para.Range.Start)) Then candidates.Add CStr(para.Range.Start), para
End Sub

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
Public Function CountBareEmptyParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim bareCount As Long
    Dim idx As Long
    Dim docEnd As Long
    Dim nxCode As Long
    docEnd = ActiveDocument.Content.End
    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        If Len(para.Range.Text) = 1 And para.Range.Text = vbCr Then
            If Not para.Range.ParagraphFormat.PageBreakBefore Then
                If para.Range.End < docEnd Then
                    nxCode = AscW(ActiveDocument.Range(para.Range.End, para.Range.End + 1).Text)
                    If nxCode <> PAGE_BREAK_CODE And nxCode <> COLUMN_BREAK_CODE Then
                        bareCount = bareCount + 1
                        If m_sharedState.TestHint = "" Then m_sharedState.TestHint = BareEmptyHint(para, idx, "")
                    End If
                Else
                    ' At end-of-document, no following char to inspect.
                    bareCount = bareCount + 1
                    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = BareEmptyHint(para, idx, " (EOD)")
                End If
            End If
        End If
    Next para
    CountBareEmptyParagraphs = bareCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountBareEmptyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountBareEmptyParagraphs"
    Resume PROC_EXIT
End Function

' Test 80's First-hit hint: the page and the paragraph number of the first bare empty paragraph.
Private Function BareEmptyHint(ByVal para As Word.Paragraph, ByVal idx As Long, ByVal suffix As String) As String
    BareEmptyHint = "page " & para.Range.Information(wdActiveEndPageNumber) & " : paragraph #" & idx & suffix
End Function

Private Function HasBreakAtRunBoundary(lastEmpty As Word.Paragraph, nextContent As Word.Paragraph) As Boolean
    Dim emptyText As String

    If nextContent.PageBreakBefore Then
        HasBreakAtRunBoundary = True
        Exit Function
    End If

    emptyText = lastEmpty.Range.Text
    If InStr(emptyText, Chr(PAGE_BREAK_CODE)) > 0 Or InStr(emptyText, Chr(COLUMN_BREAK_CODE)) > 0 Then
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
    Dim runStart As Word.Range
    Set runStart = runStartPara.Range
    FormatEmptyRunHint = "Page " & runStart.Information(wdActiveEndAdjustedPageNumber) _
        & ", line " & runStart.Information(wdFirstCharacterLineNumber) _
        & ": " & runLen & " consecutive empty paragraphs"
End Function

'====================================================================
' Batch 6 (R1217-19 MP-3b, 2026-12-31): Tests 13 to 18, 37, 39 to 41, 43, 51 and 79, moved from aeBibleClass.cls; what
' each counts is unchanged. Dead code went with the move: the unread colour tally of Test 13, the review mode of Test 79
' (always off; its MsgBox could never run) and its per-suffix counts (read only by a commented-out print).
'====================================================================

' Test 13: empty paragraphs (only the paragraph mark) whose font has a theme colour.
Public Function CountEmptyParasWithNoThemeColor()
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim rng As Word.Range
    Dim emptyParaCount As Long

    emptyParaCount = 0
    For Each para In ActiveDocument.Paragraphs
        Set rng = para.Range
        If Len(rng.Text) = 1 Then ' Only the paragraph mark
            If rng.Font.TextColor.ObjectThemeColor <> NO_THEME_COLOR Then
                emptyParaCount = emptyParaCount + 1
            End If
        End If
    Next para
    CountEmptyParasWithNoThemeColor = emptyParaCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountEmptyParasWithNoThemeColor | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountEmptyParasWithNoThemeColor"
    Resume PROC_EXIT
End Function

' Test 14: white paragraph marks; selects the first.
Public Function CountWhiteParagraphMarks() As Long
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim hitCount As Long
    Dim firstFound As Boolean

    hitCount = 0
    firstFound = False
    Set rng = ActiveDocument.Content
    With rng.Find
        .ClearFormatting
        .Font.Color = RGB(255, 255, 255) ' RGB value for white
        .Text = "^p"
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            If rng.Font.Color = RGB(255, 255, 255) Then
                hitCount = hitCount + 1
                If Not firstFound Then
                    rng.Select
                    firstFound = True
                End If
            End If
        Loop
    End With
    CountWhiteParagraphMarks = hitCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountWhiteParagraphMarks | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountWhiteParagraphMarks"
    Resume PROC_EXIT
End Function

' Test 15: sections with "Different First Page" set; the hint names the first.
Public Function CountSectionsWithDifferentFirstPage() As Long
    On Error GoTo PROC_ERR

    Dim sec As Word.Section
    Dim hitCount As Long
    Dim secIndex As Long

    Application.ScreenUpdating = False
    hitCount = 0
    secIndex = 0
    For Each sec In ActiveDocument.Sections
        secIndex = secIndex + 1
        If sec.PageSetup.DifferentFirstPageHeaderFooter Then
            hitCount = hitCount + 1
            If m_sharedState.TestHint = "" Then _
                m_sharedState.TestHint = "Section " & secIndex & " (page " & _
                    sec.Range.Information(wdActiveEndAdjustedPageNumber) & _
                    "): DifferentFirstPageHeaderFooter=True"
        End If
    Next sec
    Application.ScreenUpdating = True
    CountSectionsWithDifferentFirstPage = hitCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountSectionsWithDifferentFirstPage | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountSectionsWithDifferentFirstPage"
    Resume PROC_EXIT
End Function

' Test 16: the paragraphs of the document.
Public Function CountTotalParagraphs() As Long
    On Error GoTo PROC_ERR

    CountTotalParagraphs = ActiveDocument.Paragraphs.Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountTotalParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountTotalParagraphs"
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
Public Function CountActiveHyperlinks() As Long
    On Error GoTo PROC_ERR

    Dim story As Word.Range
    Dim linkCount As Long
    linkCount = 0
    For Each story In ActiveDocument.StoryRanges
        linkCount = linkCount + story.Hyperlinks.Count
    Next story
    CountActiveHyperlinks = linkCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountActiveHyperlinks | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountActiveHyperlinks"
    Resume PROC_EXIT
End Function

' Test 18: paragraphs whose style name contains "Heading 1".
Public Function CountHeading1() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim heading1Count As Long

    heading1Count = 0
    For Each para In ActiveDocument.Paragraphs
        If para.Style Like "*Heading 1*" Then
            heading1Count = heading1Count + 1
        End If
    Next para
    CountHeading1 = heading1Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountHeading1 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountHeading1"
    Resume PROC_EXIT
End Function

' Test 37: paragraphs that are only a tab and the paragraph mark. The final paragraph of a Word document cannot be
' deleted and may keep leftover tab formatting; it is counted like any other (the old code had a branch for it that
' counted it the same way).
Public Function CountDocTabOnlyParagraphs() As Long
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim countTabOnly As Long

    countTabOnly = 0
    For Each para In ActiveDocument.Paragraphs
        If para.Range.Text = vbTab & vbCr Then
            countTabOnly = countTabOnly + 1
        End If
    Next para
    CountDocTabOnlyParagraphs = countTabOnly

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountDocTabOnlyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountDocTabOnlyParagraphs"
    Resume PROC_EXIT
End Function

' Test 39: paragraph marks in Arial Black 8 pt, automatic or black; selects the first.
Public Function CountParagraphMarks_ArialBlack() As Long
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
                End If
            End If
        End With
    Next para
    CountParagraphMarks_ArialBlack = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountParagraphMarks_ArialBlack | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountParagraphMarks_ArialBlack"
    Resume PROC_EXIT
End Function

' Test 40: paragraph marks in Arial Black 8 pt dark red; selects the first, and the hint gives its page (no Stop: MP-3d).
Public Function CountParagraphMarks_ArialBlackDarkRed() As Long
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
                    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = "page " & _
                        paraRange.Information(wdActiveEndAdjustedPageNumber) & ": Arial Black 8pt DarkRed paragraph mark"
                End If
            End If
        End With
    Next para
    CountParagraphMarks_ArialBlackDarkRed = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountParagraphMarks_ArialBlackDarkRed | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountParagraphMarks_ArialBlackDarkRed"
    Resume PROC_EXIT
End Function

' Test 41: Words of Jesus text in Arial Black 8 pt dark red that does not start in EmphasisRed; selects the first.
Public Function Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed()
    On Error GoTo PROC_ERR

    Dim rng As Word.Range
    Dim totalCount As Long
    Dim foundFirst As Boolean

    Set rng = ActiveDocument.Content.Duplicate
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
    If foundFirst Then Debug.Print "First match selected. Total matches (excluding EmphasisRed): " & totalCount
    Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed = totalCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "Count_ArialBlack8pt_Normal_DarkRed_NotEmphasisRed"
    Resume PROC_EXIT
End Function

' Test 43: paragraphs whose paragraph mark is dark red.
Public Function CountParagraphMarksWithDarkRedFormatting()
    On Error GoTo PROC_ERR

    Dim para As Word.Paragraph
    Dim hitCount As Long

    hitCount = 0
    For Each para In ActiveDocument.Paragraphs
        With para.Range.Characters.Last.Font
            If .Color = wdColorDarkRed Then
                hitCount = hitCount + 1
            End If
        End With
    Next para
    CountParagraphMarksWithDarkRedFormatting = hitCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsParagraphsClass.CountParagraphMarksWithDarkRedFormatting | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountParagraphMarksWithDarkRedFormatting"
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
Public Function CountHeading2() As Long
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
    Debug.Print "ERROR in aeTestsParagraphsClass.CountHeading2 | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountHeading2"
    Resume PROC_EXIT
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
'      (CountOrdinalSuffix, one Find per suffix)
'   3. Verifies the immediately preceding character is a digit (0-9)
'   4. Maintains a grand total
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
'   - The review mode (a Yes/No MsgBox per match, always off) was removed
'     at the move into this class (R1217-19 MP-3b batch 6).
'
'===============================================================================
Public Function CountNumericOrdinals() As Long
    On Error GoTo PROC_ERR

    Dim ordinalTotal As Long
    Dim suffixes As Variant
    Dim suffixIdx As Long

    Application.ScreenUpdating = False
    Application.StatusBar = "Counting numeric ordinals..."
    suffixes = Array("st", "nd", "rd", "th")
    For suffixIdx = LBound(suffixes) To UBound(suffixes)
        Application.StatusBar = "Scanning superscript '" & suffixes(suffixIdx) & "'..."
        DoEvents
        ordinalTotal = ordinalTotal + CountOrdinalSuffix(ActiveDocument, CStr(suffixes(suffixIdx)))
    Next suffixIdx
    Application.ScreenUpdating = True
    Application.StatusBar = False
    CountNumericOrdinals = ordinalTotal

PROC_EXIT:
    Exit Function
PROC_ERR:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Debug.Print "ERROR in aeTestsParagraphsClass.CountNumericOrdinals | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountNumericOrdinals"
    Resume PROC_EXIT
End Function

' Test 79: the superscript matches of one suffix that follow a digit; the hint names the first of the test.
' No handler: an error goes to CountNumericOrdinals.
Private Function CountOrdinalSuffix(ByVal targetDoc As Word.Document, ByVal suffix As String) As Long
    Dim rng As Word.Range
    Dim hitCount As Long

    Set rng = targetDoc.Content
    With rng.Find
        .ClearFormatting
        .Text = suffix
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .Font.Superscript = True   ' REQUIRED
    End With
    Do While rng.Find.Execute
        If rng.Start > targetDoc.Content.Start Then
            If targetDoc.Range(rng.Start - 1, rng.Start).Text Like "[0-9]" Then
                hitCount = hitCount + 1
                If m_sharedState.TestHint = "" Then _
                    m_sharedState.TestHint = "page " & rng.Information(wdActiveEndPageNumber) & _
                                 " : " & targetDoc.Range(rng.Start - 1, rng.End).Text
            End If
        End If
        rng.Collapse wdCollapseEnd
        DoEvents   ' keeps Word responsive
    Loop
    CountOrdinalSuffix = hitCount
End Function

' Alone (a basStyleInspector stub, a probe) the class keeps its own state; the runner replaces it with the shared one.
Private Sub Class_Initialize()
    Set m_sharedState = New aeTestStateClass
End Sub

' aeBibleClass: the hint and error of every test go to the runner's one aeTestStateClass.
Friend Sub UseState(ByVal sharedState As aeTestStateClass)
    Set m_sharedState = sharedState
End Sub
