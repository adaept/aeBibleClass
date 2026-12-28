Attribute VB_Name = "basParallelsTimeline"
Option Explicit
Option Compare Text

' Classification: back-matter content builder and its test (R1224-18, aeBibleAddin review 2026-12-24, owner decisions 2026-12-27;
' plan: aeBibleAddin rvw/Historical Parallels Timeline Plan R1224-18 2026-12-27.md, prototype and measurements in its section 8).
'
' The six Historical Parallels timelines of the author's back matter (printed pages 959 and 960) are one diagram: two histories
' of six segments each, the same text everywhere, with blue bars under one segment (1 to 6). Each timeline is a 6-row, 6-column
' Word table built from the data file data/historical-parallels.<tag>.txt beside the docm (key = value lines, see its header):
'   row 1  title of history 1 and its arrow (cells 1 to 5 merged) | end label (cell 6)
'   row 2  the six labels of history 1; each cell's left border is a post, the last cell's right border the closing post
'   row 3  the baseline of history 1: a thin row of shaded cells, black, the chosen segment blue; the posts run through it
'   rows 4 to 6  the same for history 2
' Why the baseline is shading, not a border (prototype, 2026-12-27): as a cell BORDER, Word links the edge between a row and a
' merged cell below it into one border (a blue bar under the merged title cell was lost), and the posts and the baseline met at
' corners where Word chose which to draw (bars of 46.1, 50.4 or 54.7 pt). Shading has no corners: every bar is about 45.8 pt
' between two posts. Narrow post CELLS are impossible: Word refuses a column under about 12 pt (Run-time error 4608).
'
' RebuildParallelsTimelinesInDocm (the owner's entry point) replaces the six drawings by tables, or rebuilds the six tables at
' their bookmarks HP_Timeline_1 to HP_Timeline_6 (after a change of the data file). CountParallelsTimelineMismatches is Test 109.

Private Const STYLE_TITLE As String = "ParallelHeader"
Private Const STYLE_SEGMENT As String = "ParallelText"
Private Const STYLE_TABLE As String = "Table Grid"     ' as the two Bible index tables
Private Const SEGMENT_COUNT As Long = 6
Private Const TABLE_ROWS As Long = 6                 ' per history: title, labels, baseline
Private Const ROWS_PER_HISTORY As Long = 3
Private Const TIMELINES As Long = 6
Private Const MIN_GROUP_ITEMS As Long = 20           ' the timeline drawings have 24 or 26 shapes; no other drawing has 20
Private Const SEGMENT_WIDTH_PT As Single = 50.4      ' post centre to post centre in the drawings (the 1008-twip tab spacing)
Private Const LEFT_INDENT_PT As Single = 46.3        ' first post of the drawings: 36.1 pt group offset + 10.2 pt inside
Private Const POSTS_PT As Single = 14.4              ' the posts' height in the drawings (182479 EMU): label row + baseline row
Private Const BASELINE_PT As Single = 4.5            ' the baseline's thickness (the drawings' lines are 5 pt)
Private Const LABEL_ROW_PT As Single = POSTS_PT - BASELINE_PT
Private Const TITLE_SPACE_PT As Single = 6           ' space above each title row
Private Const BLUE_RGB As Long = &HF4CB61            ' the drawings' blue: accent4 lighter 40% (lumMod 60%, lumOff 40%) = #61CBF4
Private Const BOOKMARK_PREFIX As String = "HP_Timeline_"
Private Const DATA_FOLDER As String = "data"
Private Const DATA_STEM As String = "historical-parallels."
Private Const DATA_TAG As String = "en-US"
Private Const DATA_KEYS As String = "direction row1.title row1.end row1.years row2.title row2.end row2.years label arrow"
Private Const LABEL_NUMBER As String = "{n}"
Private Const CODE_POINT_PREFIX As String = "U+"
Private Const CELL_END_CHARS As Long = 2             ' a cell's Range.Text ends in Chr(13) & Chr(7)

' ------------------------------------------------------------------ entry points ----

' The owner's entry point: run on the open docm (Immediate window: RebuildParallelsTimelinesInDocm), then save.
Public Sub RebuildParallelsTimelinesInDocm()
    Debug.Print "RebuildParallelsTimelines: " & RebuildAllParallelsTimelines(ActiveDocument.Name) & _
        " timeline(s) built (6 expected; -1 = nothing changed, see the line above)"
End Sub

' Replaces the six timeline drawings of the document docName by tables (segments 1 to 6 in document order) or, when there are no
' drawings, rebuilds the six tables at their bookmarks. Returns 6, or -1 (nothing changed) when the data file is missing or the
' document has neither six drawings nor six bookmarks.
Public Function RebuildAllParallelsTimelines(ByVal docName As String) As Long
    On Error GoTo PROC_ERR
    Dim oDoc As Word.Document
    Dim oData As Object
    Dim vShapes As Variant
    Dim nTimeline As Long
    RebuildAllParallelsTimelines = -1
    Set oDoc = Documents(docName)
    Set oData = ReadTimelineData(DataPathFor(oDoc))
    If oData Is Nothing Then Debug.Print "basParallelsTimeline: no usable data file " & DataPathFor(oDoc): Exit Function
    vShapes = TimelineGroupsInOrder(oDoc)
    If UBound(vShapes) = TIMELINES Then
        For nTimeline = TIMELINES To 1 Step -1         ' back to front: the earlier positions stay valid
            ReplaceDrawing oDoc, vShapes(nTimeline), nTimeline, oData
        Next nTimeline
    ElseIf UBound(vShapes) = 0 And BookmarksFound(oDoc) = TIMELINES Then
        For nTimeline = TIMELINES To 1 Step -1
            ReplaceTable oDoc, nTimeline, oData
        Next nTimeline
    Else
        Debug.Print "basParallelsTimeline: " & UBound(vShapes) & " drawing(s), " & BookmarksFound(oDoc) & " bookmark(s); 6 of one expected"
        Exit Function
    End If
    oDoc.Styles(STYLE_SEGMENT).ParagraphFormat.TabStops.ClearAll   ' decision D-5: the table needs no tab stops
    RebuildAllParallelsTimelines = TIMELINES
    Exit Function
PROC_ERR:
    Debug.Print "basParallelsTimeline.RebuildAllParallelsTimelines: error " & Err.Number & " " & Err.Description
    RebuildAllParallelsTimelines = -1
End Function

' Test 109: the number of differences between the six timelines of the active document and the data file (a missing bookmark, a
' wrong text, a wrong baseline colour, a timeline drawing left over); -1 when the data file is missing. Prints the first ones.
Public Function CountParallelsTimelineMismatches() As Long
    On Error GoTo PROC_ERR
    Dim oDoc As Word.Document
    Dim oData As Object
    Dim nTimeline As Long
    Dim nBad As Long
    Set oDoc = ActiveDocument
    Set oData = ReadTimelineData(DataPathFor(oDoc))
    CountParallelsTimelineMismatches = -1
    If oData Is Nothing Then Debug.Print "Test 109: no usable data file " & DataPathFor(oDoc): Exit Function
    nBad = UBound(TimelineGroupsInOrder(oDoc))
    If nBad > 0 Then Debug.Print "Test 109: " & nBad & " timeline drawing(s) left; run RebuildParallelsTimelinesInDocm"
    For nTimeline = 1 To TIMELINES
        If oDoc.Bookmarks.Exists(BOOKMARK_PREFIX & nTimeline) Then
            nBad = nBad + TableMismatches(oDoc.Bookmarks(BOOKMARK_PREFIX & nTimeline).Range.Tables(1), nTimeline, oData)
        Else
            Debug.Print "Test 109: no bookmark " & BOOKMARK_PREFIX & nTimeline
            nBad = nBad + 1
        End If
    Next nTimeline
    CountParallelsTimelineMismatches = nBad
    Exit Function
PROC_ERR:
    Debug.Print "basParallelsTimeline.CountParallelsTimelineMismatches: error " & Err.Number & " " & Err.Description
    CountParallelsTimelineMismatches = -1
End Function

' ------------------------------------------------------------------ the builder ----

' Builds one timeline as a table in place of the (empty) paragraph oAt; nSegment is the blue segment of both histories, or of
' history 1 when nSegment2 is given. Returns the table.
Public Function BuildParallelsTimeline(ByVal oAt As Word.Range, ByVal nSegment As Long, ByVal oData As Object, _
                                       Optional ByVal nSegment2 As Long = 0) As Word.Table
    Dim oTbl As Word.Table
    Set oTbl = oAt.Document.Tables.Add(oAt, TABLE_ROWS, SEGMENT_COUNT)
    oTbl.Style = STYLE_TABLE
    oTbl.Borders.Enable = False
    oTbl.Range.Style = STYLE_SEGMENT
    oTbl.TopPadding = 0
    oTbl.BottomPadding = 0
    oTbl.LeftPadding = 0
    oTbl.RightPadding = 0
    oTbl.Columns.Width = SEGMENT_WIDTH_PT
    oTbl.ROWS.LeftIndent = LEFT_INDENT_PT
    oTbl.ROWS.AllowBreakAcrossPages = False
    If oData("direction") = "rtl" Then oTbl.TableDirection = wdTableDirectionRtl
    If nSegment2 = 0 Then nSegment2 = nSegment
    FillHistory oTbl, 1, "row1", nSegment, oData
    FillHistory oTbl, 1 + ROWS_PER_HISTORY, "row2", nSegment2, oData
    oTbl.Range.ParagraphFormat.KeepWithNext = True     ' the six rows stay on one page: AFTER the styles, which reset it
    oTbl.ROWS(TABLE_ROWS).Range.ParagraphFormat.KeepWithNext = False
    Set BuildParallelsTimeline = oTbl
End Function

' History sKey ("row1" or "row2") in rows nTitleRow (title), nTitleRow + 1 (labels) and nTitleRow + 2 (baseline).
Private Sub FillHistory(ByVal oTbl As Word.Table, ByVal nTitleRow As Long, ByVal sKey As String, ByVal nSegment As Long, _
                        ByVal oData As Object)
    Dim vYears As Variant
    Dim nCell As Long
    oTbl.Cell(nTitleRow, 1).Merge oTbl.Cell(nTitleRow, SEGMENT_COUNT - 1)
    oTbl.ROWS(nTitleRow).Range.Style = STYLE_TITLE
    oTbl.ROWS(nTitleRow).Range.ParagraphFormat.SpaceBefore = TITLE_SPACE_PT
    oTbl.Cell(nTitleRow, 1).Range.Text = TitleOf(oData, sKey)
    oTbl.Cell(nTitleRow, 2).Range.Text = oData(sKey & ".end")
    oTbl.Cell(nTitleRow, 2).Range.ParagraphFormat.Alignment = wdAlignParagraphRight
    SetRowHeight oTbl.ROWS(nTitleRow + 1), LABEL_ROW_PT
    SetRowHeight oTbl.ROWS(nTitleRow + 2), BASELINE_PT
    vYears = Split(oData(sKey & ".years"), ",")
    For nCell = 1 To SEGMENT_COUNT
        FillLabel oTbl.Cell(nTitleRow + 1, nCell), LabelOf(oData, vYears, nCell)
        oTbl.Cell(nTitleRow + 2, nCell).Shading.BackgroundPatternColor = IIf(nCell = nSegment, BLUE_RGB, wdColorBlack)
        SetBorder oTbl.Cell(nTitleRow + 1, nCell).Borders(wdBorderLeft)
        SetBorder oTbl.Cell(nTitleRow + 2, nCell).Borders(wdBorderLeft)
    Next nCell
    SetBorder oTbl.Cell(nTitleRow + 1, SEGMENT_COUNT).Borders(wdBorderRight)
    SetBorder oTbl.Cell(nTitleRow + 2, SEGMENT_COUNT).Borders(wdBorderRight)
End Sub

Private Sub SetRowHeight(ByVal oRow As Word.Row, ByVal sngHeight As Single)
    oRow.HeightRule = wdRowHeightExactly
    oRow.Height = sngHeight
End Sub

' One label cell: its label, centred.
Private Sub FillLabel(ByVal oCell As Word.Cell, ByVal sLabel As String)
    oCell.Range.Text = sLabel
    oCell.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    oCell.VerticalAlignment = wdCellAlignVerticalCenter
End Sub

' A post: a black 4.5 pt cell border.
Private Sub SetBorder(ByVal oBorder As Word.border)
    oBorder.LineStyle = wdLineStyleSingle
    oBorder.LineWidth = wdLineWidth450pt
    oBorder.Color = wdColorBlack
End Sub

Private Function TitleOf(ByVal oData As Object, ByVal sKey As String) As String
    TitleOf = oData(sKey & ".title") & " " & ArrowOf(oData("arrow"))
End Function

Private Function LabelOf(ByVal oData As Object, ByVal vYears As Variant, ByVal nCell As Long) As String
    LabelOf = Replace(oData("label"), LABEL_NUMBER, Trim$(vYears(nCell - 1)))
End Function

' "U+2192" -> the character.
Private Function ArrowOf(ByVal sCode As String) As String
    If Left$(sCode, Len(CODE_POINT_PREFIX)) <> CODE_POINT_PREFIX Then Exit Function
    ArrowOf = ChrW$(CLng("&H" & Mid$(sCode, Len(CODE_POINT_PREFIX) + 1)))
End Function

' ------------------------------------------------------------------ the check (Test 109) ----

' The differences of one table from the data file: its texts and its baseline colours.
Private Function TableMismatches(ByVal oTbl As Word.Table, ByVal nTimeline As Long, ByVal oData As Object) As Long
    Dim nBad As Long
    If oTbl.ROWS.Count <> TABLE_ROWS Then
        Debug.Print "Test 109: timeline " & nTimeline & " has " & oTbl.ROWS.Count & " rows, not " & TABLE_ROWS
        TableMismatches = 1
        Exit Function
    End If
    nBad = HistoryMismatches(oTbl, 1, "row1", nTimeline, oData)
    nBad = nBad + HistoryMismatches(oTbl, 1 + ROWS_PER_HISTORY, "row2", nTimeline, oData)
    TableMismatches = nBad
End Function

Private Function HistoryMismatches(ByVal oTbl As Word.Table, ByVal nTitleRow As Long, ByVal sKey As String, _
                                   ByVal nTimeline As Long, ByVal oData As Object) As Long
    Dim vYears As Variant
    Dim nCell As Long
    Dim nBad As Long
    Dim nWant As Long
    nBad = TextMismatch(oTbl.Cell(nTitleRow, 1), TitleOf(oData, sKey), nTimeline)
    nBad = nBad + TextMismatch(oTbl.Cell(nTitleRow, 2), oData(sKey & ".end"), nTimeline)
    vYears = Split(oData(sKey & ".years"), ",")
    For nCell = 1 To SEGMENT_COUNT
        nBad = nBad + TextMismatch(oTbl.Cell(nTitleRow + 1, nCell), LabelOf(oData, vYears, nCell), nTimeline)
        nWant = IIf(nCell = nTimeline, BLUE_RGB, wdColorBlack)
        If oTbl.Cell(nTitleRow + 2, nCell).Shading.BackgroundPatternColor <> nWant Then
            Debug.Print "Test 109: timeline " & nTimeline & ", " & sKey & ", segment " & nCell & ": baseline colour wrong"
            nBad = nBad + 1
        End If
    Next nCell
    HistoryMismatches = nBad
End Function

Private Function TextMismatch(ByVal oCell As Word.Cell, ByVal sWant As String, ByVal nTimeline As Long) As Long
    Dim sHave As String
    sHave = oCell.Range.Text
    sHave = Left$(sHave, Len(sHave) - CELL_END_CHARS)
    If sHave = sWant Then Exit Function
    Debug.Print "Test 109: timeline " & nTimeline & ": """ & sHave & """ where the data file has """ & sWant & """"
    TextMismatch = 1
End Function

' ------------------------------------------------------------------ the data file ----

' The data file of the docm: <docm folder>/data/historical-parallels.<tag>.txt.
Private Function DataPathFor(ByVal oDoc As Word.Document) As String
    DataPathFor = oDoc.Path & Application.PathSeparator & DATA_FOLDER & Application.PathSeparator & DATA_STEM & DATA_TAG & ".txt"
End Function

' The key = value pairs of the data file, or Nothing when the file is missing or lacks a key.
Private Function ReadTimelineData(ByVal sPath As String) As Object
    Dim oStream As Object
    Dim oData As Object
    Dim vLine As Variant
    Dim sLine As String
    Dim nEq As Long
    If Len(Dir$(sPath)) = 0 Then Exit Function
    Set oStream = CreateObject("ADODB.Stream")
    oStream.Type = 2                                   ' adTypeText
    oStream.Charset = "utf-8"
    oStream.Open
    oStream.LoadFromFile sPath
    Set oData = CreateObject("Scripting.Dictionary")
    For Each vLine In Split(Replace(oStream.ReadText, vbCr, vbNullString), vbLf)
        sLine = Trim$(vLine)
        nEq = InStr(sLine, "=")
        If Left$(sLine, 1) <> "#" And nEq > 1 Then oData(Trim$(Left$(sLine, nEq - 1))) = Trim$(Mid$(sLine, nEq + 1))
    Next vLine
    oStream.Close
    If HasEveryKey(oData) Then Set ReadTimelineData = oData
End Function

Private Function HasEveryKey(ByVal oData As Object) As Boolean
    Dim vKey As Variant
    For Each vKey In Split(DATA_KEYS, " ")
        If Not oData.Exists(vKey) Then Debug.Print "basParallelsTimeline: the data file has no key " & vKey: Exit Function
    Next vKey
    HasEveryKey = True
End Function

' ------------------------------------------------------------------ replacing ----

' A new paragraph after the drawing's anchor paragraph becomes the table; then the drawing goes.
Private Sub ReplaceDrawing(ByVal oDoc As Word.Document, ByVal oShape As Word.shape, ByVal nTimeline As Long, _
                           ByVal oData As Object)
    Dim oAnchor As Word.Paragraph
    Dim oTbl As Word.Table
    Set oAnchor = oShape.Anchor.Paragraphs(1)
    oAnchor.Range.InsertParagraphAfter
    Set oTbl = BuildParallelsTimeline(oAnchor.Next.Range, nTimeline, oData)
    oShape.Delete
    oDoc.Bookmarks.Add BOOKMARK_PREFIX & nTimeline, oTbl.Cell(1, 1).Range
End Sub

' The old table goes first, then a new paragraph after the paragraph above it becomes the new table. Not the other way round: a
' new table made directly above the old one would touch it, and Word merges two tables that touch (S5 run, 2026-12-27).
Private Sub ReplaceTable(ByVal oDoc As Word.Document, ByVal nTimeline As Long, ByVal oData As Object)
    Dim oOld As Word.Table
    Dim oAbove As Word.Paragraph
    Dim oTbl As Word.Table
    Set oOld = oDoc.Bookmarks(BOOKMARK_PREFIX & nTimeline).Range.Tables(1)
    Set oAbove = oOld.Range.Paragraphs(1).Previous
    oOld.Delete
    oAbove.Range.InsertParagraphAfter
    Set oTbl = BuildParallelsTimeline(oAbove.Next.Range, nTimeline, oData)
    oDoc.Bookmarks.Add BOOKMARK_PREFIX & nTimeline, oTbl.Cell(1, 1).Range
End Sub

Private Function BookmarksFound(ByVal oDoc As Word.Document) As Long
    Dim nTimeline As Long
    For nTimeline = 1 To TIMELINES
        If oDoc.Bookmarks.Exists(BOOKMARK_PREFIX & nTimeline) Then BookmarksFound = BookmarksFound + 1
    Next nTimeline
End Function

' The timeline drawings (groups of MIN_GROUP_ITEMS or more shapes) as Shape objects, 1-based, in document order of their anchors.
' Objects, not names: two of the six drawings are both named "Group 155", and Shapes(name) returns the first.
Private Function TimelineGroupsInOrder(ByVal oDoc As Word.Document) As Variant
    Dim vShapes() As Variant
    Dim vStarts() As Long
    Dim nFound As Long
    Dim oShape As Word.shape
    ReDim vShapes(0 To oDoc.Shapes.Count)
    ReDim vStarts(0 To oDoc.Shapes.Count)
    For Each oShape In oDoc.Shapes
        If IsTimelineGroup(oShape) Then
            nFound = nFound + 1
            Set vShapes(nFound) = oShape
            vStarts(nFound) = oShape.Anchor.Start
        End If
    Next oShape
    ReDim Preserve vShapes(0 To nFound)
    ReDim Preserve vStarts(0 To nFound)
    SortByStart vShapes, vStarts
    TimelineGroupsInOrder = vShapes
End Function

Private Function IsTimelineGroup(ByVal oShape As Word.shape) As Boolean
    If oShape.Type <> msoGroup Then Exit Function
    IsTimelineGroup = oShape.GroupItems.Count >= MIN_GROUP_ITEMS
End Function

Private Sub SortByStart(ByRef vShapes() As Variant, ByRef vStarts() As Long)
    Dim nOuter As Long
    Dim nInner As Long
    Dim oHold As Object
    Dim nStart As Long
    For nOuter = 2 To UBound(vShapes)
        Set oHold = vShapes(nOuter)
        nStart = vStarts(nOuter)
        nInner = nOuter - 1
        Do While nInner >= 1
            If vStarts(nInner) <= nStart Then Exit Do
            Set vShapes(nInner + 1) = vShapes(nInner)
            vStarts(nInner + 1) = vStarts(nInner)
            nInner = nInner - 1
        Loop
        Set vShapes(nInner + 1) = oHold
        vStarts(nInner + 1) = nStart
    Next nOuter
End Sub
