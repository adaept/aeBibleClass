Attribute VB_Name = "basPageLists"
Option Explicit
' ============================================================================
' basPageLists - the page-number lists of the docm (FU-143, owner 2026-12-02)
' ============================================================================
' The docm holds two lists whose page numbers are typed text, never Word
' fields: the Bible index (66 BibleIndexList rows, row n = the page of the
' Heading 1 of book n) and the Contents (ContentsRef rows: a tab, the title,
' a tab, the number). Measured 2026-12-02 on docm d2144e84: 65 of 66 index
' rows wrong (2 pages low from Leviticus on, Exodus a placeholder), the
' Contents 2 low after the Names of God appendix (Concordance, Maps,
' Divine Principle). This module regenerates and verifies both.
'
' The page is the DISPLAYED number (wdActiveEndAdjustedPageNumber) in the
' number style of the target's own section: lower-case roman in the study
' front matter (i to xix), arabic from Genesis (which continues the count,
' 20). The export's Pass 8 uses the physical page, which is right for the
' docx only (numbered from 1); the docm's front matter is numbered apart.
'
' Public:
'   CountBibleIndexPageMismatches  Test 106 (ActiveDocument), expected 0
'   CountContentsPageMismatches    Test 107 (ActiveDocument), expected 0
'   ListPageListMismatches         the hint: every wrong row to the Immediate window
'   RegeneratePageListsInDocm      the owner's entry point (ActiveDocument)
'   RegeneratePageLists(oDoc)      patch until stable; returns the mismatches left
'   PageListMismatchesIn(oDoc, sWhich, colOut)   the shared check ("index", "contents")
' A document without any ContentsRef row (the docx) has no Contents to check: 0.
' ============================================================================

Private Const STYLE_INDEX_ROW As String = "BibleIndexList"
Private Const STYLE_CONTENTS_ROW As String = "ContentsRef"
Private Const STYLE_BOOK As String = "Heading 1"
Private Const MAX_PASSES As Long = 5
Private Const ROMAN_LOWER As Long = 2           ' wdPageNumberStyleLowercaseRoman
Private Const ADJUSTED_PAGE As Long = 1         ' wdActiveEndAdjustedPageNumber
Private Const FIND_STOP As Long = 0             ' wdFindStop
Private Const COLLAPSE_START As Long = 1        ' wdCollapseStart
Private Const COLLAPSE_END As Long = 0          ' wdCollapseEnd
Private Const MSO_GROUP As Long = 6             ' msoGroup
Private Const BOOKS_IN_CANON As Long = 66
Private Const WHICH_INDEX As String = "index"
Private Const WHICH_CONTENTS As String = "contents"
Private Const REPORT_NAME As String = "PageLists.txt"

' The Contents targets, written ONCE (the order is the order of the rows):
' row title | target paragraph style | target paragraph text | BOX = the target is in a text box (alone or in a group).
' In DOCUMENT order: a missing row is added after the row before it in this list, so the order is the order of the pages.
' Measured 2026-12-02 on docm d2144e84; "Names of God" (the back matter after Revelation, page 926, before the Concordance)
' added by the owner's decision of 2026-12-02.
Private Function ContentsTargets() As Variant
    Dim sDash As String
    sDash = ChrW(8211)
    ContentsTargets = Array( _
        "Acknowledgments|Acknowledgments|Acknowledgments|", _
        "Contents|Contents|Contents|", _
        "Books of the Bible and abbreviations|BibleIndex|Books of the Hebrew Bible|", _
        "Introduction|Introduction|Introduction|", _
        "Topical Index|TitleOnePage|Topical Index|", _
        "EDP" & sDash & "Topical Study|Introduction|EDP" & sDash & "Topical Study|", _
        "EDP" & sDash & "Topical Index Cross Reference|Introduction|EDP" & sDash & "Topical Index Cross Reference|", _
        "The Hebrew Bible (Old Testament)|Title|The Hebrew Bible|", _
        "Historical Parallels Chart|Introduction|Historical Parallels Chart|BOX", _
        "The New Testament|Title|New Testament|", _
        "Names of God|RWBBackHeading|Names of God|", _
        "Biblical Concordance References|TitleOnePage|Bible Concordance|", _
        "Bible Maps|Introduction|Bible Maps|", _
        "The Divine Principle An Introduction|CenterSubText|An Introduction|")
End Function

' ---------------------------------------------------------------- tests ----

Public Function CountBibleIndexPageMismatches() As Long
    Dim colOut As New Collection
    ActiveDocument.Repaginate
    CountBibleIndexPageMismatches = PageListMismatchesIn(ActiveDocument, WHICH_INDEX, colOut)
End Function

Public Function CountContentsPageMismatches() As Long
    Dim colOut As New Collection
    ActiveDocument.Repaginate
    CountContentsPageMismatches = PageListMismatchesIn(ActiveDocument, WHICH_CONTENTS, colOut)
End Function

Public Sub ListPageListMismatches()
    Dim colOut As New Collection
    Dim vLine As Variant
    ActiveDocument.Repaginate
    PageListMismatchesIn ActiveDocument, WHICH_INDEX, colOut
    PageListMismatchesIn ActiveDocument, WHICH_CONTENTS, colOut
    For Each vLine In colOut
        Debug.Print vLine
    Next vLine
    Debug.Print colOut.Count & " page-list mismatch(es)"
End Sub

' ---------------------------------------------------------- regenerate ----

Public Sub RegeneratePageListsInDocm()
    Dim lLeft As Long
    lLeft = RegeneratePageLists(ActiveDocument)
    ' The status goes to the Immediate window, never a MsgBox (owner 2026-12-02).
    Debug.Print "RegeneratePageListsInDocm (FU-143): " & lLeft & " mismatch(es) left (0 is the only good result)"
    Debug.Print "Report: " & ActiveDocument.Path & Application.PathSeparator & "rpt" & Application.PathSeparator & REPORT_NAME
    Debug.Print "Next: save the document, then run the tests."
End Sub

' Patches every wrong row (and adds a missing Contents row) until a pass finds nothing to change; then checks once more.
Public Function RegeneratePageLists(ByVal oDoc As Object) As Long
    Dim lPass As Long
    Dim lFixed As Long
    Dim colLog As New Collection
    Dim colLeft As New Collection
    For lPass = 1 To MAX_PASSES
        oDoc.Repaginate
        lFixed = FixLists(oDoc, colLog)
        colLog.Add "pass " & lPass & ": " & lFixed & " row(s) changed"
        If lFixed = 0 Then Exit For
    Next lPass
    oDoc.Repaginate
    RegeneratePageLists = PageListMismatchesIn(oDoc, WHICH_INDEX, colLeft) + PageListMismatchesIn(oDoc, WHICH_CONTENTS, colLeft)
    WritePageListReport oDoc, colLog, colLeft
End Function

' ------------------------------------------------------------- the check ----

' Adds one line per wrong row to colOut and returns how many it added. Read-only.
Public Function PageListMismatchesIn(ByVal oDoc As Object, ByVal sWhich As String, ByVal colOut As Collection) As Long
    Dim lBefore As Long
    lBefore = colOut.Count
    If sWhich = WHICH_INDEX Then
        CheckBibleIndex oDoc, colOut, False
    Else
        CheckContents oDoc, colOut, False
    End If
    PageListMismatchesIn = colOut.Count - lBefore
End Function

Private Function FixLists(ByVal oDoc As Object, ByVal colLog As Collection) As Long
    Dim colFixed As New Collection
    CheckBibleIndex oDoc, colFixed, True
    CheckContents oDoc, colFixed, True
    Dim vLine As Variant
    For Each vLine In colFixed
        colLog.Add "  " & vLine
    Next vLine
    FixLists = colFixed.Count
End Function

' Row n of the index = the displayed page of the Heading 1 of book n. With bFix, a wrong number is replaced (the report line says so).
Private Sub CheckBibleIndex(ByVal oDoc As Object, ByVal colOut As Collection, ByVal bFix As Boolean)
    Dim colBooks As Collection
    Dim colRows As Collection
    Set colBooks = ParagraphsInStyle(oDoc, STYLE_BOOK)
    Set colRows = ParagraphsInStyle(oDoc, STYLE_INDEX_ROW)
    If colBooks.Count <> BOOKS_IN_CANON Or colRows.Count <> BOOKS_IN_CANON Then
        colOut.Add "index: " & colBooks.Count & " Heading 1 and " & colRows.Count & " " & STYLE_INDEX_ROW & " paragraphs, expected " & _
            BOOKS_IN_CANON & " each (nothing compared)"
        Exit Sub
    End If
    Dim lBook As Long
    Dim sWanted As String
    Dim sTyped As String
    For lBook = 1 To BOOKS_IN_CANON
        sWanted = PageLabel(colBooks(lBook))
        sTyped = RowNumber(colRows(lBook))
        If sTyped <> sWanted Then
            colOut.Add "index: " & RowTitle(colRows(lBook)) & " typed '" & sTyped & "', the book starts on page " & sWanted & _
                IIf(bFix, " (fixed)", "")
            If bFix Then SetRowNumber colRows(lBook), sWanted
        End If
    Next lBook
End Sub

' Each Contents row = the displayed page of its target in ContentsTargets; a row without an entry, an entry without a target or
' without a row is a mismatch. With bFix, a wrong number is replaced and a missing row is added after the row before it.
Private Sub CheckContents(ByVal oDoc As Object, ByVal colOut As Collection, ByVal bFix As Boolean)
    Dim colRows As Collection
    Set colRows = ParagraphsInStyle(oDoc, STYLE_CONTENTS_ROW)
    If colRows.Count = 0 Then Exit Sub
    Dim dRows As Object
    Set dRows = CreateObject("Scripting.Dictionary")
    Dim vRow As Variant
    For Each vRow In colRows
        If Not dRows.Exists(RowTitle(vRow)) Then dRows.Add RowTitle(vRow), vRow
    Next vRow
    Dim vEntry As Variant
    Dim vParts As Variant
    Dim oTarget As Object
    Dim sWanted As String
    Dim oPrevious As Object
    Dim dKnown As Object
    Set dKnown = CreateObject("Scripting.Dictionary")
    For Each vEntry In ContentsTargets()
        vParts = Split(vEntry, "|")
        dKnown(vParts(0)) = True
        Set oTarget = FindTarget(oDoc, CStr(vParts(1)), CStr(vParts(2)), vParts(3) = "BOX")
        If oTarget Is Nothing Then
            colOut.Add "contents: " & vParts(0) & ": its target (" & vParts(1) & " '" & vParts(2) & "') was not found"
        Else
            sWanted = PageLabel(oTarget)
            If Not dRows.Exists(vParts(0)) Then
                colOut.Add "contents: " & vParts(0) & ": no row (its target is on page " & sWanted & ")" & IIf(bFix, " (row added)", "")
                If bFix And Not oPrevious Is Nothing Then
                    AddContentsRow oPrevious, CStr(vParts(0)), sWanted
                    ' The ranges read before the insert are stale now (Word grows the next row's range over the new row): the next
                    ' pass reads every row again and fixes the rest.
                    Exit Sub
                End If
            Else
                If RowNumber(dRows(vParts(0))) <> sWanted Then
                    colOut.Add "contents: " & vParts(0) & " typed '" & RowNumber(dRows(vParts(0))) & "', the target is on page " & _
                        sWanted & IIf(bFix, " (fixed)", "")
                    If bFix Then SetRowNumber dRows(vParts(0)), sWanted
                End If
                Set oPrevious = dRows(vParts(0))
            End If
        End If
    Next vEntry
    Dim sInDocument As String
    For Each vRow In colRows
        If Not dKnown.Exists(RowTitle(vRow)) Then
            colOut.Add "contents: the row '" & RowTitle(vRow) & "' has no target in ContentsTargets"
        Else
            sInDocument = sInDocument & "|" & RowTitle(vRow)
        End If
    Next vRow
    ' The rows stand in the order of the pages (the order of ContentsTargets): a row added in the wrong place is a mismatch too.
    Dim sInOrder As String
    For Each vEntry In ContentsTargets()
        vParts = Split(vEntry, "|")
        If InStr(sInDocument & "|", "|" & vParts(0) & "|") > 0 Then sInOrder = sInOrder & "|" & vParts(0)
    Next vEntry
    If sInDocument <> sInOrder Then colOut.Add "contents: the rows are not in the order of the pages: " & Mid$(sInDocument, 2)
End Sub

' ------------------------------------------------------------- helpers ----

' Every paragraph in the style, in document order (Find, not a walk over all paragraphs).
Private Function ParagraphsInStyle(ByVal oDoc As Object, ByVal sStyleName As String) As Collection
    Dim colFound As New Collection
    Set ParagraphsInStyle = colFound
    Dim oHit As Object
    Dim oPara As Object
    Dim lLast As Long
    On Error GoTo NO_STYLE
    Set oHit = oDoc.Content
    With oHit.Find
        .ClearFormatting
        .Text = ""
        .Format = True
        .Forward = True
        .Wrap = FIND_STOP
        .Style = oDoc.Styles(sStyleName)
    End With
    On Error GoTo 0
    lLast = -1
    Do While oHit.Find.Execute
        If oHit.Start <= lLast Then Exit Do
        lLast = oHit.Start
        For Each oPara In oHit.Paragraphs
            If oPara.Style.NameLocal = sStyleName Then colFound.Add oPara.Range
        Next oPara
        oHit.Collapse COLLAPSE_END
    Loop
    Exit Function
NO_STYLE:
End Function

' The first paragraph in the style whose text is exactly sWanted; in a text box (bInBox) the text box's anchor stands for the page.
Private Function FindTarget(ByVal oDoc As Object, ByVal sStyleName As String, ByVal sWanted As String, ByVal bInBox As Boolean) As Object
    Dim vPara As Variant
    If Not bInBox Then
        For Each vPara In ParagraphsInStyle(oDoc, sStyleName)
            If PlainParaText(vPara) = sWanted Then
                Set FindTarget = vPara
                Exit Function
            End If
        Next vPara
        Exit Function
    End If
    ' A text box may stand alone or inside a group (the Historical Parallels Chart is Group 17, anchored on its page): the anchor of
    ' the top-level shape stands for the page.
    Dim oShape As Object
    Dim oItem As Object
    For Each oShape In oDoc.Shapes
        If oShape.Type = MSO_GROUP Then
            For Each oItem In oShape.GroupItems
                If BoxHolds(oItem, sStyleName, sWanted) Then
                    Set FindTarget = oShape.Anchor
                    Exit Function
                End If
            Next oItem
        ElseIf BoxHolds(oShape, sStyleName, sWanted) Then
            Set FindTarget = oShape.Anchor
            Exit Function
        End If
    Next oShape
End Function

' True when the shape is a text box holding a paragraph in the style with exactly that text.
Private Function BoxHolds(ByVal oShape As Object, ByVal sStyleName As String, ByVal sWanted As String) As Boolean
    If Not ShapeHasText(oShape) Then Exit Function
    Dim oPara As Object
    For Each oPara In oShape.TextFrame.ContainingRange.Paragraphs
        If oPara.Style.NameLocal = sStyleName And PlainParaText(oPara.Range) = sWanted Then
            BoxHolds = True
            Exit Function
        End If
    Next oPara
End Function

' True when the shape has a text frame with text; a picture or a shape without a frame is False (its own error trap, so an error
' can never fall into the caller's If body).
Private Function ShapeHasText(ByVal oShape As Object) As Boolean
    On Error GoTo NO_FRAME
    ShapeHasText = oShape.TextFrame.HasText
    Exit Function
NO_FRAME:
    ShapeHasText = False
End Function

' The displayed page number of the start of a range, in the number style of its section.
Private Function PageLabel(ByVal oWhere As Object) As String
    Dim oStart As Object
    Set oStart = oWhere.Duplicate
    oStart.Collapse COLLAPSE_START
    Dim lPage As Long
    lPage = oStart.Information(ADJUSTED_PAGE)
    If oStart.Sections(1).Headers(1).PageNumbers.NumberStyle = ROMAN_LOWER Then
        PageLabel = RomanLower(lPage)
    Else
        PageLabel = CStr(lPage)
    End If
End Function

Private Function RomanLower(ByVal lNumber As Long) As String
    Dim vValues As Variant
    Dim vSymbols As Variant
    Dim lAt As Long
    Dim sOut As String
    vValues = Array(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
    vSymbols = Array("m", "cm", "d", "cd", "c", "xc", "l", "xl", "x", "ix", "v", "iv", "i")
    For lAt = 0 To UBound(vValues)
        Do While lNumber >= vValues(lAt)
            sOut = sOut & vSymbols(lAt)
            lNumber = lNumber - vValues(lAt)
        Loop
    Next lAt
    RomanLower = sOut
End Function

Private Function PlainParaText(ByVal oWhere As Object) As String
    PlainParaText = Trim$(Replace(Replace(oWhere.Text, vbCr, ""), Chr(7), ""))
End Function

' The text after the last tab of a row (its page number), trimmed; "" when the row has no tab.
Private Function RowNumber(ByVal oRow As Object) As String
    Dim sRow As String
    sRow = PlainParaText(oRow)
    If InStrRev(sRow, vbTab) = 0 Then Exit Function
    RowNumber = Trim$(Mid$(sRow, InStrRev(sRow, vbTab) + 1))
End Function

' The text before the last tab of a row, without its tabs (the title of a Contents row, "Leviticus (Lev)" of an index row).
Private Function RowTitle(ByVal oRow As Object) As String
    Dim sRow As String
    sRow = PlainParaText(oRow)
    If InStrRev(sRow, vbTab) > 0 Then sRow = Left$(sRow, InStrRev(sRow, vbTab) - 1)
    RowTitle = Trim$(Replace(sRow, vbTab, ""))
End Function

' Replaces everything after the row's last tab, before its paragraph mark (the method of the export's PatchIndexRowPageNumber).
Private Sub SetRowNumber(ByVal oRow As Object, ByVal sLabel As String)
    Dim lTab As Long
    lTab = InStrRev(oRow.Text, vbTab)
    If lTab = 0 Then Exit Sub
    Dim oNumber As Object
    Set oNumber = oRow.Document.Range(oRow.Start + lTab, oRow.End - 1)
    oNumber.Text = sLabel
End Sub

' A new Contents row after oAfter, in its style: a tab, the title, a tab, the page. Returns the new row.
Private Function AddContentsRow(ByVal oAfter As Object, ByVal sTitle As String, ByVal sLabel As String) As Object
    Dim oRowBefore As Object
    Set oRowBefore = oAfter.Paragraphs(1)
    oRowBefore.Range.InsertParagraphAfter
    Dim oNew As Object
    Set oNew = oRowBefore.Next              ' the new, empty paragraph
    oNew.Style = oRowBefore.Style
    oNew.Range.Document.Range(oNew.Range.Start, oNew.Range.End - 1).Text = vbTab & sTitle & vbTab & sLabel
    Set AddContentsRow = oNew.Range
End Function

Private Sub WritePageListReport(ByVal oDoc As Object, ByVal colLog As Collection, ByVal colLeft As Collection)
    Dim sFolder As String
    sFolder = oDoc.Path & Application.PathSeparator & "rpt"
    If Dir(sFolder, vbDirectory) = "" Then MkDir sFolder
    Dim lFile As Integer
    lFile = FreeFile
    Open sFolder & Application.PathSeparator & REPORT_NAME For Output As #lFile
    Print #lFile, "---- RegeneratePageLists (FU-143): " & Format(Now, "yyyy-mm-dd hh:nn:ss") & " ----"
    Print #lFile, "Document: " & oDoc.FullName
    Dim vLine As Variant
    For Each vLine In colLog
        Print #lFile, vLine
    Next vLine
    Print #lFile, "Left after the last pass: " & colLeft.Count
    For Each vLine In colLeft
        Print #lFile, "  " & vLine
    Next vLine
    Print #lFile, "mismatches " & colLeft.Count
    Close #lFile
End Sub
