Attribute VB_Name = "basDivineNameStyle"
Option Explicit
Option Compare Text

' Classification: docm clean-up (create-then-check pair). Not used by runtime ribbon navigation.
'
' basDivineNameStyle - the character style for "LORD" where the RWB renders the divine name YHWH as "Lord" (task K-12, step 1; plan
' rvw\Plan_kindle_first_2026-12-05.md section 18; owner decisions K12-a to g, 2026-12-05).
' The docm text stays "Lord"; this style prints it as L + small capitals ORD, the convention of the KJV tradition (LORD = YHWH, Lord =
' the title). The export maps the style: "LORD" in rwb.txt and the other plain formats, \nd ...\nd* in USFM and USX, <divineName> in
' OSIS, small capitals in the EPUB (K-12 step 5). Scope: 645 places (aeRWB census/divine-name-lord-edits.tsv), styled in step 2.
'
' The style sets ONLY small capitals and is based on Default Paragraph Font, like RWBFrontItalic: it keeps the font, size, colour and
' language of the paragraph it is used in, so the font and language tests (95 to 97) see nothing new. A run carries one character style
' only, so step 2 must refuse a "Lord" that already carries another character style.
'
' Created by code, never through the Modify Style dialog (it can hang Word on this docm, EDSG/10-list-paragraph-bug.md).
' After creating it, run basTEST_aeBibleConfig.WordEditingConfig once: the style is in GetApprovedStyles, and that routine gives it its
' gallery Priority and UnhideWhenUsed = False (Tests 77 and 78 check both).
'
' Entry points (Immediate window, one statement each; the document name is optional, default ActiveDocument):
'   DescribeDivineNameStyle              read-only: prints the style (present or missing, type, base, small caps, in use)
'   ? CountDivineNameStyleOutsideSpec    read-only: the number of differences from the specification (a missing style counts 1;
'                                        expected 0 once created; -1 = the check failed)
'   ? CreateDivineNameStyle              creates DivineName and DivineNameEmphasis when missing and (re)sets their specification;
'                                        returns the number created (0 to 2), -1 = failed (DivineNameStyleLastError). Never touches text: it
'                                        compares the text length before and after. Run it on a COPY first.
'
' K-12 step 2 (2026-12-06): the style on the LORD places of the edit list (aeRWB census/divine-name-lord-edits.tsv, UTF-8, written by
' aeRWB tools/web-diff/divine-name-lord.mjs; one line per place: "Genesis 27:20", the n-th "Lord" of the verse, 40 characters of context
' before it and up to 40 from it). The list is read as it is (no second copy). A place is found by its verse (the Heading 1 of the book,
' then the paragraph that starts with the chapter digits in "Chapter Verse marker", the verse digits in "Verse marker" and U+202F) and
' by counting the whole words "Lord" in the verse text as the Node tool does (soft hyphens and footnote marks left out). Its context must
' equal the list's exactly, and the four characters must read "Lord".
'   ? ListDivineNamePlaces               read-only: resolves every place and writes rpt\DivineNamePlaces.txt beside the document
'                                        (to do / done / PROBLEM); returns the number of problems (expected 0), -1 = failed
'   ? ApplyDivineNameStyle               styles every place still to do; refuses (-1, nothing changed) when any place has a problem, for
'                                        example a "Lord" that already carries another character style; checks the text length and that
'                                        every place is done afterwards; returns the number styled now (0 on a second run)
'   ? CountDivineNameRuns                read-only: the runs in DivineName plus DivineNameEmphasis in the main text (expected: the
'                                        number of places)
' Q&A 2026-12-06 (owner, option 1): 16 places stand inside the Study Bible emphasis EmphasisBlack (a run has ONE character style).
' Such a place gets DivineNameEmphasis (based on EmphasisBlack, so bold, + small caps): the docm keeps its emphasis and shows LORD. The
' scripture-only export converts DivineNameEmphasis to DivineName in Pass 4c (it does not remove it as it removes EmphasisBlack, or
' those LORDs would be lost) and purges the style. A place in any other character style is refused.
'   ? CountDivineNamePlaceMismatches     Test 108, read-only: places not found or not styled, plus styled runs that are not a listed
'                                        place or do not read "Lord" (expected 0); -1 = the check failed
' All take the list path as a second, optional argument; the default is the PINNED copy beside the document,
' census\divine-name-lord-places.tsv (a tracked copy of the aeRWB list, which aeRWB keeps git-ignored; Test 105 keeps its approved
' text beside the docm the same way). When aeRWB's list changes, copy it on purpose; Test 108 shows the difference. Run
' ApplyDivineNameStyle on a COPY first (with a census folder holding the list beside the copy).

Public Const STYLE_DIVINE_NAME As String = "DivineName"
' Q&A 2026-12-06 (owner, option 1): a LORD place inside the Study Bible emphasis EmphasisBlack gets this style instead: EmphasisBlack
' (bold) + small caps. The scripture-only export converts it to DivineName (Pass 4c), so the Node export only sees DivineName.
Public Const STYLE_DIVINE_NAME_EMPHASIS As String = "DivineNameEmphasis"
' Which version of this module is loaded (changes with every edit; printed by DescribeDivineNameStyle).
Public Const DIVINE_NAME_STYLE_VERSION As String = "2026-12-06 i (Test 108 counts verse runs only; the appendix divine names are Test 105s)"

Private Const BASE_CHARACTER_STYLE As String = "Default Paragraph Font"
Private Const EMPHASIS_STYLE As String = "EmphasisBlack"

' K-12 step 2
Private Const LIST_FOLDER As String = "census"                         ' beside the document
Private Const LIST_FILE As String = "divine-name-lord-places.tsv"      ' pinned copy of aeRWB census/divine-name-lord-edits.tsv
Private Const REPORT_FILE As String = "DivineNamePlaces.txt"
Private Const REPORT_FOLDER As String = "rpt"
Private Const LIST_HEADER_START As String = "ref" & vbTab
Private Const VERSE_STYLE As String = "VerseText"
Private Const BOOK_STYLE As String = "Heading 1"
Private Const CHAPTER_MARKER_STYLE As String = "Chapter Verse marker"
Private Const VERSE_MARKER_STYLE As String = "Verse marker"
Private Const LORD_WORD As String = "Lord"
Private Const BOOK_PSALM_IN_LIST As String = "PSALM"      ' the list names a verse "Psalm 80:4"; the book's Heading 1 is PSALMS
Private Const BOOK_PSALMS_HEADING As String = "PSALMS"
Private Const CONTEXT_BEFORE As Long = 40                  ' = CONTEXT_CHARACTERS of divine-name-lord.mjs
Private Const CODE_NNBSP As Long = &H202F                  ' the space after a verse number
Private Const CODE_WORD_SOFT_HYPHEN As Long = 31           ' how Word's Range.Text shows a soft hyphen
Private Const CODE_SOFT_HYPHEN As Long = &HAD
Private Const CODE_FOOTNOTE_MARK As Long = 2               ' how Range.Text shows a footnote reference
Private Const FIND_SAFETY_LIMIT As Long = 100000
Private Const ADO_TYPE_TEXT As Long = 2
Private Const STATE_TO_DO As Long = 0              ' plain "Lord": gets DivineName
Private Const STATE_DONE As Long = 1
Private Const STATE_PROBLEM As Long = 2
Private Const STATE_TO_DO_EMPHASIS As Long = 3     ' "Lord" in EmphasisBlack: gets DivineNameEmphasis

Private m_LastError As String

' The places of the edit list (1-based) and what resolving them found.
Private m_PlaceCount As Long
Private m_Ref() As String
Private m_Book() As String
Private m_Chapter() As String
Private m_Verse() As String
Private m_Nth() As Long
Private m_Context() As String
Private m_Start() As Long
Private m_End() As Long
Private m_State() As Long
Private m_Reason() As String
' The books: Heading 1 text (upper case) and start, in document order.
Private m_BookCount As Long
Private m_BookName() As String
Private m_BookStart() As Long

' The text of the last error ("" = none), as a function so that the Word COM harness can read it (Run cannot call a property).
Public Function DivineNameStyleLastError(Optional ByVal sIgnored As String = "") As String
    DivineNameStyleLastError = m_LastError
End Function

Private Function ResolveDoc(ByVal sDocName As String) As Word.Document
    If Len(sDocName) = 0 Then
        Set ResolveDoc = ActiveDocument
    Else
        Set ResolveDoc = Documents(sDocName)
    End If
End Function

Private Function FindStyle(ByVal oDoc As Word.Document, ByVal sName As String) As Word.Style
    On Error Resume Next
    Set FindStyle = oDoc.Styles(sName)
    On Error GoTo 0
End Function

' The name of a style's base style, or "" when it has none.
Private Function StyleBaseName(ByVal oStyle As Word.Style) As String
    On Error Resume Next
    StyleBaseName = CStr(oStyle.BaseStyle)
    On Error GoTo 0
End Function

' One line per difference of ONE style from its specification ("" = matches). A missing style is one difference. Both styles: a
' character style with small caps and not all caps, not italic; bExpectBold is what the base gives (DivineName none, DivineNameEmphasis
' the bold of EmphasisBlack).
Private Function StyleDifferences(ByVal oDoc As Word.Document, ByVal sName As String, ByVal sBase As String, ByVal bExpectBold As Boolean) As String
    Dim oStyle As Word.Style
    Dim s As String

    Set oStyle = FindStyle(oDoc, sName)
    If oStyle Is Nothing Then
        StyleDifferences = sName & " is missing"
        Exit Function
    End If
    If oStyle.Type <> wdStyleTypeCharacter Then s = s & sName & ": type " & oStyle.Type & ", expected character (" & wdStyleTypeCharacter & ")" & vbLf
    If StyleBaseName(oStyle) <> sBase Then s = s & sName & ": based on [" & StyleBaseName(oStyle) & "], expected [" & sBase & "]" & vbLf
    If oStyle.Font.SmallCaps <> True Then s = s & sName & ": small caps " & oStyle.Font.SmallCaps & ", expected True" & vbLf
    If oStyle.Font.AllCaps <> False Then s = s & sName & ": all caps " & oStyle.Font.AllCaps & ", expected False" & vbLf
    If oStyle.Font.Bold <> bExpectBold Then s = s & sName & ": bold " & oStyle.Font.Bold & ", expected " & bExpectBold & vbLf
    If oStyle.Font.Italic <> False Then s = s & sName & ": italic " & oStyle.Font.Italic & ", expected False" & vbLf
    If Len(s) > 0 Then s = Left$(s, Len(s) - 1)
    StyleDifferences = s
End Function

' The differences of both styles, one per line ("" = both match).
Private Function SpecDifferences(ByVal oDoc As Word.Document) As String
    Dim s1 As String
    Dim s2 As String
    s1 = StyleDifferences(oDoc, STYLE_DIVINE_NAME, BASE_CHARACTER_STYLE, False)
    s2 = StyleDifferences(oDoc, STYLE_DIVINE_NAME_EMPHASIS, EMPHASIS_STYLE, True)
    If Len(s1) > 0 And Len(s2) > 0 Then
        SpecDifferences = s1 & vbLf & s2
    Else
        SpecDifferences = s1 & s2
    End If
End Function

Private Function CountLines(ByVal s As String) As Long
    If Len(s) = 0 Then
        CountLines = 0
    Else
        CountLines = UBound(Split(s, vbLf)) + 1
    End If
End Function

Public Function CountDivineNameStyleOutsideSpec(Optional ByVal sDocName As String = "") As Long
    On Error GoTo PROC_ERR
    m_LastError = ""
    CountDivineNameStyleOutsideSpec = CountLines(SpecDifferences(ResolveDoc(sDocName)))
    Exit Function
PROC_ERR:
    m_LastError = "CountDivineNameStyleOutsideSpec: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    CountDivineNameStyleOutsideSpec = -1
End Function

Private Sub DescribeOneStyle(ByVal oDoc As Word.Document, ByVal sName As String)
    Dim oStyle As Word.Style
    Set oStyle = FindStyle(oDoc, sName)
    If oStyle Is Nothing Then
        Debug.Print sName & " | MISSING"
        Exit Sub
    End If
    Debug.Print sName & " | type " & oStyle.Type & " | base [" & StyleBaseName(oStyle) & "] | small caps " & oStyle.Font.SmallCaps & _
                " | all caps " & oStyle.Font.AllCaps & " | bold " & oStyle.Font.Bold & " | in use " & oStyle.InUse & _
                " | priority " & oStyle.Priority & " | unhide when used " & oStyle.UnhideWhenUsed
End Sub

Public Sub DescribeDivineNameStyle(Optional ByVal sDocName As String = "")
    Dim oDoc As Word.Document
    Dim sDiff As String

    On Error GoTo PROC_ERR
    Set oDoc = ResolveDoc(sDocName)
    Debug.Print "basDivineNameStyle " & DIVINE_NAME_STYLE_VERSION & " | document " & oDoc.Name
    DescribeOneStyle oDoc, STYLE_DIVINE_NAME
    DescribeOneStyle oDoc, STYLE_DIVINE_NAME_EMPHASIS
    sDiff = SpecDifferences(oDoc)
    If Len(sDiff) = 0 Then
        Debug.Print STYLE_DIVINE_NAME & ", " & STYLE_DIVINE_NAME_EMPHASIS & " | both match the specification"
    Else
        Debug.Print "differs: " & Replace(sDiff, vbLf, "; ")
    End If
    Exit Sub
PROC_ERR:
    Debug.Print "DescribeDivineNameStyle: " & Err.Number & " " & Err.Description
End Sub

' Creates one character style when it is missing and sets its base (only when it differs) and small caps. Word resolves the base
' style in the ACTIVE document, even when it is given as a Style object (error 5170 under the COM harness, 2026-12-06), so the caller
' activates oDoc first (CreateDivineNameStyle). Only small caps is
' SET: bold, italic and all caps are only checked (SpecDifferences); setting them would write an explicit value into the style (False
' would take the bold or italic away from a Lord inside such text). Returns 1 when created, 0 when present, -1 when the name is taken
' by a style of another type.
Private Function EnsureCharStyle(ByVal oDoc As Word.Document, ByVal sName As String, ByVal sBase As String) As Long
    Dim oStyle As Word.Style

    Set oStyle = FindStyle(oDoc, sName)
    If oStyle Is Nothing Then
        Set oStyle = oDoc.Styles.Add(name:=sName, Type:=wdStyleTypeCharacter)
        EnsureCharStyle = 1
    ElseIf oStyle.Type <> wdStyleTypeCharacter Then
        m_LastError = "CreateDivineNameStyle: a style named " & sName & " exists but is not a character style (type " & oStyle.Type & "); nothing changed."
        EnsureCharStyle = -1
        Exit Function
    End If
    If StyleBaseName(oStyle) <> sBase Then oStyle.BaseStyle = oDoc.Styles(sBase)
    oStyle.Font.SmallCaps = True
End Function

' Creates DivineName and DivineNameEmphasis (Q&A 2026-12-06: a LORD place inside EmphasisBlack). Returns the number created (0 to 2).
Public Function CreateDivineNameStyle(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim oPrevious As Word.Document
    Dim nCreated As Long
    Dim nOne As Long
    Dim nLenBefore As Long
    Dim sDiff As String

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    nLenBefore = Len(oDoc.Content.Text)
    If FindStyle(oDoc, EMPHASIS_STYLE) Is Nothing Then
        m_LastError = "CreateDivineNameStyle: the base style " & EMPHASIS_STYLE & " is missing; nothing changed."
        Debug.Print m_LastError
        CreateDivineNameStyle = -1
        Exit Function
    End If

    Set oPrevious = ActiveDocument
    If Not oDoc Is oPrevious Then oDoc.Activate      ' the base style is resolved in the ACTIVE document
    nOne = EnsureCharStyle(oDoc, STYLE_DIVINE_NAME, BASE_CHARACTER_STYLE)
    If nOne >= 0 Then
        nCreated = nOne
        nOne = EnsureCharStyle(oDoc, STYLE_DIVINE_NAME_EMPHASIS, EMPHASIS_STYLE)
        If nOne >= 0 Then nCreated = nCreated + nOne
    End If
    If Not oDoc Is oPrevious Then oPrevious.Activate
    If nOne < 0 Then Debug.Print m_LastError: CreateDivineNameStyle = -1: Exit Function

    If Len(oDoc.Content.Text) <> nLenBefore Then
        m_LastError = "CreateDivineNameStyle: the document text length changed (" & nLenBefore & " -> " & Len(oDoc.Content.Text) & ")."
        Debug.Print m_LastError
        CreateDivineNameStyle = -1
        Exit Function
    End If
    sDiff = SpecDifferences(oDoc)
    If Len(sDiff) > 0 Then
        m_LastError = "CreateDivineNameStyle: a style differs from the specification after setting it: " & Replace(sDiff, vbLf, "; ")
        Debug.Print m_LastError
        CreateDivineNameStyle = -1
        Exit Function
    End If
    Debug.Print "CreateDivineNameStyle: " & nCreated & " style(s) created, the rest only re-set. Text length unchanged (" & nLenBefore & _
                "). Next: WordEditingConfig (gallery priority, Tests 77 and 78)."
    CreateDivineNameStyle = nCreated
    Exit Function
PROC_ERR:
    m_LastError = "CreateDivineNameStyle: " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not oPrevious Is Nothing Then If Not oDoc Is oPrevious Then oPrevious.Activate
    On Error GoTo 0
    Debug.Print m_LastError
    CreateDivineNameStyle = -1
End Function

' ==========================================================================
' K-12 step 2: the style on the LORD places of the edit list
' ==========================================================================

' Reads the edit list (UTF-8) into the m_ arrays. Returns the number of places, -1 on failure (m_LastError).
Private Function LoadEditList(ByVal sPath As String) As Long
    Dim oStream As Object
    Dim sAll As String
    Dim vLines As Variant
    Dim vFields As Variant
    Dim sLine As String
    Dim sRef As String
    Dim pSpace As Long
    Dim pColon As Long
    Dim i As Long
    Dim n As Long

    Set oStream = CreateObject("ADODB.Stream")
    oStream.Type = ADO_TYPE_TEXT
    oStream.Charset = "utf-8"
    oStream.Open
    oStream.LoadFromFile sPath
    sAll = oStream.ReadText
    oStream.Close

    vLines = Split(Replace(sAll, vbCr, ""), vbLf)
    m_PlaceCount = 0
    ReDim m_Ref(1 To UBound(vLines) + 1)
    ReDim m_Book(1 To UBound(vLines) + 1)
    ReDim m_Chapter(1 To UBound(vLines) + 1)
    ReDim m_Verse(1 To UBound(vLines) + 1)
    ReDim m_Nth(1 To UBound(vLines) + 1)
    ReDim m_Context(1 To UBound(vLines) + 1)
    For i = LBound(vLines) To UBound(vLines)
        sLine = vLines(i)
        If Len(sLine) = 0 Then GoTo NEXT_LINE
        If StrComp(Left$(sLine, Len(LIST_HEADER_START)), LIST_HEADER_START, vbBinaryCompare) = 0 Then GoTo NEXT_LINE
        vFields = Split(sLine, vbTab)
        If UBound(vFields) <> 2 Then
            m_LastError = "LoadEditList: line " & (i + 1) & " does not have 3 TAB-separated fields."
            LoadEditList = -1
            Exit Function
        End If
        sRef = vFields(0)
        pSpace = InStrRev(sRef, " ")
        pColon = InStr(pSpace + 1, sRef, ":")
        If pSpace = 0 Or pColon = 0 Or Not IsNumeric(vFields(1)) Then
            m_LastError = "LoadEditList: line " & (i + 1) & " has no reference 'Book c:v' or no number: " & sRef
            LoadEditList = -1
            Exit Function
        End If
        n = n + 1
        m_Ref(n) = sRef
        m_Book(n) = UCase$(Left$(sRef, pSpace - 1))
        If m_Book(n) = BOOK_PSALM_IN_LIST Then m_Book(n) = BOOK_PSALMS_HEADING
        m_Chapter(n) = Mid$(sRef, pSpace + 1, pColon - pSpace - 1)
        m_Verse(n) = Mid$(sRef, pColon + 1)
        m_Nth(n) = CLng(vFields(1))
        m_Context(n) = vFields(2)
NEXT_LINE:
    Next i
    m_PlaceCount = n
    ReDim m_Start(1 To IIf(n > 0, n, 1))
    ReDim m_End(1 To IIf(n > 0, n, 1))
    ReDim m_State(1 To IIf(n > 0, n, 1))
    ReDim m_Reason(1 To IIf(n > 0, n, 1))
    LoadEditList = n
End Function

' The Heading 1 paragraphs (the 66 books) with their start positions, in document order.
Private Sub LoadBooks(ByVal oDoc As Word.Document)
    Dim r As Word.Range
    Dim lastStart As Long
    Dim guard As Long

    m_BookCount = 0
    ReDim m_BookName(1 To 1)
    ReDim m_BookStart(1 To 1)
    Set r = oDoc.Content
    lastStart = -1
    With r.Find
        .ClearFormatting
        .Text = ""
        .Format = True
        .Style = oDoc.Styles(BOOK_STYLE)
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            guard = guard + 1
            If guard > FIND_SAFETY_LIMIT Or r.Start <= lastStart Then Exit Do
            lastStart = r.Start
            m_BookCount = m_BookCount + 1
            ReDim Preserve m_BookName(1 To m_BookCount)
            ReDim Preserve m_BookStart(1 To m_BookCount)
            m_BookName(m_BookCount) = UCase$(Trim$(Replace(r.Paragraphs(1).Range.Text, vbCr, "")))
            m_BookStart(m_BookCount) = r.Paragraphs(1).Range.Start
            r.Collapse wdCollapseEnd
        Loop
    End With
End Sub

Private Function CharStyleName(ByVal r As Word.Range) As String
    On Error Resume Next
    CharStyleName = r.CharacterStyle.NameLocal      ' error or Nothing when the range mixes character styles
    On Error GoTo 0
End Function

' True when the nCh characters at nStart are in the chapter marker style and the nVs after them in the verse marker style.
Private Function MarkersMatch(ByVal oDoc As Word.Document, ByVal nStart As Long, ByVal nCh As Long, ByVal nVs As Long) As Boolean
    Dim j As Long
    For j = 0 To nCh - 1
        If CharStyleName(oDoc.Range(nStart + j, nStart + j + 1)) <> CHAPTER_MARKER_STYLE Then Exit Function
    Next j
    For j = nCh To nCh + nVs - 1
        If CharStyleName(oDoc.Range(nStart + j, nStart + j + 1)) <> VERSE_MARKER_STYLE Then Exit Function
    Next j
    MarkersMatch = True
End Function

Private Function IsWordChar(ByVal s As String) As Boolean
    Dim c As Long
    If Len(s) = 0 Then Exit Function
    c = AscW(s)
    IsWordChar = (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or c = 95   ' JavaScript \w
End Function

' Finds place i: sets m_Start, m_End and m_State (to do, done or problem with m_Reason).
Private Sub ResolvePlace(ByVal oDoc As Word.Document, ByVal i As Long)
    Dim b As Long
    Dim nBook As Long
    Dim nTo As Long
    Dim r As Word.Range
    Dim oPara As Word.Range
    Dim bFound As Boolean
    Dim guard As Long
    Dim nTextStart As Long
    Dim s As String
    Dim sClean As String
    Dim map() As Long
    Dim k As Long
    Dim n As Long
    Dim c As Long
    Dim pos As Long
    Dim nSeen As Long
    Dim nLeft As Long
    Dim rLord As Word.Range
    Dim sStyle As String
    Dim sPrev As String

    m_State(i) = STATE_PROBLEM
    For b = 1 To m_BookCount
        If m_BookName(b) = m_Book(i) Then nBook = b: Exit For
    Next b
    If nBook = 0 Then m_Reason(i) = "no Heading 1 for the book": Exit Sub
    If nBook < m_BookCount Then nTo = m_BookStart(nBook + 1) Else nTo = oDoc.Content.End

    Set r = oDoc.Range(m_BookStart(nBook), nTo)
    With r.Find
        .ClearFormatting
        .Text = m_Chapter(i) & m_Verse(i) & ChrW$(CODE_NNBSP)
        .Format = False
        .MatchCase = True
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            guard = guard + 1
            If guard > FIND_SAFETY_LIMIT Or r.End > nTo Then Exit Do
            Set oPara = r.Paragraphs(1).Range
            If r.Start = oPara.Start Then
                If r.Paragraphs(1).Style = VERSE_STYLE Then
                    If MarkersMatch(oDoc, r.Start, Len(m_Chapter(i)), Len(m_Verse(i))) Then bFound = True: Exit Do
                End If
            End If
            r.Collapse wdCollapseEnd
        Loop
    End With
    If Not bFound Then m_Reason(i) = "verse paragraph not found": Exit Sub

    ' The verse text after the marker, without the paragraph mark; soft hyphens and footnote marks left out (map: clean -> document).
    nTextStart = r.End
    s = oDoc.Range(nTextStart, oPara.End - 1).Text
    ReDim map(1 To Len(s) + 1)
    For k = 1 To Len(s)
        c = AscW(Mid$(s, k, 1))
        If c <> CODE_WORD_SOFT_HYPHEN And c <> CODE_SOFT_HYPHEN And c <> CODE_FOOTNOTE_MARK Then
            n = n + 1
            sClean = sClean & Mid$(s, k, 1)
            map(n) = nTextStart + k - 1
        End If
    Next k

    pos = 0
    Do
        pos = InStr(pos + 1, sClean, LORD_WORD, vbBinaryCompare)
        If pos = 0 Then Exit Do
        sPrev = ""
        If pos > 1 Then sPrev = Mid$(sClean, pos - 1, 1)
        If Not IsWordChar(sPrev) And Not IsWordChar(Mid$(sClean, pos + Len(LORD_WORD), 1)) Then
            nSeen = nSeen + 1
            If nSeen = m_Nth(i) Then Exit Do
        End If
    Loop
    If pos = 0 Then m_Reason(i) = "the verse has only " & nSeen & " Lord word(s)": Exit Sub

    nLeft = pos - 1
    If nLeft > CONTEXT_BEFORE Then nLeft = CONTEXT_BEFORE
    If StrComp(Mid$(sClean, pos - nLeft, Len(m_Context(i))), m_Context(i), vbBinaryCompare) <> 0 Then
        m_Reason(i) = "the context differs from the list"
        Exit Sub
    End If

    Set rLord = oDoc.Range(map(pos), map(pos + Len(LORD_WORD) - 1) + 1)
    If StrComp(Replace(Replace(rLord.Text, ChrW$(CODE_WORD_SOFT_HYPHEN), ""), ChrW$(CODE_SOFT_HYPHEN), ""), LORD_WORD, vbBinaryCompare) <> 0 Then
        m_Reason(i) = "the range does not read Lord"
        Exit Sub
    End If
    m_Start(i) = rLord.Start
    m_End(i) = rLord.End
    sStyle = CharStyleName(rLord)
    If sStyle = STYLE_DIVINE_NAME Or sStyle = STYLE_DIVINE_NAME_EMPHASIS Then
        m_State(i) = STATE_DONE
    ElseIf sStyle = BASE_CHARACTER_STYLE Then
        m_State(i) = STATE_TO_DO
    ElseIf sStyle = EMPHASIS_STYLE Then
        m_State(i) = STATE_TO_DO_EMPHASIS
    ElseIf Len(sStyle) = 0 Then
        m_Reason(i) = "the word mixes character styles"
    Else
        m_Reason(i) = "the word already carries the character style " & sStyle
    End If
End Sub

' The pinned place list beside the document: <folder of the document>\census\divine-name-lord-places.tsv.
Private Function DefaultListPath(ByVal oDoc As Word.Document) As String
    DefaultListPath = oDoc.Path & Application.PathSeparator & LIST_FOLDER & Application.PathSeparator & LIST_FILE
End Function

' Loads the list and the books and resolves every place. Returns the number of problems, -1 on failure.
Private Function ResolveAll(ByVal oDoc As Word.Document, ByRef sListPath As String, ByRef nPending As Long, ByRef nDone As Long) As Long
    Dim i As Long
    Dim nProblems As Long

    If Len(sListPath) = 0 Then sListPath = DefaultListPath(oDoc)
    If Len(Dir$(sListPath)) = 0 Then m_LastError = "the place list is missing: " & sListPath: ResolveAll = -1: Exit Function
    If LoadEditList(sListPath) < 0 Then ResolveAll = -1: Exit Function
    LoadBooks oDoc
    nPending = 0
    nDone = 0
    For i = 1 To m_PlaceCount
        ResolvePlace oDoc, i
        Select Case m_State(i)
            Case STATE_TO_DO, STATE_TO_DO_EMPHASIS: nPending = nPending + 1
            Case STATE_DONE: nDone = nDone + 1
            Case Else: nProblems = nProblems + 1
        End Select
    Next i
    ResolveAll = nProblems
End Function

Private Function PlacesReportPath(ByVal oDoc As Word.Document) As String
    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    If oFSO.FolderExists(oDoc.Path & Application.PathSeparator & REPORT_FOLDER) Then
        PlacesReportPath = oDoc.Path & Application.PathSeparator & REPORT_FOLDER & Application.PathSeparator & REPORT_FILE
    Else
        PlacesReportPath = oDoc.Path & Application.PathSeparator & REPORT_FILE
    End If
End Function

Private Sub WritePlacesReport(ByVal oDoc As Word.Document, ByVal sListPath As String, ByVal sTitle As String, _
                              ByVal nPending As Long, ByVal nDone As Long, ByVal nProblems As Long)
    Dim oFSO As Object
    Dim oOut As Object
    Dim i As Long
    Dim sState As String

    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set oOut = oFSO.CreateTextFile(PlacesReportPath(oDoc), True, False)
    oOut.WriteLine sTitle & " | " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & oDoc.FullName
    oOut.WriteLine "list " & sListPath & " | places " & m_PlaceCount & " | books " & m_BookCount & _
                   " | to do " & nPending & " | done " & nDone & " | problems " & nProblems
    For i = 1 To m_PlaceCount
        Select Case m_State(i)
            Case STATE_TO_DO: sState = "to do (" & STYLE_DIVINE_NAME & ")"
            Case STATE_TO_DO_EMPHASIS: sState = "to do (" & STYLE_DIVINE_NAME_EMPHASIS & ", the word is in " & EMPHASIS_STYLE & ")"
            Case STATE_DONE: sState = "done"
            Case Else: sState = "PROBLEM: " & m_Reason(i)
        End Select
        oOut.WriteLine m_Ref(i) & " | Lord " & m_Nth(i) & " | " & sState & IIf(m_State(i) = STATE_PROBLEM, "", " | pos " & m_Start(i))
    Next i
    oOut.Close
End Sub

Public Function ListDivineNamePlaces(Optional ByVal sDocName As String = "", Optional ByVal sListPath As String = "") As Long
    Dim oDoc As Word.Document
    Dim nPending As Long
    Dim nDone As Long
    Dim nProblems As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    nProblems = ResolveAll(oDoc, sListPath, nPending, nDone)
    If nProblems < 0 Then GoTo PROC_FAIL
    WritePlacesReport oDoc, sListPath, "ListDivineNamePlaces", nPending, nDone, nProblems
    Debug.Print "ListDivineNamePlaces: places " & m_PlaceCount & ", to do " & nPending & ", done " & nDone & ", problems " & nProblems & _
                " -> " & PlacesReportPath(oDoc)
    ListDivineNamePlaces = nProblems
    Exit Function
PROC_ERR:
    m_LastError = "ListDivineNamePlaces: " & Err.Number & " " & Err.Description
PROC_FAIL:
    Debug.Print m_LastError
    ListDivineNamePlaces = -1
End Function

' Applies a character style to [nStart, nEnd) and puts back the direct "do not check spelling" (NoProofing) of each character: applying a
' character style clears it (rehearsal 2026-12-06: the 645 words lost w:noProof, found by py/verify_divine_name_styling.py).
Private Sub StyleKeepingNoProofing(ByVal oDoc As Word.Document, ByVal nStart As Long, ByVal nEnd As Long, ByVal oStyle As Word.Style)
    Dim bNoProof() As Boolean
    Dim k As Long

    ReDim bNoProof(nStart To nEnd - 1)
    For k = nStart To nEnd - 1
        bNoProof(k) = (oDoc.Range(k, k + 1).NoProofing = True)
    Next k
    oDoc.Range(nStart, nEnd).Style = oStyle
    For k = nStart To nEnd - 1
        If bNoProof(k) Then oDoc.Range(k, k + 1).NoProofing = True
    Next k
End Sub

Public Function ApplyDivineNameStyle(Optional ByVal sDocName As String = "", Optional ByVal sListPath As String = "") As Long
    Dim oDoc As Word.Document
    Dim oStyle As Word.Style
    Dim oEmphStyle As Word.Style
    Dim nPending As Long
    Dim nDone As Long
    Dim nProblems As Long
    Dim nLenBefore As Long
    Dim nStyled As Long
    Dim nWrong As Long
    Dim i As Long
    Dim sWant() As String

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    Set oStyle = FindStyle(oDoc, STYLE_DIVINE_NAME)
    Set oEmphStyle = FindStyle(oDoc, STYLE_DIVINE_NAME_EMPHASIS)
    If oStyle Is Nothing Or oEmphStyle Is Nothing Then m_LastError = "ApplyDivineNameStyle: the style " & STYLE_DIVINE_NAME & " or " & STYLE_DIVINE_NAME_EMPHASIS & " is missing (CreateDivineNameStyle first).": GoTo PROC_FAIL
    If oDoc.TrackRevisions Then m_LastError = "ApplyDivineNameStyle: Track Changes is on; nothing changed.": GoTo PROC_FAIL

    nProblems = ResolveAll(oDoc, sListPath, nPending, nDone)
    If nProblems < 0 Then GoTo PROC_FAIL
    If nProblems > 0 Then
        WritePlacesReport oDoc, sListPath, "ApplyDivineNameStyle REFUSED (nothing changed)", nPending, nDone, nProblems
        m_LastError = "ApplyDivineNameStyle: " & nProblems & " place(s) with a problem; nothing changed. See " & PlacesReportPath(oDoc)
        GoTo PROC_FAIL
    End If

    nLenBefore = Len(oDoc.Content.Text)
    ReDim sWant(1 To IIf(m_PlaceCount > 0, m_PlaceCount, 1))
    For i = 1 To m_PlaceCount
        If m_State(i) = STATE_TO_DO Then
            StyleKeepingNoProofing oDoc, m_Start(i), m_End(i), oStyle
            sWant(i) = STYLE_DIVINE_NAME
            nStyled = nStyled + 1
        ElseIf m_State(i) = STATE_TO_DO_EMPHASIS Then
            StyleKeepingNoProofing oDoc, m_Start(i), m_End(i), oEmphStyle
            sWant(i) = STYLE_DIVINE_NAME_EMPHASIS
            nStyled = nStyled + 1
        End If
    Next i
    If Len(oDoc.Content.Text) <> nLenBefore Then
        m_LastError = "ApplyDivineNameStyle: the document text length changed (" & nLenBefore & " -> " & Len(oDoc.Content.Text) & "). Do not save."
        GoTo PROC_FAIL
    End If

    ' Read every place again: all must now be done.
    nProblems = ResolveAll(oDoc, sListPath, nPending, nDone)
    WritePlacesReport oDoc, sListPath, "ApplyDivineNameStyle (after: " & nStyled & " styled now)", nPending, nDone, nProblems
    For i = 1 To m_PlaceCount
        If Len(sWant(i)) > 0 Then
            If CharStyleName(oDoc.Range(m_Start(i), m_End(i))) <> sWant(i) Then nWrong = nWrong + 1
        End If
    Next i
    If nProblems <> 0 Or nPending <> 0 Or nDone <> m_PlaceCount Or nWrong <> 0 Then
        m_LastError = "ApplyDivineNameStyle: after styling, done " & nDone & " of " & m_PlaceCount & ", to do " & nPending & ", problems " & nProblems & ", wrong style " & nWrong & ". Do not save."
        GoTo PROC_FAIL
    End If
    Debug.Print "ApplyDivineNameStyle: " & nStyled & " styled now, " & nDone & " of " & m_PlaceCount & " done, text length unchanged (" & nLenBefore & ")."
    ApplyDivineNameStyle = nStyled
    Exit Function
PROC_ERR:
    m_LastError = "ApplyDivineNameStyle: " & Err.Number & " " & Err.Description & ". Do not save."
PROC_FAIL:
    Debug.Print m_LastError
    ApplyDivineNameStyle = -1
End Function

' The runs in one character style in the main text; nNotLord counts those whose text (soft hyphens left out) is not "Lord". bVersesOnly:
' only runs in VerseText paragraphs (Test 108; the divine name in the Names of God appendix is Test 105's, 2026-12-06).
Private Function CountStyleRuns(ByVal oDoc As Word.Document, ByVal sName As String, Optional ByRef nNotLord As Long, _
                                Optional ByVal bVersesOnly As Boolean = False) As Long
    Dim oStyle As Word.Style
    Dim r As Word.Range
    Dim lastStart As Long
    Dim n As Long

    Set oStyle = FindStyle(oDoc, sName)
    If oStyle Is Nothing Then Exit Function
    Set r = oDoc.Content
    lastStart = -1
    With r.Find
        .ClearFormatting
        .Text = ""
        .Format = True
        .Style = oStyle
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            If n > FIND_SAFETY_LIMIT Or r.Start <= lastStart Then Exit Do
            lastStart = r.Start
            If Not bVersesOnly Or r.Paragraphs(1).Style = VERSE_STYLE Then
                n = n + 1
                If StrComp(Replace(Replace(r.Text, ChrW$(CODE_WORD_SOFT_HYPHEN), ""), ChrW$(CODE_SOFT_HYPHEN), ""), LORD_WORD, vbBinaryCompare) <> 0 Then nNotLord = nNotLord + 1
            End If
            r.Collapse wdCollapseEnd
        Loop
    End With
    CountStyleRuns = n
End Function

' The runs in DivineName plus DivineNameEmphasis in the whole main text: the verse places plus the appendix's (645 + 18 expected).
Public Function CountDivineNameRuns(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim nPlain As Long
    Dim nEmph As Long

    On Error GoTo PROC_ERR
    Set oDoc = ResolveDoc(sDocName)
    nPlain = CountStyleRuns(oDoc, STYLE_DIVINE_NAME)
    nEmph = CountStyleRuns(oDoc, STYLE_DIVINE_NAME_EMPHASIS)
    Debug.Print "CountDivineNameRuns: " & STYLE_DIVINE_NAME & " " & nPlain & ", " & STYLE_DIVINE_NAME_EMPHASIS & " " & nEmph
    CountDivineNameRuns = nPlain + nEmph
    Exit Function
PROC_ERR:
    m_LastError = "CountDivineNameRuns: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    CountDivineNameRuns = -1
End Function

' Test 108 (K-12 step 3, 2026-12-06): the LORD places of the pinned list are exactly the divine-name runs of the VERSES (VerseText
' paragraphs; the 18 places of the Names of God appendix are checked by Test 105 against its text file). Counts
'   - a listed place that is not found (verse, n-th "Lord", context) or not styled DivineName / DivineNameEmphasis;
'   - every run in those styles beyond the places found styled (a styled "Lord" that is not listed);
'   - every such run whose text is not "Lord".
' Returns the number (expected 0), -1 when the check itself failed (for example the list is missing). ListDivineNamePlaces writes each
' place to rpt\DivineNamePlaces.txt.
Public Function CountDivineNamePlaceMismatches(Optional ByVal sDocName As String = "", Optional ByVal sListPath As String = "") As Long
    Dim oDoc As Word.Document
    Dim nPending As Long
    Dim nDone As Long
    Dim nProblems As Long
    Dim nRuns As Long
    Dim nNotLord As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    nProblems = ResolveAll(oDoc, sListPath, nPending, nDone)
    If nProblems < 0 Then GoTo PROC_FAIL
    nRuns = CountStyleRuns(oDoc, STYLE_DIVINE_NAME, nNotLord, True) + CountStyleRuns(oDoc, STYLE_DIVINE_NAME_EMPHASIS, nNotLord, True)
    CountDivineNamePlaceMismatches = nProblems + nPending + Abs(nRuns - nDone) + nNotLord
    Exit Function
PROC_ERR:
    m_LastError = "CountDivineNamePlaceMismatches: " & Err.Number & " " & Err.Description
PROC_FAIL:
    Debug.Print m_LastError
    CountDivineNamePlaceMismatches = -1
End Function
