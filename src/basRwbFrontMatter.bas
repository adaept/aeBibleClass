Attribute VB_Name = "basRwbFrontMatter"
Option Explicit
Option Compare Text

' Classification: docm clean-up and export taxonomy (RT-22a). Not used by runtime ribbon navigation.
'
' basRwbFrontMatter - the styles and the text of the RWB front matter (title page, epigraph, Introduction, acknowledgments, signature,
' copyright page with the CC0 statement) of the scripture-only publication. Owner decisions (2026-11-11): RT-20 route A (the styles are
' KEPT by the scripture-only export, GetScriptureOnlyStyles; the front matter ships in 1.1.1), a character style for italics, the CC0
' paragraph on the copyright page, three sections (title page | Introduction to signature | copyright page) so the title and copyright
' pages can be centred vertically with Word's own Page Setup > Layout > Vertical alignment, no page numbers on these pages.
' The text comes from "RWB Introduction.docx" (accepted by the owner, no tracked changes), converted to frontmatter\rwb-front-matter.txt:
'   @section<TAB>center|top       starts a section (a Next Page break between sections) with that vertical alignment
'   STYLE<TAB>text                one paragraph; {i}...{/i} inside the text = character style RWBFrontItalic; {dn}...{/dn} = the
'                                 divine name, character style DivineName (K-12, 2026-12-06: "Lord" for YHWH, printed L + small ORD);
'                                 {justify} at the start of the text = direct justified alignment of that paragraph (the CC0 paragraph,
'                                 as the owner set it in the docm on 2026-11-11)
'   @pagebreak                    the NEXT paragraph starts a new page: a direct "page break before" on that paragraph only (the styles keep
'                                 PageBreakBefore False); used on the Introduction heading when the Foreword stands before it in the same
'                                 section (owner decision 2026-11-13, RT-78: no new section)
'   # ...                         a comment
' Its single style ("BODY") and its direct Times New Roman runs are NOT carried over: InsertFrontMatter inserts the text paragraph by
' paragraph into these styles.
'
' Six paragraph styles and one character style, all starting with RWBFront so that they never clash with the Study Bible styles (Title,
' Acknowledgments, Introduction ... are all on the STRIP list). Heading 1 is not used on purpose: the export counts 66 Heading 1 books and
' the Bible Index depends on it.
'
' Fonts: Liberation Serif for the six paragraph styles (the free metric twin of Times New Roman, the look of the draft and of the other
' front styles). Latin, Other and Complex-script slots are set to the same font; the East Asian slot is set by FixStyleSlotFonts of
' basDocmHygiene (Word refuses a Latin-only font there), so run that after CreateFrontMatterStyles. The character style RWBFrontItalic
' sets only Italic: it keeps the font of the paragraph it is used in.
'
' Page layout (FU-34): a section break copies the page setup of the section it splits, which here is the Study Bible's own US Letter title
' page. InsertFrontMatter therefore copies the page setup of the Bible Index section (the first section holding a BibleIndexEyebrow
' paragraph), the layout of the scripture-only pages, onto every front section.
'
' Entry points (Immediate window, one statement each; the document name is optional, default ActiveDocument):
'   ? ListFrontMatterStyles            read-only: prints one line per style (present or missing, font, size); returns the number missing
'   ? CreateFrontMatterStyles          creates the missing styles with their specification; returns the number created (-1 = failed);
'                                      never touches text (compares the text length before and after)
'   ? CountFrontMatterStylesOutsideSpec   styles that exist but differ from the specification (expected 0 once created)
'   ? InsertFrontMatter("C:\...\frontmatter\rwb-front-matter.txt")
'                                      inserts the text at the very top as new leading sections; refuses when section 1 already holds front
'                                      matter or a style is missing or differs; returns the number of paragraphs inserted (-1 = failed).
'                                      Run it on a COPY first.
'   ? InsertForeword("C:\...\frontmatter\rwb-front-matter.txt")
'                                      for a docm that ALREADY has the front matter (RT-78): inserts the paragraphs that the text file holds
'                                      before the Introduction heading, in the Introduction's section, at the start of that section, and
'                                      applies @pagebreak to the Introduction heading; refuses when something already stands before the
'                                      heading in its section, when Track Changes is on or a style is missing; returns the number of
'                                      paragraphs inserted (-1 = failed, see FrontMatterLastError). Run it on a COPY first.
' Reference: basTEST_aeBibleConfig.RUN_TAXONOMY_STYLES carries the same specification as AuditOneStyle rows;
' rvw\Plan_rwb_1_1_1_release_train_2026-11-08.md rows RT-20 to RT-24.

Public Const STYLE_FRONT_TITLE As String = "RWBFrontTitle"
Public Const STYLE_FRONT_EPIGRAPH As String = "RWBFrontEpigraph"
Public Const STYLE_FRONT_HEADING As String = "RWBFrontHeading"
Public Const STYLE_FRONT_BODY As String = "RWBFrontBody"
Public Const STYLE_FRONT_SIGNATURE As String = "RWBFrontSignature"
Public Const STYLE_FRONT_COPYRIGHT As String = "RWBFrontCopyright"
Public Const STYLE_FRONT_ITALIC As String = "RWBFrontItalic"
' RT-142 option B (owner 2026-12-01): the back matter ("Names of God") has its own two paragraph styles, formatted as their front twins,
' so every tool tells back matter from front matter by the style name (the Node export writes it as the USFM book BAK); italics use
' the existing character style RWBFrontItalic (decision L-4).
Public Const STYLE_BACK_HEADING As String = "RWBBackHeading"
Public Const STYLE_BACK_BODY As String = "RWBBackBody"

' Which version of this module is loaded (changes with every edit; printed by DescribeFrontMatterStyles).
Public Const FRONT_MATTER_VERSION As String = "2026-12-06 n (K-12: {dn} divine-name spans in the text files; Test 105 compares them; ApplyBackMatterDivineNames)"
Private Const LAST_BOOK_HEADING As String = "REVELATION"   ' the back matter follows the section of this Heading 1
Private Const BACK_TEXT_FOLDER As String = "frontmatter"      ' Test 105: the approved back-matter text, beside the document
Private Const BACK_TEXT_FILE As String = "rwb-back-matter.txt"
Private Const BACK_CARRIER_STYLE As String = "BodyText"     ' the empty paragraph that carries the back-matter section break

Private Const FRONT_FONT As String = "Liberation Serif"
Private Const BASE_CHARACTER_STYLE As String = "Default Paragraph Font"
Private Const INDEX_HOST_STYLE As String = "BibleIndexEyebrow"
Private Const LANG_ENGLISH_US As Long = 1033
Private Const ALIGN_CENTER As Long = 1
Private Const ALIGN_RIGHT As Long = 2
Private Const ALIGN_JUSTIFY As Long = 3
Private Const MARK_ITALIC_OPEN As String = "{i}"
Private Const MARK_ITALIC_CLOSE As String = "{/i}"
Private Const MARK_DN_OPEN As String = "{dn}"          ' K-12: the divine name (character style DivineName)
Private Const MARK_DN_CLOSE As String = "{/dn}"
Private Const SPAN_KIND_DN As String = "d:"           ' a divine-name span in a span list ("d:start-end;"); italic spans have no prefix
Private Const MARK_JUSTIFY As String = "{justify}"
Private Const DIRECTIVE_SECTION As String = "@section"
Private Const DIRECTIVE_PAGEBREAK As String = "@pagebreak"
Private Const INTRO_HEADING_TEXT As String = "Introduction"
Private Const VALIGN_TOP_NAME As String = "top"
Private Const VALIGN_CENTER_NAME As String = "center"
Private Const MAX_ITALIC_SPANS As Long = 64
Private Const MAX_FRONT_SECTIONS As Long = 12
Private Const MAX_FOREIGN_HITS As Long = 1000
Private Const STYLE_HEADER As String = "TheHeaders"
Private Const STYLE_FOOTER As String = "TheFooters"
Private m_LastError As String

' The text of the last error ("" = none), for callers that cannot see the Immediate window.
Public Function FrontMatterLastError() As String
    FrontMatterLastError = m_LastError
End Function

' The six paragraph styles, in the order of the Word style gallery (the order used in GetApprovedStyles).
Public Function GetFrontMatterStyles() As Variant
    GetFrontMatterStyles = Array(STYLE_FRONT_TITLE, STYLE_FRONT_EPIGRAPH, STYLE_FRONT_HEADING, _
                                 STYLE_FRONT_BODY, STYLE_FRONT_SIGNATURE, STYLE_FRONT_COPYRIGHT)
End Function

' RT-142: the two paragraph styles of the back matter, in the order of the Word style gallery (the order used in GetApprovedStyles).
Public Function GetBackMatterStyles() As Variant
    GetBackMatterStyles = Array(STYLE_BACK_HEADING, STYLE_BACK_BODY)
End Function

' The character styles of the front matter (the one for italics).
Public Function GetFrontMatterCharacterStyles() As Variant
    GetFrontMatterCharacterStyles = Array(STYLE_FRONT_ITALIC)
End Function

' One specification per paragraph style: Array(size, alignment, space before, space after, bold, italic, Next-style name).
' Single line spacing, no first-line indent and no page break before for all six (the same values the taxonomy audit checks; the page
' breaks are the section breaks). The title has no space before: its page is centred vertically by the section, so a gap would shift it.
' The epigraph is not italic itself: only its quotation is, through RWBFrontItalic ("(Prov 4:18)" stays roman). The Introduction heading
' has a gap of 72 points (one inch) above it: the Introduction runs over several pages, so it is not centred, it just starts lower.
Private Function SpecFor(ByVal sStyle As String) As Variant
    Select Case sStyle
        Case STYLE_FRONT_TITLE:     SpecFor = Array(36, ALIGN_CENTER, 0, 12, False, False, STYLE_FRONT_EPIGRAPH)
        Case STYLE_FRONT_EPIGRAPH:  SpecFor = Array(12, ALIGN_CENTER, 12, 30, False, False, STYLE_FRONT_HEADING)
        Case STYLE_FRONT_HEADING:   SpecFor = Array(22, ALIGN_CENTER, 72, 12, False, False, STYLE_FRONT_BODY)
        Case STYLE_FRONT_BODY:      SpecFor = Array(12, ALIGN_JUSTIFY, 0, 12, False, False, STYLE_FRONT_BODY)
        Case STYLE_FRONT_SIGNATURE: SpecFor = Array(12, ALIGN_RIGHT, 12, 0, False, False, STYLE_FRONT_BODY)
        Case STYLE_FRONT_COPYRIGHT: SpecFor = Array(10, ALIGN_CENTER, 0, 6, False, False, STYLE_FRONT_COPYRIGHT)
        ' RT-142: the back styles are formatted exactly as their front twins; only the Next style stays inside the back matter.
        Case STYLE_BACK_HEADING:    SpecFor = Array(22, ALIGN_CENTER, 72, 12, False, False, STYLE_BACK_BODY)
        Case STYLE_BACK_BODY:       SpecFor = Array(12, ALIGN_JUSTIFY, 0, 12, False, False, STYLE_BACK_BODY)
        Case Else:                  SpecFor = Empty
    End Select
End Function

Public Function ListFrontMatterStyles(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim vNames As Variant
    Dim i As Long
    Dim oStyle As Word.Style
    Dim nMissing As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    vNames = AllFrontMatterStyleNames()
    For i = LBound(vNames) To UBound(vNames)
        Set oStyle = FindStyle(oDoc, CStr(vNames(i)))
        If oStyle Is Nothing Then
            nMissing = nMissing + 1
            Debug.Print vNames(i) & " | MISSING"
        Else
            Debug.Print vNames(i) & " | " & oStyle.Font.Name & " | " & oStyle.Font.Size & " | align " & oStyle.ParagraphFormat.Alignment
        End If
    Next i
    Debug.Print "ListFrontMatterStyles: " & nMissing & " of " & (UBound(vNames) - LBound(vNames) + 1) & " missing in " & oDoc.Name
    ListFrontMatterStyles = nMissing
    Exit Function
PROC_ERR:
    m_LastError = "ListFrontMatterStyles: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    ListFrontMatterStyles = -1
End Function

Public Function CreateFrontMatterStyles(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim vNames As Variant
    Dim i As Long
    Dim nCreated As Long
    Dim nLenBefore As Long
    Dim oPrevious As Word.Document

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    ' Word resolves a Next style in the ACTIVE document (error 5171 when another document is active, as in the COM harness
    ' where a scratch document holds the modules), so the target is activated for the run and the previous one restored.
    Set oPrevious = ActiveDocument
    If Not oDoc Is oPrevious Then oDoc.Activate
    nLenBefore = Len(oDoc.Content.Text)
    vNames = GetFrontMatterStyles()
    ' All styles are created before any specification is applied: a style's Next style may be one created later in the list
    ' (error 5834 on the first live run, 2026-11-11).
    For i = LBound(vNames) To UBound(vNames)
        If FindStyle(oDoc, CStr(vNames(i))) Is Nothing Then
            oDoc.Styles.Add name:=CStr(vNames(i)), Type:=wdStyleTypeParagraph
            nCreated = nCreated + 1
        End If
    Next i
    If FindStyle(oDoc, STYLE_FRONT_ITALIC) Is Nothing Then
        oDoc.Styles.Add name:=STYLE_FRONT_ITALIC, Type:=wdStyleTypeCharacter
        nCreated = nCreated + 1
    End If
    For i = LBound(vNames) To UBound(vNames)
        ApplySpec oDoc, oDoc.Styles(CStr(vNames(i)))
    Next i
    oDoc.Styles(STYLE_FRONT_ITALIC).Font.Italic = True
    If Not oDoc Is oPrevious Then oPrevious.Activate
    If Len(oDoc.Content.Text) <> nLenBefore Then
        m_LastError = "CreateFrontMatterStyles: the document text length changed (" & nLenBefore & " -> " & Len(oDoc.Content.Text) & ")."
        Debug.Print m_LastError
        CreateFrontMatterStyles = -1
        Exit Function
    End If
    Debug.Print "CreateFrontMatterStyles: " & nCreated & " style(s) created, the rest only re-set. Text length unchanged (" & nLenBefore & ")."
    CreateFrontMatterStyles = nCreated
    Exit Function
PROC_ERR:
    m_LastError = "CreateFrontMatterStyles: " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not oPrevious Is Nothing Then If Not oDoc Is oPrevious Then oPrevious.Activate
    On Error GoTo 0
    Debug.Print m_LastError
    CreateFrontMatterStyles = -1
End Function

Public Function CountFrontMatterStylesOutsideSpec(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim vNames As Variant
    Dim i As Long
    Dim oStyle As Word.Style
    Dim nOutside As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    vNames = GetFrontMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        Set oStyle = FindStyle(oDoc, CStr(vNames(i)))
        If oStyle Is Nothing Then
            nOutside = nOutside + 1
        ElseIf Not MatchesSpec(oStyle, SpecFor(CStr(vNames(i)))) Then
            nOutside = nOutside + 1
            Debug.Print vNames(i) & " | differs from the specification"
        End If
    Next i
    Set oStyle = FindStyle(oDoc, STYLE_FRONT_ITALIC)
    If oStyle Is Nothing Then
        nOutside = nOutside + 1
    ElseIf Not MatchesItalicSpec(oStyle) Then
        nOutside = nOutside + 1
        Debug.Print STYLE_FRONT_ITALIC & " | differs from the specification"
    End If
    Debug.Print "CountFrontMatterStylesOutsideSpec: " & nOutside
    CountFrontMatterStylesOutsideSpec = nOutside
    Exit Function
PROC_ERR:
    m_LastError = "CountFrontMatterStylesOutsideSpec: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    CountFrontMatterStylesOutsideSpec = -1
End Function

' Read-only diagnostic: for each paragraph style, every property that MatchesSpec compares, with the wanted value beside it.
' Use it when CountFrontMatterStylesOutsideSpec lists a style: it shows which property is the one that differs.
Public Sub DescribeFrontMatterStyles(Optional ByVal sDocName As String = "")
    Dim oDoc As Word.Document
    Dim vNames As Variant
    Dim i As Long
    Dim oStyle As Word.Style
    Dim vSpec As Variant

    On Error GoTo PROC_ERR
    Set oDoc = ResolveDoc(sDocName)
    Debug.Print "basRwbFrontMatter version " & FRONT_MATTER_VERSION & " - " & oDoc.Name
    vNames = GetFrontMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        Set oStyle = FindStyle(oDoc, CStr(vNames(i)))
        If oStyle Is Nothing Then
            Debug.Print vNames(i) & " | MISSING"
        Else
            vSpec = SpecFor(CStr(vNames(i)))
            With oStyle
                Debug.Print vNames(i) & " | fonts " & .Font.NameAscii & "/" & .Font.NameOther & "/" & .Font.NameBi & _
                    " | size " & .Font.Size & " (want " & vSpec(0) & ")" & _
                    " | align " & .ParagraphFormat.Alignment & " (want " & vSpec(1) & ")" & _
                    " | before " & .ParagraphFormat.SpaceBefore & " (want " & vSpec(2) & ")" & _
                    " | after " & .ParagraphFormat.SpaceAfter & " (want " & vSpec(3) & ")" & _
                    " | bold " & .Font.Bold & " | italic " & .Font.Italic & " (want " & vSpec(5) & ")" & _
                    " | page break before " & .ParagraphFormat.PageBreakBefore & " (want False)" & _
                    " | base [" & CStr(.BaseStyle) & "] | rule " & .ParagraphFormat.LineSpacingRule & _
                    " | first indent " & .ParagraphFormat.FirstLineIndent & " | spec match " & MatchesSpec(oStyle, vSpec)
            End With
        End If
    Next i
    Set oStyle = FindStyle(oDoc, STYLE_FRONT_ITALIC)
    If oStyle Is Nothing Then
        Debug.Print STYLE_FRONT_ITALIC & " | MISSING"
    Else
        Debug.Print STYLE_FRONT_ITALIC & " | italic " & oStyle.Font.Italic & " | base [" & CStr(oStyle.BaseStyle) & "] | spec match " & MatchesItalicSpec(oStyle)
    End If
    Exit Sub
PROC_ERR:
    Debug.Print "DescribeFrontMatterStyles: " & Err.Number & " " & Err.Description
End Sub

' True when any paragraph of the section is in one of the six RWBFront paragraph styles. Pass 5 of the export uses it to find the front
' sections; InsertFrontMatter uses it to refuse a second insert.
Public Function SectionHoldsFrontStyle(ByVal oSection As Object) As Boolean
    Dim vNames As Variant
    Dim oPara As Object
    Dim i As Long

    vNames = GetFrontMatterStyles()
    For Each oPara In oSection.Range.Paragraphs
        For i = LBound(vNames) To UBound(vNames)
            If StrComp(oPara.Style.NameLocal, CStr(vNames(i)), vbTextCompare) = 0 Then
                SectionHoldsFrontStyle = True
                Exit Function
            End If
        Next i
    Next oPara
End Function

' RT-142: True when the section holds an RWBBack paragraph (the back-matter section that InsertBackMatter makes after Revelation).
Public Function SectionHoldsBackStyle(ByVal oSection As Object) As Boolean
    Dim vNames As Variant
    Dim oPara As Object
    Dim i As Long

    vNames = GetBackMatterStyles()
    For Each oPara In oSection.Range.Paragraphs
        For i = LBound(vNames) To UBound(vNames)
            If StrComp(oPara.Style.NameLocal, CStr(vNames(i)), vbTextCompare) = 0 Then
                SectionHoldsBackStyle = True
                Exit Function
            End If
        Next i
    Next oPara
End Function

' The number of leading sections that hold an RWBFront paragraph (0 = the document has no RWB front matter).
Public Function CountLeadingFrontSections(ByVal oDoc As Object) As Long
    Dim n As Long

    Do While n < oDoc.Sections.Count And n < MAX_FRONT_SECTIONS
        If Not SectionHoldsFrontStyle(oDoc.Sections(n + 1)) Then Exit Do
        n = n + 1
    Loop
    CountLeadingFrontSections = n
End Function

' Inserts the front matter at the very top of the document as new leading sections. Returns the number of paragraphs inserted, -1 on
' failure (see FrontMatterLastError). Refuses (and changes nothing) when section 1 already holds front matter, when a style is missing or
' differs from its specification, or when the text file is not as expected. Each section ends with a Next Page section break that REPLACES
' the paragraph mark of its last paragraph (no empty carrier paragraph). The page setup of the Bible Index section is copied onto the front
' sections, their vertical alignment comes from the file, they get no page-number footer, and the inserted text gets English (US) and "do
' not check spelling" (owner decision A, FU-32). The document text must grow by exactly the inserted length, else the routine reports it.
Public Function InsertFrontMatter(ByVal sTextFile As String, Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim oPrevious As Word.Document
    Dim oPara As Word.Paragraph
    Dim vLines As Variant
    Dim aStarts(0 To MAX_ITALIC_SPANS - 1) As Long
    Dim aEnds(0 To MAX_ITALIC_SPANS - 1) As Long
    Dim aSectionAlign() As Long
    Dim aStyle() As String
    Dim aPlain() As String
    Dim aSpans() As String
    Dim aSectionOf() As Long
    Dim aJustify() As Boolean
    Dim aBreak() As Boolean
    Dim nParas As Long
    Dim nSections As Long
    Dim nSpans As Long
    Dim i As Long
    Dim k As Long
    Dim lPos As Long
    Dim lStart As Long
    Dim nLenBefore As Long
    Dim nGrew As Long
    Dim bLast As Boolean
    Dim sStyle As String
    Dim sText As String
    Dim sArg As String

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    Set oPrevious = ActiveDocument
    If Not oDoc Is oPrevious Then oDoc.Activate

    If SectionHoldsFrontStyle(oDoc.Sections(1)) Then
        m_LastError = "InsertFrontMatter: section 1 of " & oDoc.Name & " already holds front matter; nothing inserted."
        GoTo PROC_FAIL
    End If
    If CountFrontMatterStylesOutsideSpec(oDoc.Name) <> 0 Then
        m_LastError = "InsertFrontMatter: a front-matter style is missing or differs from its specification (run CreateFrontMatterStyles); nothing inserted."
        GoTo PROC_FAIL
    End If
    m_LastError = ""

    ' Phase 1: read and check the whole text file before the document is touched.
    If Not ParseFrontText(sTextFile, aSectionAlign, aStyle, aPlain, aSpans, aSectionOf, aJustify, aBreak, nParas, nSections) Then GoTo PROC_FAIL

    ' Phase 2: insert. The last paragraph of a section is inserted WITHOUT a paragraph mark and the Next Page section break is put right
    ' after its text, so the break terminates that paragraph (a break inserted at a paragraph mark leaves the mark behind: an empty
    ' paragraph at the start of the next section, found on the first run, 2026-11-11).
    nLenBefore = Len(oDoc.Content.Text)
    lPos = 0
    For i = 0 To nParas - 1
        bLast = (i = nParas - 1)
        If Not bLast Then bLast = (aSectionOf(i + 1) <> aSectionOf(i))
        lStart = lPos
        If bLast Then
            oDoc.Range(lPos, lPos).InsertAfter aPlain(i)
            oDoc.Range(lPos + Len(aPlain(i)), lPos + Len(aPlain(i))).InsertBreak wdSectionBreakNextPage
        Else
            oDoc.Range(lPos, lPos).InsertAfter aPlain(i) & vbCr
        End If
        lPos = lPos + Len(aPlain(i)) + 1
        Set oPara = oDoc.Range(lStart, lStart).Paragraphs(1)
        oPara.Style = oDoc.Styles(aStyle(i))
        If aJustify(i) Then oPara.Alignment = wdAlignParagraphJustify
        If aBreak(i) Then oPara.PageBreakBefore = True
        ApplyItalicSpans oDoc, lStart, aSpans(i)
    Next i
    If oDoc.Sections.Count < nSections + 1 Then
        m_LastError = "InsertFrontMatter: " & nSections & " section break(s) were expected to give at least " & (nSections + 1) & " sections, the document has " & oDoc.Sections.Count & "."
        GoTo PROC_FAIL
    End If

    ApplyFrontSectionLayout oDoc, nSections, aSectionAlign
    If m_LastError <> "" Then GoTo PROC_FAIL

    With oDoc.Range(0, lPos)
        .LanguageID = LANG_ENGLISH_US
        .NoProofing = True
        .LanguageDetected = False
    End With

    nGrew = Len(oDoc.Content.Text) - nLenBefore
    If nGrew <> lPos Then
        m_LastError = "InsertFrontMatter: the document text grew by " & nGrew & " characters, expected " & lPos & " (the text; each section break terminates its last paragraph)."
        GoTo PROC_FAIL
    End If
    If Not oDoc Is oPrevious Then oPrevious.Activate
    Debug.Print "InsertFrontMatter: " & nParas & " paragraph(s) in " & nSections & " section(s) inserted, " & lPos & " characters, now " & oDoc.Sections.Count & " section(s) in " & oDoc.Name & "."
    InsertFrontMatter = nParas
    Exit Function
PROC_ERR:
    m_LastError = "InsertFrontMatter: " & Err.Number & " " & Err.Description
PROC_FAIL:
    On Error Resume Next
    If Not oPrevious Is Nothing Then If Not oDoc Is oPrevious Then oPrevious.Activate
    On Error GoTo 0
    Debug.Print m_LastError
    InsertFrontMatter = -1
End Function

' Reads and checks the text file (UTF-8, LF): one entry per paragraph in aStyle/aPlain/aSpans/aSectionOf/aJustify/aBreak (0-based, nParas of
' them), one vertical alignment per section in aSectionAlign (nSections of them). The document is not touched. False = failed (m_LastError).
Private Function ParseFrontText(ByVal sTextFile As String, ByRef aSectionAlign() As Long, ByRef aStyle() As String, ByRef aPlain() As String, _
        ByRef aSpans() As String, ByRef aSectionOf() As Long, ByRef aJustify() As Boolean, ByRef aBreak() As Boolean, _
        ByRef nParas As Long, ByRef nSections As Long, Optional ByVal bBack As Boolean = False) As Boolean
    Dim vLines As Variant
    Dim aStarts(0 To MAX_ITALIC_SPANS - 1) As Long
    Dim aEnds(0 To MAX_ITALIC_SPANS - 1) As Long
    Dim aIsDn(0 To MAX_ITALIC_SPANS - 1) As Boolean
    Dim nSpans As Long
    Dim sItalic As String
    Dim sDn As String
    Dim i As Long
    Dim k As Long
    Dim sStyle As String
    Dim sText As String
    Dim sArg As String
    Dim bBreakNext As Boolean

    On Error GoTo PROC_ERR
    nParas = 0
    nSections = 0
    vLines = Split(Replace(ReadUtf8Text(sTextFile), vbCrLf, vbLf), vbLf)
    ReDim aSectionAlign(0 To MAX_FRONT_SECTIONS - 1)
    ReDim aStyle(0 To UBound(vLines))
    ReDim aPlain(0 To UBound(vLines))
    ReDim aSpans(0 To UBound(vLines))
    ReDim aSectionOf(0 To UBound(vLines))
    ReDim aJustify(0 To UBound(vLines))
    ReDim aBreak(0 To UBound(vLines))
    For i = LBound(vLines) To UBound(vLines)
        If Len(vLines(i)) = 0 Or Left$(vLines(i), 1) = "#" Then
            ' blank line or comment
        ElseIf Trim$(vLines(i)) = DIRECTIVE_PAGEBREAK Then
            If nSections = 0 Then
                m_LastError = "InsertFrontMatter: line " & (i + 1) & ": " & DIRECTIVE_PAGEBREAK & " before the first " & DIRECTIVE_SECTION & " line."
                Exit Function
            End If
            bBreakNext = True
        ElseIf Left$(vLines(i), Len(DIRECTIVE_SECTION)) = DIRECTIVE_SECTION Then
            If bBreakNext Then
                m_LastError = "InsertFrontMatter: line " & (i + 1) & ": " & DIRECTIVE_PAGEBREAK & " must be followed by a paragraph, not by " & DIRECTIVE_SECTION & "."
                Exit Function
            End If
            If nSections >= MAX_FRONT_SECTIONS Then
                m_LastError = "InsertFrontMatter: more than " & MAX_FRONT_SECTIONS & " sections in the text file."
                Exit Function
            End If
            k = InStr(1, vLines(i), vbTab, vbBinaryCompare)
            sArg = IIf(k = 0, "", LCase$(Trim$(Mid$(vLines(i), k + 1))))
            If sArg = VALIGN_CENTER_NAME Then
                aSectionAlign(nSections) = wdAlignVerticalCenter
            ElseIf sArg = VALIGN_TOP_NAME Then
                aSectionAlign(nSections) = wdAlignVerticalTop
            Else
                m_LastError = "InsertFrontMatter: line " & (i + 1) & ": " & DIRECTIVE_SECTION & " needs a tab and " & VALIGN_TOP_NAME & " or " & VALIGN_CENTER_NAME & "."
                Exit Function
            End If
            nSections = nSections + 1
        Else
            If nSections = 0 Then
                m_LastError = "InsertFrontMatter: line " & (i + 1) & ": a paragraph before the first " & DIRECTIVE_SECTION & " line."
                Exit Function
            End If
            k = InStr(1, vLines(i), vbTab, vbBinaryCompare)
            If k = 0 Then
                m_LastError = "InsertFrontMatter: line " & (i + 1) & " of the text file has no tab after the style name."
                Exit Function
            End If
            sStyle = Left$(vLines(i), k - 1)
            sText = Mid$(vLines(i), k + 1)
            aJustify(nParas) = (Left$(sText, Len(MARK_JUSTIFY)) = MARK_JUSTIFY)
            If aJustify(nParas) Then sText = Mid$(sText, Len(MARK_JUSTIFY) + 1)
            If bBack And Not IsBackMatterParagraphStyle(sStyle) Then
                m_LastError = "InsertBackMatter: line " & (i + 1) & " names the style """ & sStyle & """, which is not a back-matter paragraph style."
                Exit Function
            ElseIf Not bBack And Not IsFrontMatterParagraphStyle(sStyle) Then
                m_LastError = "InsertFrontMatter: line " & (i + 1) & " names the style """ & sStyle & """, which is not a front-matter paragraph style."
                Exit Function
            End If
            aStyle(nParas) = sStyle
            ' The owner's hand-set optional hyphens are U+00AD in the text file; Word stores an optional hyphen as Chr(31) in a range's text (the docx
            ' element is w:softHyphen). The export keeps them in the front matter (Pass4b skips the front sections, 2026-11-12).
            aPlain(nParas) = Replace(StripSpanMarkers(sText, aStarts, aEnds, aIsDn, nSpans), ChrW(173), Chr$(31))
            ' the span list: the italic spans, then the divine-name spans with the prefix d: (the order of SpansOf)
            sItalic = ""
            sDn = ""
            For k = 0 To nSpans - 1
                If aIsDn(k) Then
                    sDn = sDn & SPAN_KIND_DN & aStarts(k) & "-" & aEnds(k) & ";"
                Else
                    sItalic = sItalic & aStarts(k) & "-" & aEnds(k) & ";"
                End If
            Next k
            aSpans(nParas) = sItalic & sDn
            aSectionOf(nParas) = nSections
            aBreak(nParas) = bBreakNext
            bBreakNext = False
            nParas = nParas + 1
        End If
    Next i
    If bBreakNext Then
        m_LastError = "InsertFrontMatter: the last " & DIRECTIVE_PAGEBREAK & " line is not followed by a paragraph."
        Exit Function
    End If
    If nParas = 0 Then
        m_LastError = "InsertFrontMatter: the text file holds no paragraph; nothing inserted."
        Exit Function
    End If
    ParseFrontText = True
    Exit Function
PROC_ERR:
    m_LastError = "InsertFrontMatter: " & Err.Number & " " & Err.Description
End Function

' RT-142 (option B, owner 2026-12-01): creates or re-sets the two back-matter paragraph styles with the specifications of their front twins
' (and the italic character style when it is missing). Returns the number of styles created, -1 = failed (FrontMatterLastError).
Public Function CreateBackMatterStyles(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim oPrevious As Word.Document
    Dim vNames As Variant
    Dim i As Long
    Dim nCreated As Long
    Dim nLenBefore As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    Set oPrevious = ActiveDocument
    If Not oDoc Is oPrevious Then oDoc.Activate   ' a Next style is resolved in the ACTIVE document (error 5171)
    nLenBefore = Len(oDoc.Content.Text)
    vNames = GetBackMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If FindStyle(oDoc, CStr(vNames(i))) Is Nothing Then
            oDoc.Styles.Add name:=CStr(vNames(i)), Type:=wdStyleTypeParagraph
            nCreated = nCreated + 1
        End If
    Next i
    If FindStyle(oDoc, STYLE_FRONT_ITALIC) Is Nothing Then
        oDoc.Styles.Add name:=STYLE_FRONT_ITALIC, Type:=wdStyleTypeCharacter
        oDoc.Styles(STYLE_FRONT_ITALIC).Font.Italic = True
        nCreated = nCreated + 1
    End If
    For i = LBound(vNames) To UBound(vNames)
        ApplySpec oDoc, oDoc.Styles(CStr(vNames(i)))
    Next i
    If Not oDoc Is oPrevious Then oPrevious.Activate
    If Len(oDoc.Content.Text) <> nLenBefore Then
        m_LastError = "CreateBackMatterStyles: the document text length changed (" & nLenBefore & " -> " & Len(oDoc.Content.Text) & ")."
        Debug.Print m_LastError
        CreateBackMatterStyles = -1
        Exit Function
    End If
    Debug.Print "CreateBackMatterStyles: " & nCreated & " style(s) created, the rest only re-set. Text length unchanged (" & nLenBefore & ")."
    CreateBackMatterStyles = nCreated
    Exit Function
PROC_ERR:
    m_LastError = "CreateBackMatterStyles: " & Err.Number & " " & Err.Description
    On Error Resume Next
    If Not oPrevious Is Nothing Then If Not oDoc Is oPrevious Then oPrevious.Activate
    On Error GoTo 0
    Debug.Print m_LastError
    CreateBackMatterStyles = -1
End Function

' True when a paragraph of the document already carries a back-matter style (a second insertion is refused).
Private Function HasBackMatter(ByVal oDoc As Word.Document) As Boolean
    Dim vNames As Variant
    Dim i As Long
    Dim oRange As Word.Range

    vNames = GetBackMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If Not FindStyle(oDoc, CStr(vNames(i))) Is Nothing Then
            Set oRange = oDoc.Content
            With oRange.Find
                .ClearFormatting
                .Text = ""
                .Style = oDoc.Styles(CStr(vNames(i)))
                .Format = True
                .Forward = True
                .Wrap = wdFindStop
                If .Execute Then HasBackMatter = True: Exit Function
            End With
        End If
    Next i
End Function

' The section that holds the LAST verse of the Bible (the last VerseText paragraph, Rev 22:21), or Nothing. It must lie at or after the
' section of the last book's Heading 1 (LAST_BOOK_HEADING): in the docm the Heading 1 "REVELATION" has a title section of its own and the
' chapters follow in the next section, so the Heading 1's section is NOT the end of the book (the first test on a copy, 2026-12-01, put
' the back matter between the book title and chapter 1 for that reason).
Private Function LastBookSection(ByVal oDoc As Word.Document) As Word.Section
    Dim oHeading As Word.Range
    Dim oVerse As Word.Range
    Set oHeading = oDoc.Content
    With oHeading.Find
        .ClearFormatting
        .Text = LAST_BOOK_HEADING
        .Style = oDoc.Styles(wdStyleHeading1)
        .Format = True
        .MatchCase = True
        .MatchWholeWord = True
        .Forward = True
        .Wrap = wdFindStop
        If Not .Execute Then Exit Function
    End With
    Set oVerse = oDoc.Content
    oVerse.Collapse wdCollapseEnd
    With oVerse.Find
        .ClearFormatting
        .Text = ""
        .Style = oDoc.Styles("VerseText")
        .Format = True
        .Forward = False
        .Wrap = wdFindStop
        If Not .Execute Then Exit Function
    End With
    If oVerse.Sections(1).index < oHeading.Sections(1).index Then Exit Function
    Set LastBookSection = oVerse.Sections(1)
End Function

' RT-142 (owner 2026-12-01, design rvw/RWB Back Matter Design RT-142 2026-12-01.md, decisions L-1 to L-4): puts the back matter of the text file
' (one @section line, then RWBBackHeading/RWBBackBody paragraphs, {i}...{/i} italics) into a NEW section directly after the section of the
' last book (Revelation) and before the Study Bible material that follows it (stripped by the export). The section gets one column, the page
' setup of Revelation's section, its own running header (the text of the first back heading, style TheHeaders, not linked), the footer of
' the book (linked) and continued page numbers. Refuses when the styles are missing or out of specification, when the document already
' has back matter, or when the text file is wrong; nothing is changed on a refusal. Returns the number of paragraphs inserted, -1 = failed.
Public Function InsertBackMatter(ByVal sTextFile As String, Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim oPrevious As Word.Document
    Dim oRev As Word.Section
    Dim oBack As Word.Section
    Dim oPara As Word.Paragraph
    Dim vNames As Variant
    Dim aSectionAlign() As Long
    Dim aStyle() As String
    Dim aPlain() As String
    Dim aSpans() As String
    Dim aSectionOf() As Long
    Dim aJustify() As Boolean
    Dim aBreak() As Boolean
    Dim nParas As Long
    Dim nSections As Long
    Dim nSectionsBefore As Long
    Dim i As Long
    Dim lFirst As Long
    Dim lPos As Long
    Dim lStart As Long
    Dim nLenBefore As Long
    Dim sHeader As String
    Dim sNextHeader As String
    Dim bNextLinked As Boolean
    Dim oAfter As Word.HeaderFooter

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    Set oPrevious = ActiveDocument
    If Not oDoc Is oPrevious Then oDoc.Activate
    vNames = GetBackMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If FindStyle(oDoc, CStr(vNames(i))) Is Nothing Then
            m_LastError = "InsertBackMatter: the style " & vNames(i) & " is missing (run CreateBackMatterStyles); nothing inserted."
            GoTo PROC_FAIL
        End If
        If Not MatchesSpec(oDoc.Styles(CStr(vNames(i))), SpecFor(CStr(vNames(i)))) Then
            m_LastError = "InsertBackMatter: the style " & vNames(i) & " differs from its specification (run CreateBackMatterStyles); nothing inserted."
            GoTo PROC_FAIL
        End If
    Next i
    If HasBackMatter(oDoc) Then
        m_LastError = "InsertBackMatter: " & oDoc.Name & " already has back matter; nothing inserted."
        GoTo PROC_FAIL
    End If
    If Not ParseFrontText(sTextFile, aSectionAlign, aStyle, aPlain, aSpans, aSectionOf, aJustify, aBreak, nParas, nSections, True) Then GoTo PROC_FAIL
    If nSections <> 1 Then
        m_LastError = "InsertBackMatter: the text file must hold exactly one @section line, it holds " & nSections & "; nothing inserted."
        GoTo PROC_FAIL
    End If
    For i = 0 To nParas - 1
        If aStyle(i) = STYLE_BACK_HEADING And Len(sHeader) = 0 Then sHeader = aPlain(i)
    Next i
    If Len(sHeader) = 0 Then
        m_LastError = "InsertBackMatter: the text file has no " & STYLE_BACK_HEADING & " paragraph (it gives the running header); nothing inserted."
        GoTo PROC_FAIL
    End If
    Set oRev = LastBookSection(oDoc)
    If oRev Is Nothing Then
        m_LastError = "InsertBackMatter: no Heading 1 """ & LAST_BOOK_HEADING & """ found; nothing inserted."
        GoTo PROC_FAIL
    End If
    If oRev.index >= oDoc.Sections.Count Then
        m_LastError = "InsertBackMatter: the section of " & LAST_BOOK_HEADING & " is the last section; this routine expects the section that follows it (the Study Bible material); nothing inserted."
        GoTo PROC_FAIL
    End If

    ' Insert at the start of the section after Revelation's: every paragraph with its mark, then the Next Page section break in an empty
    ' BodyText carrier paragraph (see the note after the loop).
    nSectionsBefore = oDoc.Sections.Count
    nLenBefore = Len(oDoc.Content.Text)
    ' The header of the section that follows (the Study Bible's Concordance) as it is now, restored after the split: the new section takes
    ' its place in the chain, and the first test (2026-12-01) left it LINKED to the new header, so it would have read "Names of God".
    With oDoc.Sections(oRev.index + 1).Headers(wdHeaderFooterPrimary)
        bNextLinked = .LinkToPrevious
        sNextHeader = .Range.Text
    End With
    If Right$(sNextHeader, 1) = vbCr Then sNextHeader = Left$(sNextHeader, Len(sNextHeader) - 1)
    lFirst = oRev.Range.End
    lPos = lFirst
    For i = 0 To nParas - 1
        lStart = lPos
        oDoc.Range(lPos, lPos).InsertAfter aPlain(i) & vbCr
        lPos = lPos + Len(aPlain(i)) + 1
        Set oPara = oDoc.Range(lStart, lStart).Paragraphs(1)
        oPara.Style = oDoc.Styles(aStyle(i))
        If aJustify(i) Then oPara.Alignment = wdAlignParagraphJustify
        If aBreak(i) Then oPara.PageBreakBefore = True
        ApplyItalicSpans oDoc, lStart, aSpans(i)
    Next i
    ' The section ends as every other section of the docm does: an EMPTY carrier paragraph in BodyText whose mark is the section break
    ' (Revelation's section ends so). The export's Pass 3 turns such carriers into break-only paragraphs and Pass 5 deletes from that
    ' break to the end; a break that ended a text paragraph instead (the front-matter way, README rule 10) left one section behind
    ' there (export test of 2026-12-01: 11 sections removed instead of 12).
    oDoc.Range(lPos, lPos).InsertBreak wdSectionBreakNextPage
    oDoc.Range(lPos, lPos).Paragraphs(1).Style = oDoc.Styles(BACK_CARRIER_STYLE)
    lPos = lPos + 1
    If oDoc.Sections.Count <> nSectionsBefore + 1 Then
        m_LastError = "InsertBackMatter: one new section was expected (" & (nSectionsBefore + 1) & "), the document has " & oDoc.Sections.Count & "."
        GoTo PROC_FAIL
    End If

    Set oBack = oDoc.Range(lFirst, lFirst).Sections(1)
    ApplyBackSectionLayout oBack, oRev, sHeader
    Set oAfter = oDoc.Sections(oBack.index + 1).Headers(wdHeaderFooterPrimary)
    If Not bNextLinked Then
        oAfter.LinkToPrevious = False
        oAfter.Range.Text = sNextHeader
        oAfter.Range.Style = STYLE_HEADER
    End If
    With oDoc.Range(lFirst, lPos)
        .LanguageID = LANG_ENGLISH_US
        .NoProofing = True
        .LanguageDetected = False
    End With
    If Len(oDoc.Content.Text) - nLenBefore <> lPos - lFirst Then
        m_LastError = "InsertBackMatter: the document text grew by " & (Len(oDoc.Content.Text) - nLenBefore) & " characters, expected " & (lPos - lFirst) & "."
        GoTo PROC_FAIL
    End If
    If Not oDoc Is oPrevious Then oPrevious.Activate
    Debug.Print "InsertBackMatter: " & nParas & " paragraph(s) inserted after " & LAST_BOOK_HEADING & " as section " & oBack.index & " of " & oDoc.Sections.Count & ", " & (lPos - lFirst) & " characters, header """ & sHeader & """."
    InsertBackMatter = nParas
    Exit Function
PROC_ERR:
    m_LastError = "InsertBackMatter: " & Err.Number & " " & Err.Description
PROC_FAIL:
    On Error Resume Next
    If Not oPrevious Is Nothing Then If Not oDoc Is oPrevious Then oPrevious.Activate
    On Error GoTo 0
    Debug.Print m_LastError
    InsertBackMatter = -1
End Function

' The layout of the back-matter section (decisions L-2, L-3): the page setup of Revelation's section, one column, top alignment, a New Page
' start; its own primary header with the given text in TheHeaders (not linked, so Revelation's "REVELATION" does not run on); the footer
' linked to the book's (page numbers); page numbers continue (no restart).
Private Sub ApplyBackSectionLayout(ByVal oBack As Word.Section, ByVal oRev As Word.Section, ByVal sHeader As String)
    With oBack.PageSetup
        .pageWidth = oRev.PageSetup.pageWidth
        .PageHeight = oRev.PageSetup.PageHeight
        .TopMargin = oRev.PageSetup.TopMargin
        .BottomMargin = oRev.PageSetup.BottomMargin
        .leftMargin = oRev.PageSetup.leftMargin
        .rightMargin = oRev.PageSetup.rightMargin
        .gutter = oRev.PageSetup.gutter
        .HeaderDistance = oRev.PageSetup.HeaderDistance
        .FooterDistance = oRev.PageSetup.FooterDistance
        .MirrorMargins = oRev.PageSetup.MirrorMargins
        .OddAndEvenPagesHeaderFooter = oRev.PageSetup.OddAndEvenPagesHeaderFooter
        .DifferentFirstPageHeaderFooter = False
        .SectionStart = wdSectionNewPage
        .VerticalAlignment = wdAlignVerticalTop
        .TextColumns.SetCount 1
    End With
    With oBack.Headers(wdHeaderFooterPrimary)
        .LinkToPrevious = False
        .Range.Text = sHeader
        .Range.Style = STYLE_HEADER
        .PageNumbers.RestartNumberingAtSection = False
    End With
    oBack.Footers(wdHeaderFooterPrimary).LinkToPrevious = True
End Sub

' RT-78 (owner decision 2026-11-13): puts the Foreword into a docm that already has the front matter. The Foreword is the paragraphs of the text file
' that stand before the paragraph "RWBFrontHeading<TAB>Introduction" in the same section of the text file; they are inserted at the start of the
' Introduction's section in the docm, before its heading, and a @pagebreak line before the heading in the text file gives the heading
' "page break before" so that the Introduction starts on its own page. No new section, no new style. Returns the number of paragraphs inserted,
' -1 = failed (nothing is changed on a refusal; see FrontMatterLastError).
Public Function InsertForeword(ByVal sTextFile As String, Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim oPrevious As Word.Document
    Dim oPara As Word.Paragraph
    Dim oHead As Word.Paragraph
    Dim aSectionAlign() As Long
    Dim aStyle() As String
    Dim aPlain() As String
    Dim aSpans() As String
    Dim aSectionOf() As Long
    Dim aJustify() As Boolean
    Dim aBreak() As Boolean
    Dim nParas As Long
    Dim nSections As Long
    Dim nFront As Long
    Dim iHead As Long
    Dim iFirst As Long
    Dim iSection As Long
    Dim i As Long
    Dim lPos As Long
    Dim lStart As Long
    Dim lFirst As Long
    Dim nLenBefore As Long
    Dim nGrew As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    Set oPrevious = ActiveDocument
    If Not oDoc Is oPrevious Then oDoc.Activate

    If oDoc.TrackRevisions Then
        m_LastError = "InsertForeword: Track Changes is on in " & oDoc.Name & "; switch it off first."
        GoTo PROC_FAIL
    End If
    If CountFrontMatterStylesOutsideSpec(oDoc.Name) <> 0 Then
        m_LastError = "InsertForeword: a front-matter style is missing or differs from its specification; nothing inserted."
        GoTo PROC_FAIL
    End If
    If Not ParseFrontText(sTextFile, aSectionAlign, aStyle, aPlain, aSpans, aSectionOf, aJustify, aBreak, nParas, nSections) Then GoTo PROC_FAIL

    ' the Introduction heading in the text file, and the paragraphs before it in its section
    iHead = -1
    For i = 0 To nParas - 1
        If aStyle(i) = STYLE_FRONT_HEADING And aPlain(i) = INTRO_HEADING_TEXT Then iHead = i: Exit For
    Next i
    If iHead < 0 Then
        m_LastError = "InsertForeword: the text file has no " & STYLE_FRONT_HEADING & " paragraph """ & INTRO_HEADING_TEXT & """; nothing inserted."
        GoTo PROC_FAIL
    End If
    iFirst = iHead
    Do While iFirst > 0
        If aSectionOf(iFirst - 1) <> aSectionOf(iHead) Then Exit Do
        iFirst = iFirst - 1
    Loop
    If iFirst = iHead Then
        m_LastError = "InsertForeword: the text file has no paragraph before the Introduction heading in its section (the Foreword); nothing inserted."
        GoTo PROC_FAIL
    End If

    ' the Introduction heading in the docm: it must be the first paragraph of its section
    nFront = CountLeadingFrontSections(oDoc)
    For iSection = 1 To nFront
        For Each oPara In oDoc.Sections(iSection).Range.Paragraphs
            If oPara.Style = STYLE_FRONT_HEADING Then
                If Left$(oPara.Range.Text, Len(INTRO_HEADING_TEXT)) = INTRO_HEADING_TEXT Then Set oHead = oPara: Exit For
            End If
        Next oPara
        If Not oHead Is Nothing Then Exit For
    Next iSection
    If oHead Is Nothing Then
        m_LastError = "InsertForeword: no " & STYLE_FRONT_HEADING & " paragraph """ & INTRO_HEADING_TEXT & """ in the leading front sections of " & oDoc.Name & "."
        GoTo PROC_FAIL
    End If
    If oHead.Range.Start <> oDoc.Sections(iSection).Range.Start Then
        m_LastError = "InsertForeword: something already stands before the Introduction heading in section " & iSection & " (the Foreword is there already?); nothing inserted."
        GoTo PROC_FAIL
    End If

    nLenBefore = Len(oDoc.Content.Text)
    lFirst = oHead.Range.Start
    lPos = lFirst
    For i = iFirst To iHead - 1
        lStart = lPos
        oDoc.Range(lPos, lPos).InsertAfter aPlain(i) & vbCr
        lPos = lPos + Len(aPlain(i)) + 1
        Set oPara = oDoc.Range(lStart, lStart).Paragraphs(1)
        oPara.Style = oDoc.Styles(aStyle(i))
        If aJustify(i) Then oPara.Alignment = wdAlignParagraphJustify
        If aBreak(i) Then oPara.PageBreakBefore = True
        ApplyItalicSpans oDoc, lStart, aSpans(i)
    Next i
    Set oHead = oDoc.Range(lPos, lPos).Paragraphs(1)
    If oHead.Style <> STYLE_FRONT_HEADING Or Left$(oHead.Range.Text, Len(INTRO_HEADING_TEXT)) <> INTRO_HEADING_TEXT Then
        m_LastError = "InsertForeword: the Introduction heading is not where it should be after the insert. Do not save this document."
        GoTo PROC_FAIL
    End If
    If aBreak(iHead) Then oHead.PageBreakBefore = True

    With oDoc.Range(lFirst, lPos)
        .LanguageID = LANG_ENGLISH_US
        .NoProofing = True
        .LanguageDetected = False
    End With

    nGrew = Len(oDoc.Content.Text) - nLenBefore
    If nGrew <> lPos - lFirst Then
        m_LastError = "InsertForeword: the document text grew by " & nGrew & " characters, expected " & (lPos - lFirst) & ". Do not save this document."
        GoTo PROC_FAIL
    End If
    If Not oDoc Is oPrevious Then oPrevious.Activate
    Debug.Print "InsertForeword: " & (iHead - iFirst) & " paragraph(s), " & (lPos - lFirst) & " characters inserted at the start of section " & iSection & " of " & oDoc.Name & _
        "; the Introduction heading " & IIf(aBreak(iHead), "starts a new page", "does not start a new page") & "."
    InsertForeword = iHead - iFirst
    Exit Function
PROC_ERR:
    m_LastError = "InsertForeword: " & Err.Number & " " & Err.Description
PROC_FAIL:
    On Error Resume Next
    If Not oPrevious Is Nothing Then If Not oDoc Is oPrevious Then oPrevious.Activate
    On Error GoTo 0
    Debug.Print m_LastError
    InsertForeword = -1
End Function

' Applies the spans of a span list (offsets within the paragraph that starts at lParaStart): "start-end;" = RWBFrontItalic,
' "d:start-end;" = DivineName (K-12). bDnOnly: only the divine-name spans (ApplyBackMatterDivineNames).
Private Sub ApplyItalicSpans(ByVal oDoc As Word.Document, ByVal lParaStart As Long, ByVal sSpans As String, _
                             Optional ByVal bDnOnly As Boolean = False)
    Dim vSpan As Variant
    Dim vPair As Variant
    Dim sSpan As String
    Dim sStyle As String

    For Each vSpan In Split(sSpans, ";")
        sSpan = vSpan
        If Len(sSpan) > 0 Then
            If Left$(sSpan, Len(SPAN_KIND_DN)) = SPAN_KIND_DN Then
                sSpan = Mid$(sSpan, Len(SPAN_KIND_DN) + 1)
                sStyle = STYLE_DIVINE_NAME
            Else
                sStyle = STYLE_FRONT_ITALIC
            End If
            If Not bDnOnly Or sStyle = STYLE_DIVINE_NAME Then
                vPair = Split(sSpan, "-")
                oDoc.Range(lParaStart + CLng(vPair(0)), lParaStart + CLng(vPair(1))).Style = oDoc.Styles(sStyle)
            End If
        End If
    Next vSpan
End Sub

' Gives the nFront leading sections the page setup of the Bible Index section, a New Page start, one column, no different first page,
' the vertical alignment from the text file, and no page-number footer (the footers of the first section are emptied; the later front
' sections link to it). Sets m_LastError when the Bible Index section cannot be found.
Private Sub ApplyFrontSectionLayout(ByVal oDoc As Word.Document, ByVal nFront As Long, ByRef aSectionAlign() As Long)
    Dim oHost As Word.Section
    Dim i As Long
    Dim idx As Long
    Dim nRestyled As Long

    Set oHost = FindIndexHostSection(oDoc, nFront)
    If oHost Is Nothing Then
        m_LastError = "InsertFrontMatter: no section with a " & INDEX_HOST_STYLE & " paragraph after the " & nFront & " front sections; the page setup cannot be copied."
        Exit Sub
    End If
    For i = 1 To nFront
        basSectionPageSetup.CopySectionPageSetup oHost, oDoc.Sections(i)
        With oDoc.Sections(i).PageSetup
            .SectionStart = wdSectionNewPage
            .DifferentFirstPageHeaderFooter = False
            .TextColumns.SetCount 1
            .TextColumns.LineBetween = False
            .VerticalAlignment = aSectionAlign(i - 1)
        End With
    Next i
    For idx = wdHeaderFooterPrimary To wdHeaderFooterEvenPages
        oDoc.Sections(1).Footers(idx).Range.Delete
        ' Word does not write a footer that is only an empty paragraph (it comes back as a default Footer paragraph): keep one tab, like the old
        ' first section's tab-only footer spacers.
        oDoc.Sections(1).Footers(idx).Range.InsertBefore vbTab
        For i = 2 To nFront
            oDoc.Sections(i).Footers(idx).LinkToPrevious = True
        Next i
    Next idx
    ' Emptying a footer leaves an empty paragraph in the built-in Footer style, and Word builds the first section's even header in the
    ' built-in Header style: give every story the section owns the project styles (found 2026-11-12, Tests 36, 47 and 50, FU-46).
    EnsureFrontEvenHeaderTab oDoc
    nRestyled = ApplyHeaderFooterStyles(oDoc, nFront)
    If nRestyled > 0 Then Debug.Print "InsertFrontMatter: " & nRestyled & " header/footer paragraph(s) of the front sections restyled to " & STYLE_HEADER & " / " & STYLE_FOOTER
End Sub

' The header and footer stories of the nFront leading sections, and of the section after them, use the project styles TheHeaders and TheFooters,
' never the built-in Header and Footer. The section after the front sections is the Study Bible title page with a different first page: its
' first-page footer is inherited from the front sections' chain, so Word only shows that story there. Every story that exists is restyled, linked
' or not (a linked story is edited in the section that owns it). Returns the number of paragraphs whose style changed.
Private Function ApplyHeaderFooterStyles(ByVal oDoc As Word.Document, ByVal nFront As Long) As Long
    Dim i As Long
    Dim idx As Long
    Dim nLast As Long
    Dim nChanged As Long
    Dim bOrphanOwner As Boolean

    nLast = nFront + 1
    If nLast > oDoc.Sections.Count Then nLast = oDoc.Sections.Count
    For i = 1 To nLast
        For idx = wdHeaderFooterPrimary To wdHeaderFooterEvenPages
            bOrphanOwner = (i = 1 And idx = wdHeaderFooterEvenPages)
            nChanged = nChanged + StyleStory(oDoc.Sections(i).Headers(idx), STYLE_HEADER, bOrphanOwner)
            nChanged = nChanged + StyleStory(oDoc.Sections(i).Footers(idx), STYLE_FOOTER, bOrphanOwner)
        Next idx
    Next i
    ApplyHeaderFooterStyles = nChanged
End Function

' One header or footer story: every paragraph gets sStyle when the story exists. bEvenIfAbsent also restyles a story that does not exist (Exists
' False): the first section's even-page header and footer are such orphans (the even/odd toggle is off), yet Test 84 walks StoryRanges and
' counts them, so they must carry the project styles too (FU-48, probe 2026-11-13: both were in the built-in Header / Footer style).
Private Function StyleStory(ByVal oStory As Word.HeaderFooter, ByVal sStyle As String, Optional ByVal bEvenIfAbsent As Boolean = False) As Long
    Dim oPara As Word.Paragraph

    If Not oStory.Exists And Not bEvenIfAbsent Then Exit Function
    For Each oPara In oStory.Range.Paragraphs
        If oPara.Style <> sStyle Then
            oPara.Style = sStyle
            StyleStory = StyleStory + 1
        End If
    Next oPara
End Function

' A footer story that is only an empty paragraph is not written to the file by Word and comes back on the next open as a default Footer
' paragraph (Tests 36 and 50 then fail again), so the first front section's three footers carry one tab, like the tab-only footer spacers of the
' old first section (Test 47). Returns the number of stories that were filled.
Private Function EnsureFrontFooterTab(ByVal oDoc As Word.Document) As Long
    Dim idx As Long
    Dim oRange As Word.Range

    For idx = wdHeaderFooterPrimary To wdHeaderFooterEvenPages
        Set oRange = oDoc.Sections(1).Footers(idx).Range
        If Len(Replace(oRange.Text, vbCr, "")) = 0 Then
            oRange.InsertBefore vbTab
            EnsureFrontFooterTab = EnsureFrontFooterTab + 1
        End If
    Next idx
End Function

' The first section's even-page header is an orphan story (the even/odd toggle is off) that Test 84 still counts. Like an empty footer, an
' empty header story is not written by Word and comes back as a default Header paragraph, so it carries one tab as well. Returns 1 when the
' tab was added, otherwise 0 (FU-48).
Private Function EnsureFrontEvenHeaderTab(ByVal oDoc As Word.Document) As Long
    Dim oRange As Word.Range

    Set oRange = oDoc.Sections(1).Headers(wdHeaderFooterEvenPages).Range
    If Len(Replace(oRange.Text, vbCr, "")) = 0 Then
        oRange.InsertBefore vbTab
        EnsureFrontEvenHeaderTab = 1
    End If
End Function

' One-time repair (safe to repeat) for a document whose front sections were inserted before 2026-11-12: the header and footer stories of the
' leading front sections get TheHeaders and TheFooters. Returns the number of paragraphs restyled, -1 on an error (FrontMatterLastError).
Public Function RepairFrontHeaderFooterStyles(Optional ByVal sDocName As String = "") As Long
    On Error GoTo PROC_ERR
    Dim oDoc As Word.Document
    Dim nFront As Long

    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    nFront = CountLeadingFrontSections(oDoc)
    If nFront = 0 Then
        Debug.Print "RepairFrontHeaderFooterStyles: no leading front sections in " & oDoc.Name
        Exit Function
    End If
    RepairFrontHeaderFooterStyles = EnsureFrontFooterTab(oDoc) + EnsureFrontEvenHeaderTab(oDoc)
    RepairFrontHeaderFooterStyles = RepairFrontHeaderFooterStyles + ApplyHeaderFooterStyles(oDoc, nFront)
    Debug.Print "RepairFrontHeaderFooterStyles: " & RepairFrontHeaderFooterStyles & " paragraph(s) restyled in the " & nFront & " front section(s) of " & oDoc.Name
    Exit Function
PROC_ERR:
    m_LastError = "RepairFrontHeaderFooterStyles | Err: " & Err.Number & " | " & Err.Description
    Debug.Print m_LastError
    RepairFrontHeaderFooterStyles = -1
End Function

' The first section after the nFront front sections that holds a BibleIndexEyebrow paragraph (found by style, not by number).
Private Function FindIndexHostSection(ByVal oDoc As Word.Document, ByVal nFront As Long) As Word.Section
    Dim k As Long
    Dim oPara As Word.Paragraph

    For k = nFront + 1 To oDoc.Sections.Count
        If k > nFront + MAX_FRONT_SECTIONS Then Exit For
        For Each oPara In oDoc.Sections(k).Range.Paragraphs
            If StrComp(oPara.Style.NameLocal, INDEX_HOST_STYLE, vbTextCompare) = 0 Then
                Set FindIndexHostSection = oDoc.Sections(k)
                Exit Function
            End If
        Next oPara
    Next k
End Function

' The paragraph style names and the character style name together (for the list and the read-only checks).
Private Function AllFrontMatterStyleNames() As Variant
    Dim vNames As Variant
    Dim vAll() As String
    Dim i As Long

    vNames = GetFrontMatterStyles()
    ReDim vAll(LBound(vNames) To UBound(vNames) + 1)
    For i = LBound(vNames) To UBound(vNames)
        vAll(i) = vNames(i)
    Next i
    vAll(UBound(vNames) + 1) = STYLE_FRONT_ITALIC
    AllFrontMatterStyleNames = vAll
End Function

Private Function IsBackMatterParagraphStyle(ByVal sName As String) As Boolean
    Dim vNames As Variant
    Dim i As Long

    vNames = GetBackMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If StrComp(sName, CStr(vNames(i)), vbTextCompare) = 0 Then IsBackMatterParagraphStyle = True: Exit Function
    Next i
End Function

Private Function IsFrontMatterParagraphStyle(ByVal sName As String) As Boolean
    Dim vNames As Variant
    Dim i As Long

    vNames = GetFrontMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If StrComp(sName, CStr(vNames(i)), vbTextCompare) = 0 Then IsFrontMatterParagraphStyle = True: Exit Function
    Next i
End Function

' The text without the {i}...{/i} and {dn}...{/dn} markers; aStarts/aEnds receive the 0-based [start, end) offsets of each span in the
' plain text, aIsDn whether it is a divine-name span. Spans may not nest. Soft hyphens (U+00AD) count as one character, as in Word.
Private Function StripSpanMarkers(ByVal sText As String, ByRef aStarts() As Long, ByRef aEnds() As Long, ByRef aIsDn() As Boolean, _
                                  ByRef nSpans As Long) As String
    Dim sPlain As String
    Dim lItalic As Long
    Dim lDn As Long
    Dim lOpen As Long
    Dim lClose As Long
    Dim sOpen As String
    Dim sClose As String
    Dim bDn As Boolean

    nSpans = 0
    Do
        lItalic = InStr(1, sText, MARK_ITALIC_OPEN, vbBinaryCompare)
        lDn = InStr(1, sText, MARK_DN_OPEN, vbBinaryCompare)
        If lItalic = 0 And lDn = 0 Then
            sPlain = sPlain & sText
            Exit Do
        End If
        bDn = (lDn > 0 And (lItalic = 0 Or lDn < lItalic))
        If bDn Then
            lOpen = lDn: sOpen = MARK_DN_OPEN: sClose = MARK_DN_CLOSE
        Else
            lOpen = lItalic: sOpen = MARK_ITALIC_OPEN: sClose = MARK_ITALIC_CLOSE
        End If
        lClose = InStr(lOpen + Len(sOpen), sText, sClose, vbBinaryCompare)
        If lClose = 0 Then Err.Raise vbObjectError + 1, "StripSpanMarkers", "a " & sOpen & " has no " & sClose
        If InStr(1, Mid$(sText, lOpen + Len(sOpen), lClose - lOpen - Len(sOpen)), "{", vbBinaryCompare) > 0 Then
            Err.Raise vbObjectError + 3, "StripSpanMarkers", "a marker inside " & sOpen & "..." & sClose & " (spans may not nest)"
        End If
        If nSpans >= MAX_ITALIC_SPANS Then Err.Raise vbObjectError + 2, "StripSpanMarkers", "more than " & MAX_ITALIC_SPANS & " spans in one paragraph"
        sPlain = sPlain & Left$(sText, lOpen - 1)
        aStarts(nSpans) = Len(sPlain)
        sPlain = sPlain & Mid$(sText, lOpen + Len(sOpen), lClose - lOpen - Len(sOpen))
        aEnds(nSpans) = Len(sPlain)
        aIsDn(nSpans) = bDn
        nSpans = nSpans + 1
        sText = Mid$(sText, lClose + Len(sClose))
    Loop
    StripSpanMarkers = sPlain
End Function

Private Function ReadUtf8Text(ByVal sPath As String) As String
    Dim oStream As Object

    Set oStream = CreateObject("ADODB.Stream")
    oStream.Type = 2
    oStream.Charset = "utf-8"
    oStream.Open
    oStream.LoadFromFile sPath
    ReadUtf8Text = oStream.ReadText
    oStream.Close
End Function

Private Sub ApplySpec(ByVal oDoc As Word.Document, ByVal oStyle As Word.Style)
    Dim vSpec As Variant

    vSpec = SpecFor(oStyle.NameLocal)
    ' No base style, like the other front styles (the taxonomy audit expects "").
    oStyle.BaseStyle = ""
    ' Next style BEFORE the size: setting it afterwards resets a size of 12 to Normal's 9 (probe, live run 2026-11-11).
    ' The Style OBJECT of the target document, not its name: a name is resolved in the ACTIVE document (error 5171 when another
    ' document is active, as in the COM harness).
    oStyle.NextParagraphStyle = oDoc.Styles(CStr(vSpec(6)))
    With oStyle.Font
        .Name = FRONT_FONT
        .NameAscii = FRONT_FONT
        .NameOther = FRONT_FONT
        .NameBi = FRONT_FONT
        .Size = vSpec(0)
        .Bold = vSpec(4)
        .Italic = vSpec(5)
    End With
    With oStyle.ParagraphFormat
        .Alignment = vSpec(1)
        .FirstLineIndent = 0
        .LeftIndent = 0
        .LineSpacingRule = wdLineSpaceSingle
        .SpaceBefore = vSpec(2)
        .SpaceAfter = vSpec(3)
        .PageBreakBefore = False
    End With
    oStyle.LanguageID = LANG_ENGLISH_US
    oStyle.NoProofing = True
End Sub

Private Function MatchesSpec(ByVal oStyle As Word.Style, ByVal vSpec As Variant) As Boolean
    With oStyle
        MatchesSpec = StrComp(.Font.NameAscii, FRONT_FONT, vbTextCompare) = 0 _
            And StrComp(.Font.NameOther, FRONT_FONT, vbTextCompare) = 0 _
            And StrComp(.Font.NameBi, FRONT_FONT, vbTextCompare) = 0 _
            And .Font.Size = vSpec(0) _
            And .ParagraphFormat.Alignment = vSpec(1) _
            And .ParagraphFormat.SpaceBefore = vSpec(2) _
            And .ParagraphFormat.SpaceAfter = vSpec(3) _
            And CBool(.Font.Bold) = CBool(vSpec(4)) _
            And CBool(.Font.Italic) = CBool(vSpec(5)) _
            And Not CBool(.ParagraphFormat.PageBreakBefore) _
            And Len(CStr(.BaseStyle)) = 0 _
            And .ParagraphFormat.FirstLineIndent = 0 _
            And .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
    End With
End Function

' The character style: italic, based on Default Paragraph Font, nothing else (it keeps the font of the paragraph it is used in).
Private Function MatchesItalicSpec(ByVal oStyle As Word.Style) As Boolean
    MatchesItalicSpec = CBool(oStyle.Font.Italic) And StrComp(CStr(oStyle.BaseStyle), BASE_CHARACTER_STYLE, vbTextCompare) = 0
End Function

Private Function FindStyle(ByVal oDoc As Word.Document, ByVal sName As String) As Word.Style
    On Error Resume Next
    Set FindStyle = oDoc.Styles(sName)
    On Error GoTo 0
End Function

Private Function ResolveDoc(ByVal sDocName As String) As Word.Document
    If Len(sDocName) = 0 Then
        Set ResolveDoc = ActiveDocument
    Else
        Set ResolveDoc = Documents(sDocName)
    End If
End Function

' ==========================================================================
' Test 99 (RT-24, 2026-11-12): the RWB front matter and the Study Bible are kept apart
' ==========================================================================
' Returns the number of violations (expected 0; -1 when the check itself failed). A document without front matter has none. It counts:
'   - a paragraph in a leading front section that is not in one of the six RWBFront paragraph styles (Study Bible text in the Foreword);
'   - a footnote, endnote, field, hyperlink, table, inline shape, shape or comment in a leading front section (Study Bible apparatus);
'   - an RWBFront paragraph style or the RWBFrontItalic character style used after the leading front sections (Foreword in the Study Bible).
' The export relies on exactly this split: Pass 4b and Pass 5 treat the leading RWBFront sections as the Foreword and everything after them as
' the Study Bible, and the Node export reads the front matter from the RWBFront styles alone. `ListFrontMatterSeparation` prints each hit.
Public Function CountFrontMatterSeparationViolations(Optional ByVal sDocName As String = "") As Long
    On Error GoTo PROC_ERR
    CountFrontMatterSeparationViolations = SeparationViolations(ResolveDoc(sDocName), False)
    Exit Function
PROC_ERR:
    m_LastError = "CountFrontMatterSeparationViolations: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    CountFrontMatterSeparationViolations = -1
End Function

' Read-only: prints every violation CountFrontMatterSeparationViolations counts.
Public Sub ListFrontMatterSeparation(Optional ByVal sDocName As String = "")
    Debug.Print "ListFrontMatterSeparation: " & SeparationViolations(ResolveDoc(sDocName), True) & " violation(s)"
End Sub

Private Function SeparationViolations(ByVal oDoc As Word.Document, ByVal bList As Boolean) As Long
    Dim nFront As Long

    nFront = CountLeadingFrontSections(oDoc)
    SeparationViolations = FrontSectionViolations(oDoc, nFront, bList) + ForeignFrontStyleViolations(oDoc, nFront, bList)
End Function

' Study Bible content inside the leading front sections: a paragraph outside the six styles, or any note, field, link, table, shape or comment.
Private Function FrontSectionViolations(ByVal oDoc As Word.Document, ByVal nFront As Long, ByVal bList As Boolean) As Long
    Dim vKinds As Variant
    Dim oRng As Word.Range
    Dim oPara As Word.Paragraph
    Dim i As Long
    Dim k As Long
    Dim nFound As Long
    Dim nHits As Long

    vKinds = Array("Footnotes", "Endnotes", "Fields", "Hyperlinks", "Tables", "InlineShapes", "ShapeRange", "Comments")
    For i = 1 To nFront
        Set oRng = oDoc.Sections(i).Range
        For Each oPara In oRng.Paragraphs
            If Not IsFrontMatterParagraphStyle(oPara.Style.NameLocal) Then
                nHits = nHits + 1
                If bList Then Debug.Print "front section " & i & " | paragraph in style " & oPara.Style.NameLocal & " | " & Left$(oPara.Range.Text, 40)
            End If
        Next oPara
        For k = LBound(vKinds) To UBound(vKinds)
            nFound = CLng(CallByName(CallByName(oRng, CStr(vKinds(k)), VbGet), "Count", VbGet))
            If nFound > 0 Then
                nHits = nHits + nFound
                If bList Then Debug.Print "front section " & i & " | " & nFound & " x " & vKinds(k)
            End If
        Next k
    Next i
    FrontSectionViolations = nHits
End Function

' Foreword styles used after the leading front sections. Find on the style is fast; walking the paragraphs of the whole docm is not.
Private Function ForeignFrontStyleViolations(ByVal oDoc As Word.Document, ByVal nFront As Long, ByVal bList As Boolean) As Long
    Dim vNames As Variant
    Dim oStyle As Word.Style
    Dim oRng As Word.Range
    Dim lFrom As Long
    Dim i As Long
    Dim nHits As Long
    Dim nGuard As Long

    If nFront >= oDoc.Sections.Count Then Exit Function
    lFrom = 0
    If nFront > 0 Then lFrom = oDoc.Sections(nFront + 1).Range.Start
    vNames = AllFrontMatterStyleNames()
    For i = LBound(vNames) To UBound(vNames)
        Set oStyle = FindStyle(oDoc, CStr(vNames(i)))
        If Not oStyle Is Nothing Then
            Set oRng = oDoc.Range(lFrom, oDoc.Content.End)
            With oRng.Find
                .ClearFormatting
                .Text = ""
                .Style = oStyle
                .Format = True
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
                nGuard = 0
                Do While .Execute And nGuard < MAX_FOREIGN_HITS
                    nGuard = nGuard + 1
                    If Not IsAllowedBackItalic(CStr(vNames(i)), oRng) Then
                        nHits = nHits + 1
                        If bList Then Debug.Print "after the front sections | style " & vNames(i) & " at " & oRng.Start & " | " & Left$(oRng.Text, 40)
                    End If
                    oRng.Collapse wdCollapseEnd
                Loop
            End With
        End If
    Next i
    ForeignFrontStyleViolations = nHits
End Function

' RT-142 (owner decision L-4, 2026-12-01): the back matter uses the front italic character style for its italics, so a run of
' RWBFrontItalic inside a RWBBackHeading or RWBBackBody paragraph is allowed after the front sections; every other use still counts.
Private Function IsAllowedBackItalic(ByVal sStyle As String, ByVal oRng As Word.Range) As Boolean
    If StrComp(sStyle, STYLE_FRONT_ITALIC, vbTextCompare) <> 0 Then Exit Function
    IsAllowedBackItalic = IsBackMatterParagraphStyle(oRng.Paragraphs(1).Style.NameLocal)
End Function

' ==========================================================================
' Test 105 (RT-142, owner 2026-12-01): the back matter equals its approved text file
' ==========================================================================
' Returns the number of mismatches (expected 0; -1 when the check itself failed) between the document's back matter and the text file
' (default: frontmatter/rwb-back-matter.txt in the folder of the document, the file InsertBackMatter inserted). It counts:
'   - each paragraph whose style, text (optional hyphens included) or italic spans (RWBFrontItalic) differ from the file's paragraph at
'     the same position, and each paragraph that only one side has;
'   - another paragraph inside the back-matter section (its empty BodyText carrier at the end excepted), and a back-matter paragraph
'     outside that section;
'   - the section not directly after the section of the last verse (Rev 22:21);
'   - its primary header not the text of the first back heading, or linked to the previous section (decision L-2).
' A document without back matter misses every paragraph of the file. `ListBackMatterMismatches` prints each mismatch.
' The document name comes first, as in the other hygiene functions, so run-counts.vbs can run it on a copy.
Public Function CountBackMatterMismatches(Optional ByVal sDocName As String = "", Optional ByVal sTextFile As String = "") As Long
    On Error GoTo PROC_ERR
    CountBackMatterMismatches = BackMatterMismatches(ResolveDoc(sDocName), sTextFile, False)
    Exit Function
PROC_ERR:
    m_LastError = "CountBackMatterMismatches: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    CountBackMatterMismatches = -1
End Function

' Read-only: prints every mismatch CountBackMatterMismatches counts.
Public Sub ListBackMatterMismatches(Optional ByVal sDocName As String = "", Optional ByVal sTextFile As String = "")
    On Error GoTo PROC_ERR
    Debug.Print "ListBackMatterMismatches: " & BackMatterMismatches(ResolveDoc(sDocName), sTextFile, True) & " mismatch(es)"
    Exit Sub
PROC_ERR:
    Debug.Print "ListBackMatterMismatches: " & Err.Number & " " & Err.Description
End Sub

' K-12 (2026-12-06): gives the divine-name spans ({dn}...{/dn}) of the back-matter text file the character style DivineName in the
' document. Checks first that every back-matter paragraph has the file's style and text (optional hyphens included) and refuses, changing
' nothing, when one differs. Spans that already carry DivineName are left as they are. Returns the number of spans styled now (0 on a
' second run), -1 = refused or failed (FrontMatterLastError). Run CountBackMatterMismatches (Test 105) afterwards: expected 0.
Public Function ApplyBackMatterDivineNames(Optional ByVal sDocName As String = "", Optional ByVal sTextFile As String = "") As Long
    Dim oDoc As Word.Document
    Dim aSectionAlign() As Long
    Dim aStyle() As String
    Dim aPlain() As String
    Dim aSpans() As String
    Dim aSectionOf() As Long
    Dim aJustify() As Boolean
    Dim aBreak() As Boolean
    Dim nParas As Long
    Dim nSections As Long
    Dim oFirst As Word.Range
    Dim oPara As Word.Paragraph
    Dim colBack As Collection
    Dim sText As String
    Dim nAt As Long
    Dim nStyled As Long
    Dim nLenBefore As Long

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    If FindStyle(oDoc, STYLE_DIVINE_NAME) Is Nothing Then m_LastError = "ApplyBackMatterDivineNames: the style " & STYLE_DIVINE_NAME & " is missing.": GoTo PROC_FAIL
    If oDoc.TrackRevisions Then m_LastError = "ApplyBackMatterDivineNames: Track Changes is on; nothing changed.": GoTo PROC_FAIL
    If Len(sTextFile) = 0 Then sTextFile = oDoc.Path & Application.PathSeparator & BACK_TEXT_FOLDER & Application.PathSeparator & BACK_TEXT_FILE
    If Not ParseFrontText(sTextFile, aSectionAlign, aStyle, aPlain, aSpans, aSectionOf, aJustify, aBreak, nParas, nSections, True) Then GoTo PROC_FAIL
    Set oFirst = FirstBackMatterRange(oDoc)
    If oFirst Is Nothing Then m_LastError = "ApplyBackMatterDivineNames: the document has no back matter.": GoTo PROC_FAIL

    ' 1. every back-matter paragraph must be the file's paragraph (style and text); nothing is changed otherwise
    Set colBack = New Collection
    For Each oPara In oFirst.Sections(1).Range.Paragraphs
        If IsBackMatterParagraphStyle(oPara.Style.NameLocal) Then colBack.Add oPara
    Next oPara
    If colBack.Count <> nParas Then
        m_LastError = "ApplyBackMatterDivineNames: the document has " & colBack.Count & " back-matter paragraph(s), the file " & nParas & "; nothing changed."
        GoTo PROC_FAIL
    End If
    For nAt = 0 To nParas - 1
        Set oPara = colBack(nAt + 1)
        sText = oPara.Range.Text
        If Right$(sText, 1) = vbCr Then sText = Left$(sText, Len(sText) - 1)
        If StrComp(oPara.Style.NameLocal, aStyle(nAt), vbTextCompare) <> 0 Or StrComp(sText, aPlain(nAt), vbBinaryCompare) <> 0 Then
            m_LastError = "ApplyBackMatterDivineNames: paragraph " & (nAt + 1) & " differs from the file (style or text); nothing changed. " & _
                          "Run ListBackMatterMismatches."
            GoTo PROC_FAIL
        End If
    Next nAt

    ' 2. the divine-name spans
    nLenBefore = Len(oDoc.Content.Text)
    For nAt = 0 To nParas - 1
        Set oPara = colBack(nAt + 1)
        nStyled = nStyled + CountSpansToStyle(oDoc, oPara.Range.Start, aSpans(nAt))
        ApplyItalicSpans oDoc, oPara.Range.Start, aSpans(nAt), True
    Next nAt
    If Len(oDoc.Content.Text) <> nLenBefore Then
        m_LastError = "ApplyBackMatterDivineNames: the document text length changed (" & nLenBefore & " -> " & Len(oDoc.Content.Text) & "). Do not save."
        GoTo PROC_FAIL
    End If
    Debug.Print "ApplyBackMatterDivineNames: " & nStyled & " divine-name span(s) styled now; text length unchanged (" & nLenBefore & ")."
    ApplyBackMatterDivineNames = nStyled
    Exit Function
PROC_ERR:
    m_LastError = "ApplyBackMatterDivineNames: " & Err.Number & " " & Err.Description
PROC_FAIL:
    Debug.Print m_LastError
    ApplyBackMatterDivineNames = -1
End Function

' The divine-name spans ("d:start-end;") of a span list that do not yet carry DivineName.
Private Function CountSpansToStyle(ByVal oDoc As Word.Document, ByVal lParaStart As Long, ByVal sSpans As String) As Long
    Dim vSpan As Variant
    Dim vPair As Variant
    Dim sSpan As String
    Dim sHas As String

    For Each vSpan In Split(sSpans, ";")
        sSpan = vSpan
        If Left$(sSpan, Len(SPAN_KIND_DN)) = SPAN_KIND_DN Then
            vPair = Split(Mid$(sSpan, Len(SPAN_KIND_DN) + 1), "-")
            sHas = ""
            On Error Resume Next
            sHas = oDoc.Range(lParaStart + CLng(vPair(0)), lParaStart + CLng(vPair(1))).CharacterStyle.NameLocal
            On Error GoTo 0
            If sHas <> STYLE_DIVINE_NAME Then CountSpansToStyle = CountSpansToStyle + 1
        End If
    Next vSpan
End Function

Private Function BackMatterMismatches(ByVal oDoc As Word.Document, ByVal sTextFile As String, ByVal bList As Boolean) As Long
    Dim aSectionAlign() As Long
    Dim aStyle() As String
    Dim aPlain() As String
    Dim aSpans() As String
    Dim aSectionOf() As Long
    Dim aJustify() As Boolean
    Dim aBreak() As Boolean
    Dim nParas As Long
    Dim nSections As Long
    Dim nInside As Long
    Dim oFirst As Word.Range
    Dim oBack As Word.Section

    If Len(sTextFile) = 0 Then sTextFile = oDoc.Path & Application.PathSeparator & BACK_TEXT_FOLDER & Application.PathSeparator & BACK_TEXT_FILE
    If Not ParseFrontText(sTextFile, aSectionAlign, aStyle, aPlain, aSpans, aSectionOf, aJustify, aBreak, nParas, nSections, True) Then
        Err.Raise vbObjectError + 513, "BackMatterMismatches", m_LastError
    End If
    Set oFirst = FirstBackMatterRange(oDoc)
    If oFirst Is Nothing Then
        If bList Then Debug.Print "no back matter in " & oDoc.Name & ": all " & nParas & " paragraph(s) of " & sTextFile & " are missing"
        BackMatterMismatches = nParas
        Exit Function
    End If
    Set oBack = oFirst.Sections(1)
    BackMatterMismatches = BackParagraphMismatches(oBack, aStyle, aPlain, aSpans, nParas, nInside, bList) _
        + BackPlacementMismatches(oDoc, oBack, FirstBackHeadingText(aStyle, aPlain, nParas), nInside, bList)
End Function

' The paragraphs of the back-matter section against the file, position by position; nInside returns the back-matter paragraphs found there.
Private Function BackParagraphMismatches(ByVal oBack As Word.Section, ByRef aStyle() As String, ByRef aPlain() As String, _
        ByRef aSpans() As String, ByVal nParas As Long, ByRef nInside As Long, ByVal bList As Boolean) As Long
    Dim oPara As Word.Paragraph
    Dim sName As String
    Dim sText As String
    Dim nHits As Long
    Dim nAt As Long

    For Each oPara In oBack.Range.Paragraphs
        sName = oPara.Style.NameLocal
        sText = oPara.Range.Text
        If Right$(sText, 1) = vbCr Then sText = Left$(sText, Len(sText) - 1)
        If IsBackMatterParagraphStyle(sName) Then
            nAt = nInside
            nInside = nInside + 1
            If nAt >= nParas Then
                nHits = nHits + 1
                If bList Then Debug.Print "paragraph " & (nAt + 1) & " is not in the text file | " & sName & " | " & Left$(sText, 40)
            Else
                nHits = nHits + OneBackParagraphMismatches(oPara, sName, sText, aStyle(nAt), aPlain(nAt), aSpans(nAt), nAt + 1, bList)
            End If
        ElseIf Not IsBackCarrier(oPara, sName, sText) Then
            nHits = nHits + 1
            If bList Then Debug.Print "a paragraph in style " & sName & " inside the back-matter section | " & Left$(sText, 40)
        End If
    Next oPara
    If nInside < nParas Then
        nHits = nHits + (nParas - nInside)
        If bList Then Debug.Print (nParas - nInside) & " paragraph(s) of the text file are missing, from paragraph " & (nInside + 1)
    End If
    BackParagraphMismatches = nHits
End Function

' Style, text and character spans (italic, divine name) of one paragraph (each difference counts once).
Private Function OneBackParagraphMismatches(ByVal oPara As Word.Paragraph, ByVal sName As String, ByVal sText As String, _
        ByVal sWantStyle As String, ByVal sWantText As String, ByVal sWantSpans As String, ByVal nNumber As Long, ByVal bList As Boolean) As Long
    Dim sSpans As String
    Dim nHits As Long

    If StrComp(sName, sWantStyle, vbTextCompare) <> 0 Then
        nHits = nHits + 1
        If bList Then Debug.Print "paragraph " & nNumber & " | style " & sName & ", the file has " & sWantStyle
    End If
    If StrComp(sText, sWantText, vbBinaryCompare) <> 0 Then
        nHits = nHits + 1
        If bList Then Debug.Print "paragraph " & nNumber & " | text differs | docm: " & Left$(sText, 60) & " | file: " & Left$(sWantText, 60)
    End If
    sSpans = SpansOf(oPara)
    If sSpans <> sWantSpans Then
        nHits = nHits + 1
        If bList Then Debug.Print "paragraph " & nNumber & " | spans (italic, d: divine name) " & sSpans & ", the file has " & sWantSpans
    End If
    OneBackParagraphMismatches = nHits
End Function

' The empty BodyText paragraph whose mark is the section break that ends the back-matter section (InsertBackMatter makes it).
Private Function IsBackCarrier(ByVal oPara As Word.Paragraph, ByVal sName As String, ByVal sText As String) As Boolean
    If StrComp(sName, BACK_CARRIER_STYLE, vbTextCompare) <> 0 Then Exit Function
    IsBackCarrier = (Len(Replace(sText, Chr$(12), "")) = 0)
End Function

' The character spans of a paragraph in the form ParseFrontText gives: the RWBFrontItalic spans as "start-end;", then the DivineName
' spans as "d:start-end;" (offsets within the paragraph).
Private Function SpansOf(ByVal oPara As Word.Paragraph) As String
    SpansOf = StyleSpansOf(oPara, STYLE_FRONT_ITALIC, "")
    If Not FindStyle(oPara.Range.Document, STYLE_DIVINE_NAME) Is Nothing Then SpansOf = SpansOf & StyleSpansOf(oPara, STYLE_DIVINE_NAME, SPAN_KIND_DN)
End Function

' The spans of one character style in a paragraph as prefix + start-end; (offsets within the paragraph).
Private Function StyleSpansOf(ByVal oPara As Word.Paragraph, ByVal sStyle As String, ByVal sPrefix As String) As String
    Dim oRng As Word.Range
    Dim lStart As Long
    Dim lEnd As Long
    Dim sOut As String
    Dim nGuard As Long

    lStart = oPara.Range.Start
    lEnd = oPara.Range.End
    Set oRng = oPara.Range.Duplicate
    With oRng.Find
        .ClearFormatting
        .Text = ""
        .Style = oPara.Range.Document.Styles(sStyle)
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute And nGuard < MAX_ITALIC_SPANS
            If oRng.Start >= lEnd Then Exit Do
            sOut = sOut & sPrefix & (oRng.Start - lStart) & "-" & (IIf(oRng.End > lEnd, lEnd, oRng.End) - lStart) & ";"
            nGuard = nGuard + 1
            oRng.SetRange oRng.End, lEnd
        Loop
    End With
    StyleSpansOf = sOut
End Function

' Where the section is, its header, and back-matter paragraphs outside it.
Private Function BackPlacementMismatches(ByVal oDoc As Word.Document, ByVal oBack As Word.Section, ByVal sHeading As String, _
        ByVal nInside As Long, ByVal bList As Boolean) As Long
    Dim oLast As Word.Section
    Dim sHeader As String
    Dim nAll As Long
    Dim nHits As Long

    Set oLast = LastBookSection(oDoc)
    If oLast Is Nothing Then
        nHits = nHits + 1
        If bList Then Debug.Print "the section of the last verse (" & LAST_BOOK_HEADING & ") was not found"
    ElseIf oBack.index <> oLast.index + 1 Then
        nHits = nHits + 1
        If bList Then Debug.Print "the back matter is section " & oBack.index & ", expected " & (oLast.index + 1) & " (directly after the last verse)"
    End If
    With oBack.Headers(wdHeaderFooterPrimary)
        sHeader = .Range.Text
        If Right$(sHeader, 1) = vbCr Then sHeader = Left$(sHeader, Len(sHeader) - 1)
        If .LinkToPrevious Or StrComp(sHeader, sHeading, vbBinaryCompare) <> 0 Then
            nHits = nHits + 1
            If bList Then Debug.Print "the header is """ & sHeader & """ (linked " & .LinkToPrevious & "), expected """ & sHeading & """ not linked"
        End If
    End With
    nAll = CountBackMatterParagraphs(oDoc)
    If nAll <> nInside Then
        nHits = nHits + Abs(nAll - nInside)
        If bList Then Debug.Print (nAll - nInside) & " back-matter paragraph(s) outside the back-matter section"
    End If
    BackPlacementMismatches = nHits
End Function

' The text of the first RWBBackHeading paragraph of the file (it is the section's running header).
Private Function FirstBackHeadingText(ByRef aStyle() As String, ByRef aPlain() As String, ByVal nParas As Long) As String
    Dim i As Long
    For i = 0 To nParas - 1
        If aStyle(i) = STYLE_BACK_HEADING Then FirstBackHeadingText = aPlain(i): Exit Function
    Next i
End Function

' The first range in a back-matter paragraph style, or Nothing. Find on a paragraph style can return several paragraphs in one hit.
Private Function FirstBackMatterRange(ByVal oDoc As Word.Document) As Word.Range
    Dim vNames As Variant
    Dim oRng As Word.Range
    Dim i As Long

    vNames = GetBackMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If Not FindStyle(oDoc, CStr(vNames(i))) Is Nothing Then
            Set oRng = oDoc.Content
            With oRng.Find
                .ClearFormatting
                .Text = ""
                .Style = oDoc.Styles(CStr(vNames(i)))
                .Format = True
                .Forward = True
                .Wrap = wdFindStop
                If .Execute Then
                    If FirstBackMatterRange Is Nothing Then
                        Set FirstBackMatterRange = oRng.Duplicate
                    ElseIf oRng.Start < FirstBackMatterRange.Start Then
                        Set FirstBackMatterRange = oRng.Duplicate
                    End If
                End If
            End With
        End If
    Next i
End Function

' The paragraphs in a back-matter style in the whole document (each Find hit counts its paragraphs).
Private Function CountBackMatterParagraphs(ByVal oDoc As Word.Document) As Long
    Dim vNames As Variant
    Dim oRng As Word.Range
    Dim i As Long
    Dim nGuard As Long

    vNames = GetBackMatterStyles()
    For i = LBound(vNames) To UBound(vNames)
        If Not FindStyle(oDoc, CStr(vNames(i))) Is Nothing Then
            Set oRng = oDoc.Content
            nGuard = 0
            With oRng.Find
                .ClearFormatting
                .Text = ""
                .Style = oDoc.Styles(CStr(vNames(i)))
                .Format = True
                .Forward = True
                .Wrap = wdFindStop
                Do While .Execute And nGuard < MAX_FOREIGN_HITS
                    CountBackMatterParagraphs = CountBackMatterParagraphs + oRng.Paragraphs.Count
                    nGuard = nGuard + 1
                    oRng.Collapse wdCollapseEnd
                Loop
            End With
        End If
    Next i
End Function
