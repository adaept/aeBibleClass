VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeTestsStylesClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

' Classification: QA / test (RUN_THE_TESTS). Not used by runtime ribbon navigation.
'
' aeTestsStylesClass - the style family of the aeBibleClass tests (R1217-19 MP-3b batch 5, 2026-12-31): Tests 5, 7, 8, 44 to 46, 48,
' 49, 72, 75 to 78, 81, 85, 86, 89, 92 and 93, moved from aeBibleClass.cls unchanged in what they count and in the files they
' write. aeBibleClass makes one instance; its DispatchTest calls them and its CheckApprovedStylesReady (before the suite) calls
' Tests 77 and 78; a First-hit hint and a function error go to aeTestStateClass. Tests 44, 46 and 89 are also typed in the
' Immediate window (?AuditNonPaletteStyleColors True) through the delegate stubs of basStyleInspector, which make an instance
' of this class.

Private m_sharedState As aeTestStateClass   ' the First-hit hint and the function error (aeBibleClass shares its own: UseState)
Private m_wojProblemList As String          ' Test 110: every problem of the last run, one per line (WordsOfJesusProblemList)

Private Const THEME_COLOR_NONE As Long = -1          ' wdThemeColorNone (Test 44)
Private Const BOOK_LINK_STYLE As String = "BookHyperlink"   ' Test 46: the style, font and size every such run carries
Private Const BOOK_LINK_FONT As String = "Carlito"
Private Const BOOK_LINK_SIZE As Single = 9
Private Const BOOK_LINK_SNIPPET As Long = 40         ' Test 46: characters of an anomaly's text
Private Const NEIGHBOR_SNIPPET_LENGTH As Long = 40   ' Tests 92/93: characters of the paragraph before and after a hit

' Test 44: how many styles fell in each bucket (AuditNonPaletteStyleColors, ClassifyStyleColor).
Private Type ColorTally
    total As Long
    autoN As Long
    paletteN As Long
    themeN As Long
    anomalyN As Long
    skippedN As Long
    biSkippedN As Long
End Type
' Test 110 (FU-190): the Words of Jesus red letters against the quotation marks.
Private Const WOJ_STYLE As String = "Words of Jesus"
Private Const WOJ_EMPHASIS_STYLE As String = "EmphasisRed"   ' red too; the export writes it as Words of Jesus
Private Const WOJ_VERSE_STYLE As String = "VerseText"
Private Const WOJ_RED As String = "r"
Private Const WOJ_BLACK As String = "b"
Private Const WOJ_SPEECH_BOOKS As String = "|MATTHEW|MARK|LUKE|JOHN|ACTS|1 CORINTHIANS|2 CORINTHIANS|REVELATION|"
Private Const WOJ_NEUTRAL_PLAIN As String = " 0123456789,.;:!?"   ' with tab, paragraph mark, footnote mark, no-break space
Private Const WOJ_CLOSE_AFTER As String = ".,;:!?"   ' a closing single mark after one of these (or a dash) ends a quotation
Private Const WOJ_SNIPPET As Long = 40
Private Const WOJ_RUN_LIMIT As Long = 20000      ' red runs (2,225 in the 1.1.1 OSIS)
Private Const WOJ_BOOK_LIMIT As Long = 200       ' Heading 1 paragraphs (66 books)
Private Const WOJ_LIMIT_ERROR As Long = 514      ' Err.Raise vbObjectError + this: more red runs than WOJ_RUN_LIMIT
Private Const QUOTE_DOUBLE_OPEN As Long = 8220
Private Const QUOTE_DOUBLE_CLOSE As Long = 8221
Private Const QUOTE_SINGLE_OPEN As Long = 8216
Private Const QUOTE_SINGLE_CLOSE As Long = 8217
Private Const DASH_EM As Long = 8212
Private Const NO_BREAK_SPACE As Long = 160
Private Const NARROW_NO_BREAK_SPACE As Long = 8239   ' U+202F: the space after every verse number in the docm
Private Const FOOTNOTE_MARK_CHAR As Long = 2      ' the character a footnote reference has in Range.Text
Private Const WORD_OPTIONAL_HYPHEN As Long = 31    ' Word's soft hyphen in Range.Text (John 16:12 "can-not": unstyled, invisible)
Private Const SOFT_HYPHEN As Long = 173            ' U+00AD

' Test 110: what is known at the end of the last red paragraph, and the count of problems.
Private Type WojSpeech
    lastKind As String      ' WOJ_RED or WOJ_BLACK: the last segment that was not neutral
    lastText As String
    depth As Long           ' open quotation marks of the speech
    paraEnd As Long         ' the end of the last paragraph checked (-1 before the first)
    book As String
    lastBook As String
    problems As Long
End Type

' Tests 5, 75 to 78: one more violation, its line for the Immediate list and (if no hint yet) the First-hit hint ("" = none).
Private Sub NoteStyleViolation(ByRef violations As Long, ByRef violationList As String, ByVal listLine As String, _
        ByVal hint As String)
    violations = violations + 1
    violationList = violationList & "  - " & listLine & vbCrLf
    If hint <> "" Then
        If m_sharedState.TestHint = "" Then m_sharedState.TestHint = hint
    End If
End Sub

' Tests 5, 45, 75 to 78: the offending list to the Immediate window; silent when there is none.
Private Sub PrintStyleViolations(ByVal procName As String, ByVal violations As Long, ByVal violationList As String)
    If violations > 0 Then
        Debug.Print procName & ": " & violations & " violation(s) -"
        Debug.Print violationList;
    End If
End Sub

' Tests 5, 75 to 78: the approved style at styleIndex, or Nothing when it is not in the document. With skipResetOnLoad the style
' Word re-applies its defaults to on every load is Nothing too: it cannot be checked (see IsWordResetOnLoadStyle, Tests 77/78).
Private Function ApprovedStyleAt(ByVal approved As Variant, ByVal styleIndex As Long, ByVal skipResetOnLoad As Boolean) _
        As Word.Style
    If skipResetOnLoad Then
        If IsWordResetOnLoadStyle(CStr(approved(styleIndex))) Then Exit Function
    End If
    Set ApprovedStyleAt = FindStyle(ActiveDocument, CStr(approved(styleIndex)))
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
Public Function CountApprovedStylesInGallery() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim styleIndex As Long
    Dim oStyle As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    For styleIndex = LBound(approved) To UBound(approved)
        Set oStyle = ApprovedStyleAt(approved, styleIndex, False)
        If Not oStyle Is Nothing Then
            If oStyle.QuickStyle Then NoteStyleViolation violations, violationList, oStyle.NameLocal, ""
        End If
    Next styleIndex
    PrintStyleViolations "CountApprovedStylesInGallery", violations, violationList
    CountApprovedStylesInGallery = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountApprovedStylesInGallery | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountApprovedStylesInGallery"
    CountApprovedStylesInGallery = -1
    Resume PROC_EXIT
End Function

' Test 7: a space before a digit in the "Chapter Verse marker" style. It stops at the first match and selects it in Word, so it
' returns 0 or 1 (as it always did: its loop left at the first match, before any second Find).
Public Function CountStyleWithSpaceAndNumber() As Long
    On Error GoTo PROC_ERR
    Dim rng As Word.Range
    Dim StyleName As String

    StyleName = "Chapter Verse marker"
    Set rng = ActiveDocument.Content
    rng.Find.ClearFormatting
    rng.Find.Style = StyleName
    With rng.Find
        .Text = " [0-9]"
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .MatchWildcards = True
    End With
    If rng.Find.Execute Then
        rng.Select
        CountStyleWithSpaceAndNumber = 1
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountStyleWithSpaceAndNumber | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountStyleWithSpaceAndNumber"
    Resume PROC_EXIT
End Function

' Test 8: a digit before a space in the "Verse marker" style.
Public Function CountStyleWithNumberAndSpace() As Long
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
        If Count Mod 50 = 0 Then DoEvents  ' Keep UI responsive every 50 updates
    Loop
    CountStyleWithNumberAndSpace = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountStyleWithNumberAndSpace | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountStyleWithNumberAndSpace"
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
'                 anomaly. Many Word built-ins (Heading 4-9, Caption,
'                 Quote, etc.) carry theme colours by default.
'   4. Anomaly  - none of the above. The actual editorial concern: a
'                 hand-typed off-palette RGB value. Return-value
'                 contribution.
'   5. Skipped  - Table or List style (Font.Color not meaningful),
'                 Font.Color read errored, or built-in style when
'                 IncludeBuiltIn is False.
'
' Return value = Anomaly Count only (the editorial-discipline assertion).
' Theme-colour Count is informational and addressed by a separate audit
' / hide-sweep workflow on built-ins.
'
' Color display Note: when Font.Color is outside [0, 0xFFFFFF], the value
' is a sentinel or theme reference, not a real RGB. The output flags this
' explicitly rather than pretending the low bits are RGB triplet.
'
' Optional IncludeBuiltIn (default False): skip Word built-in styles
' (Heading 4-9, Caption, Quote, Mention, etc.). Most built-ins carry
' theme colours unmanaged by editorial; their Theme-bucket noise drowns
' out the custom-style signal. Pass True for a one-off diagnostic that
' covers everything.
'
' Usage from Immediate:
'   ?AuditNonPaletteStyleColors           ' custom + linked only (typical)
'   ?AuditNonPaletteStyleColors True      ' include built-ins too
'
' Public so the Immediate-window stub in basStyleInspector can delegate
' in. No error handler, as before: an error stops it.
'=========================================================================
Public Function AuditNonPaletteStyleColors( _
        Optional ByVal IncludeBuiltIn As Boolean = False) As Long
    Dim oStyle As Word.Style
    Dim tally As ColorTally

    Debug.Print "AuditNonPaletteStyleColors: classifying Font.Color across all styles" & _
                IIf(IncludeBuiltIn, " (including built-ins)", " (custom + linked only)") & "..."
    Debug.Print "Tier 1=Automatic OK; Tier 2=Palette OK; Theme=banned-but-built-in; Anomaly=hand-typed off-palette."
    For Each oStyle In ActiveDocument.Styles
        ClassifyStyleColor oStyle, IncludeBuiltIn, tally
    Next oStyle
    Debug.Print "---"
    Debug.Print "AuditNonPaletteStyleColors summary: " & tally.total & " styles classified."
    Debug.Print "  Tier 1 - Automatic (default text):    " & tally.autoN
    Debug.Print "  Tier 2 - Palette (deliberate colour): " & tally.paletteN
    Debug.Print "  Theme  (Office theme colour, banned): " & tally.themeN
    Debug.Print "  Anomaly (hand-typed off-palette):     " & tally.anomalyN & " <- return value"
    Debug.Print "  Skipped (Table/List/error):           " & tally.skippedN
    Debug.Print "  BuiltIn skipped:                      " & tally.biSkippedN
    AuditNonPaletteStyleColors = tally.anomalyN
End Function

' Test 44: one style into its bucket. Table and List styles, built-ins (unless IncludeBuiltIn) and a style whose Font.Color
' cannot be read are skipped.
Private Sub ClassifyStyleColor(ByVal oStyle As Word.Style, ByVal IncludeBuiltIn As Boolean, ByRef tally As ColorTally)
    Dim styleType As Long
    Dim isBuiltIn As Boolean
    Dim fontColor As Long
    Dim themeIdx As Long
    Dim okTheme As Boolean

    styleType = oStyle.Type
    If styleType = wdStyleTypeTable Or styleType = wdStyleTypeList Then
        tally.skippedN = tally.skippedN + 1
        Exit Sub
    End If
    isBuiltIn = StyleIsBuiltIn(oStyle)
    If isBuiltIn And Not IncludeBuiltIn Then
        tally.biSkippedN = tally.biSkippedN + 1
        Exit Sub
    End If
    themeIdx = THEME_COLOR_NONE
    okTheme = TryThemeColor(oStyle, themeIdx)
    If Not TryFontColor(oStyle, fontColor) Then
        tally.skippedN = tally.skippedN + 1
        Exit Sub
    End If
    tally.total = tally.total + 1
    If okTheme And themeIdx <> THEME_COLOR_NONE Then
        tally.themeN = tally.themeN + 1
        Debug.Print StyleColorLine("THEME    ", oStyle, styleType, isBuiltIn) & _
                    "  ObjectThemeColor=" & themeIdx & "  Font.Color=" & fontColor & "  InUse=" & oStyle.InUse
    ElseIf fontColor = wdColorAutomatic Then
        tally.autoN = tally.autoN + 1
    ElseIf Len(NameFromColor(fontColor)) > 0 Then
        tally.paletteN = tally.paletteN + 1
    Else
        tally.anomalyN = tally.anomalyN + 1
        Debug.Print StyleColorLine("ANOMALY  ", oStyle, styleType, isBuiltIn) & _
                    "  Font.Color=" & fontColor & ColorDisplay(fontColor) & "  InUse=" & oStyle.InUse
    End If
End Sub

' Test 44: the start of a THEME or ANOMALY line of the Immediate window.
Private Function StyleColorLine(ByVal lineKind As String, ByVal oStyle As Word.Style, ByVal styleType As Long, _
        ByVal isBuiltIn As Boolean) As String
    StyleColorLine = "  " & lineKind & "style=[" & oStyle.NameLocal & "]" & _
                     "  type=[" & StyleTypeName(styleType) & "]" & "  builtin=" & isBuiltIn
End Function

' Test 44: Style.BuiltIn, False when it cannot be read (was an On Error Resume Next).
Private Function StyleIsBuiltIn(ByVal oStyle As Word.Style) As Boolean
    On Error GoTo NOT_READ
    StyleIsBuiltIn = oStyle.BuiltIn
NOT_READ:
End Function

' Test 44: Font.Color into fontColor; False (and fontColor 0) when it cannot be read.
Private Function TryFontColor(ByVal oStyle As Word.Style, ByRef fontColor As Long) As Boolean
    On Error GoTo NOT_READ
    fontColor = 0
    fontColor = oStyle.Font.Color
    TryFontColor = True
NOT_READ:
End Function

' Test 44: the theme colour into themeIdx (left as it is when it cannot be read). Theme colour lives on
' Font.TextColor.ObjectThemeColor in Word's modern object model. The direct Font.ObjectThemeColor is not a member.
Private Function TryThemeColor(ByVal oStyle As Word.Style, ByRef themeIdx As Long) As Boolean
    On Error GoTo NOT_READ
    themeIdx = oStyle.Font.TextColor.ObjectThemeColor
    TryThemeColor = True
NOT_READ:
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
Public Function CountUnapprovedVisibleStyles() As Long
    On Error GoTo PROC_ERR
    Dim approvedDict As Object
    Dim oStyle As Word.Style
    Dim styleType As Long
    Dim violations As Long
    Dim violationList As String

    Set approvedDict = ApprovedStyleSet()
    For Each oStyle In ActiveDocument.Styles
        styleType = oStyle.Type
        If styleType <> wdStyleTypeTable And styleType <> wdStyleTypeList Then
            If Not approvedDict.Exists(oStyle.NameLocal) Then
                If Not IsProperlyHidden(oStyle) Then NoteStyleViolation violations, violationList, oStyle.NameLocal, ""
            End If
        End If
    Next oStyle
    PrintStyleViolations "CountUnapprovedVisibleStyles", violations, violationList
    CountUnapprovedVisibleStyles = violations

PROC_EXIT:
    Set approvedDict = Nothing
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountUnapprovedVisibleStyles | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountUnapprovedVisibleStyles"
    CountUnapprovedVisibleStyles = -1
    Resume PROC_EXIT
End Function

' Test 45: the approved style names, case-insensitive.
Private Function ApprovedStyleSet() As Object
    Dim approved As Variant
    Dim styleIndex As Long
    approved = GetApprovedStyles()
    Set ApprovedStyleSet = CreateObject("Scripting.Dictionary")
    ApprovedStyleSet.CompareMode = 1 ' TextCompare
    For styleIndex = LBound(approved) To UBound(approved)
        If Not ApprovedStyleSet.Exists(CStr(approved(styleIndex))) Then
            ApprovedStyleSet.Add CStr(approved(styleIndex)), True
        End If
    Next styleIndex
End Function

' Test 45: "properly hidden" - Priority 99, not in the gallery, not re-surfaced when used.
Private Function IsProperlyHidden(ByVal oStyle As Word.Style) As Boolean
    IsProperlyHidden = (oStyle.Priority = 99) And (oStyle.QuickStyle = False) And (oStyle.UnhideWhenUsed = False)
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
' No error handler, as before: an error stops it.
'=========================================================================
Public Function AuditBookHyperlinkStyling() As Long
    Dim oDoc       As Word.Document
    Dim story      As Word.Range
    Dim probe      As Word.Range
    Dim expected   As Long
    Dim anomalies  As Long
    Dim total      As Long
    Dim mismatch   As String

    Set oDoc = ActiveDocument
    expected = ColorFromName("DarkBlue")
    Debug.Print "AuditBookHyperlinkStyling: scanning all stories for """ & _
                BOOK_LINK_STYLE & """-styled runs; expecting font=" & BOOK_LINK_FONT & _
                " " & BOOK_LINK_SIZE & "pt + color=" & expected & " " & LongToHex(expected) & _
                " + underline single..."
    For Each story In oDoc.StoryRanges
        Set probe = story.Duplicate
        With probe.Find
            .ClearFormatting
            .Text = ""
            .Style = oDoc.Styles(BOOK_LINK_STYLE)
            .Forward = True
            .Wrap = wdFindStop
            .Format = True
            .MatchWildcards = False
        End With
        Do While probe.Find.Execute
            total = total + 1
            mismatch = BookLinkMismatch(probe, expected)
            If Len(mismatch) > 0 Then
                anomalies = anomalies + 1
                PrintBookLinkAnomaly story, probe, mismatch
            End If
            probe.Collapse wdCollapseEnd
        Loop
    Next story
    Debug.Print "AuditBookHyperlinkStyling: " & total & " " & BOOK_LINK_STYLE & _
                "-styled run(s) checked, " & anomalies & " anomaly/anomalies."
    AuditBookHyperlinkStyling = anomalies
End Function

' Test 46: every property of the run that differs from BookHyperlink's, "" when none does.
Private Function BookLinkMismatch(ByVal probe As Word.Range, ByVal expected As Long) As String
    Dim runColor   As Long
    Dim runUL      As Long
    Dim runFont    As String
    Dim runSize    As Single
    Dim mismatch   As String
    runColor = probe.Font.Color
    runUL = probe.Font.Underline
    runFont = probe.Font.Name
    runSize = probe.Font.Size
    If runFont <> BOOK_LINK_FONT Then mismatch = mismatch & " font=[" & runFont & "]"
    If runSize <> BOOK_LINK_SIZE Then mismatch = mismatch & " size=" & runSize
    If runColor <> expected Then mismatch = mismatch & " color=" & runColor & " " & LongToHex(runColor)
    If runUL <> wdUnderlineSingle Then mismatch = mismatch & " underline=" & runUL
    BookLinkMismatch = mismatch
End Function

' Test 46: one ANOMALY line with its story, page and text.
Private Sub PrintBookLinkAnomaly(ByVal story As Word.Range, ByVal probe As Word.Range, ByVal mismatch As String)
    Dim snip As String
    Dim pageNum As Long
    pageNum = PageNumberOf(probe)
    snip = probe.Text
    If Len(snip) > BOOK_LINK_SNIPPET Then snip = Left$(snip, BOOK_LINK_SNIPPET) & " ..."
    snip = Replace(Replace(snip, vbCr, " | "), vbLf, " | ")
    Debug.Print "  ANOMALY " & "StoryType=" & story.StoryType & _
                "  page=" & pageNum & _
                "  mismatch:" & mismatch & _
                "  text=[" & snip & "]"
End Sub

' Test 48: the styles whose font is Liberation Sans Narrow.
Public Function AuditLiberationSansNarrowStyleDetails() As Long
    On Error GoTo PROC_ERR
    Dim oStyle As Word.Style
    Dim logBuffer As String
    Dim fName As String, fSize As Variant
    Dim styleCount As Long

    logBuffer = "=== Liberation Sans Narrow Style Definitions ===" & vbCrLf
    For Each oStyle In ActiveDocument.Styles
        ' Read fresh for every style (2026-12-26): a failed read used to leave the previous style's font name in fName, and the
        ' old On Error GoTo 0 at the loop end switched PROC_ERR off for the whole function. "" or Empty when a read fails.
        fName = FontNameOf(oStyle)
        fSize = FontSizeOf(oStyle)
        If fName = "Liberation Sans Narrow" Then
            styleCount = styleCount + 1
            logBuffer = logBuffer & _
                "- Style: '" & oStyle.NameLocal & "' | Type: " & StyleKindName(oStyle.Type) & _
                " | Font Size: " & fSize & vbCrLf
        End If
    Next oStyle
    AuditLiberationSansNarrowStyleDetails = styleCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.AuditLiberationSansNarrowStyleDetails | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "AuditLiberationSansNarrowStyleDetails"
    Resume PROC_EXIT
End Function

' Test 48: Paragraph, Character, Table, List or Other.
Private Function StyleKindName(ByVal styleType As Long) As String
    Select Case styleType
        Case wdStyleTypeParagraph: StyleKindName = "Paragraph"
        Case wdStyleTypeCharacter: StyleKindName = "Character"
        Case wdStyleTypeTable: StyleKindName = "Table"
        Case wdStyleTypeList: StyleKindName = "List"
        Case Else: StyleKindName = "Other"
    End Select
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
Public Function CountAuditStyles_ToFile() As Long
    On Error GoTo PROC_ERR
    Dim paraCount As Long
    Dim keyCount As Long
    Dim styleDict As Object

    Set styleDict = CreateObject("Scripting.Dictionary")
    paraCount = CountParagraphStyles(styleDict)
    keyCount = WriteStyleDistribution(styleDict, paraCount)
    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = keyCount & " styles - see rpt\Style Usage Distribution.txt"
    CountAuditStyles_ToFile = keyCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountAuditStyles_ToFile | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountAuditStyles_ToFile"
    Resume PROC_EXIT
End Function

' Test 49: the paragraphs of every story, counted per style into styleDict; returns all paragraphs.
Private Function CountParagraphStyles(ByVal styleDict As Object) As Long
    Dim rng As Word.Range
    Dim para As Word.Paragraph
    Dim paraStyle As String
    Dim paraCount As Long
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
    CountParagraphStyles = paraCount
End Function

' Test 49: rpt\Style Usage Distribution.txt; returns the number of styles.
Private Function WriteStyleDistribution(ByVal styleDict As Object, ByVal paraCount As Long) As Long
    Dim fso As Object, outFile As Object, outputPath As String
    Dim key As Variant
    Dim keyCount As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    outputPath = fso.GetParentFolderName(ActiveDocument.FullName) & "\rpt\Style Usage Distribution.txt"
    Set outFile = fso.CreateTextFile(outputPath, True)
    outFile.WriteLine "=== Style Usage Distribution ==="
    For Each key In styleDict.Keys
        keyCount = keyCount + 1
        outFile.WriteLine key & ": " & styleDict(key)
    Next key
    outFile.WriteLine "Total paragraphs (all styles): " & paraCount
    outFile.Close
    Set outFile = Nothing
    Set fso = Nothing
    WriteStyleDistribution = keyCount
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
Public Function CountStyleParagraphsNotAligned( _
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
                If m_sharedState.TestHint = "" Then
                    m_sharedState.TestHint = "Page " & oPara.Range.Information(wdActiveEndAdjustedPageNumber) _
                        & ": " & Left(oPara.Range.Text, 60)
                End If
            End If
        End If
    Next oPara

    CountStyleParagraphsNotAligned = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountStyleParagraphsNotAligned | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountStyleParagraphsNotAligned"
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
' First violation populates TestHint for FAIL-report visibility.
'=========================================================================
Public Function CountApprovedStylesWithListParagraphRisk() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim styleIndex As Long
    Dim oStyle As Word.Style
    Dim violations As Long
    Dim violationList As String
    Dim linkedStyles As Object

    Set linkedStyles = ListLinkedStyleNames()
    approved = GetApprovedStyles()
    For styleIndex = LBound(approved) To UBound(approved)
        Set oStyle = ApprovedStyleAt(approved, styleIndex, False)
        If Not oStyle Is Nothing Then
            If oStyle.Type = wdStyleTypeParagraph Then NoteListParagraphRisk oStyle, linkedStyles, violations, violationList
        End If
    Next styleIndex
    PrintStyleViolations "CountApprovedStylesWithListParagraphRisk", violations, violationList
    CountApprovedStylesWithListParagraphRisk = violations

PROC_EXIT:
    Set linkedStyles = Nothing
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountApprovedStylesWithListParagraphRisk | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountApprovedStylesWithListParagraphRisk"
    CountApprovedStylesWithListParagraphRisk = -1
    Resume PROC_EXIT
End Function

' Test 75: the two violations one paragraph style can have - a BaseStyle, and a ListTemplate level linked to it.
Private Sub NoteListParagraphRisk(ByVal oStyle As Word.Style, ByVal linkedStyles As Object, ByRef violations As Long, _
        ByRef violationList As String)
    Dim baseStr As String
    Dim violationText As String
    baseStr = StyleBaseName(oStyle)
    If Len(baseStr) > 0 Then
        violationText = oStyle.NameLocal & " : BaseStyle='" & baseStr & "'"
        NoteStyleViolation violations, violationList, violationText, violationText
    End If
    If linkedStyles.Exists(oStyle.NameLocal) Then
        violationText = oStyle.NameLocal & " : linked from a ListTemplate level"
        NoteStyleViolation violations, violationList, violationText, violationText
    End If
End Sub

' Test 75: a dictionary of style names referenced by any list level's
' LinkedStyle, across all of ActiveDocument.ListTemplates. This is the
' read-side equivalent of asking "does any list template attach to this
' style?" - the write-side API Style.LinkToListTemplate cannot be read
' back directly.
Private Function ListLinkedStyleNames() As Object
    Dim lt As Word.ListTemplate
    Dim lvl As Word.ListLevel
    Dim lsName As String
    Set ListLinkedStyleNames = CreateObject("Scripting.Dictionary")
    ListLinkedStyleNames.CompareMode = 1 ' TextCompare
    For Each lt In ActiveDocument.ListTemplates
        For Each lvl In lt.ListLevels
            lsName = LinkedStyleOf(lvl)
            If Len(lsName) > 0 Then
                If Not ListLinkedStyleNames.Exists(lsName) Then ListLinkedStyleNames.Add lsName, True
            End If
        Next lvl
    Next lt
End Function

' Test 75: ListLevel.LinkedStyle, "" when it cannot be read (was an On Error Resume Next).
Private Function LinkedStyleOf(ByVal lvl As Word.ListLevel) As String
    On Error GoTo NOT_READ
    LinkedStyleOf = lvl.LinkedStyle
NOT_READ:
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
' First violation populates TestHint.
'=========================================================================
Public Function CountApprovedStylesWithAutoUpdateOn() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim styleIndex As Long
    Dim oStyle As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    For styleIndex = LBound(approved) To UBound(approved)
        Set oStyle = ApprovedStyleAt(approved, styleIndex, False)
        If Not oStyle Is Nothing Then
            If oStyle.Type = wdStyleTypeParagraph Then
                If oStyle.AutomaticallyUpdate Then NoteStyleViolation violations, violationList, oStyle.NameLocal, _
                    oStyle.NameLocal & " : AutomaticallyUpdate=True"
            End If
        End If
    Next styleIndex
    PrintStyleViolations "CountApprovedStylesWithAutoUpdateOn", violations, violationList
    CountApprovedStylesWithAutoUpdateOn = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountApprovedStylesWithAutoUpdateOn | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountApprovedStylesWithAutoUpdateOn"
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
' First violation populates TestHint.
'=========================================================================
Public Function CountApprovedStylesWithUnhideWhenUsedOn() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim styleIndex As Long
    Dim oStyle As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    For styleIndex = LBound(approved) To UBound(approved)
        ' Word re-applies its defaults to one style on every load, so it cannot be checked (see IsWordResetOnLoadStyle).
        Set oStyle = ApprovedStyleAt(approved, styleIndex, True)
        If Not oStyle Is Nothing Then
            If oStyle.UnhideWhenUsed Then NoteStyleViolation violations, violationList, oStyle.NameLocal, _
                oStyle.NameLocal & " : UnhideWhenUsed=True - run WordEditingConfig, save, re-run"
        End If
    Next styleIndex
    PrintStyleViolations "CountApprovedStylesWithUnhideWhenUsedOn", violations, violationList
    CountApprovedStylesWithUnhideWhenUsedOn = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountApprovedStylesWithUnhideWhenUsedOn | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountApprovedStylesWithUnhideWhenUsedOn"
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
' First violation populates TestHint.
'=========================================================================
Public Function CountApprovedStylesWithWrongPriority() As Long
    On Error GoTo PROC_ERR
    Dim approved As Variant
    Dim styleIndex As Long
    Dim expectedPriority As Long
    Dim oStyle As Word.Style
    Dim violations As Long
    Dim violationList As String

    approved = GetApprovedStyles()
    For styleIndex = LBound(approved) To UBound(approved)
        expectedPriority = styleIndex - LBound(approved) + 1
        ' Word re-applies its defaults to one style on every load, so it cannot be checked (see IsWordResetOnLoadStyle).
        Set oStyle = ApprovedStyleAt(approved, styleIndex, True)
        If Not oStyle Is Nothing Then
            If oStyle.Priority <> expectedPriority Then NoteStyleViolation violations, violationList, _
                oStyle.NameLocal & " : expected Priority=" & expectedPriority & " got " & oStyle.Priority, _
                oStyle.NameLocal & " : Priority " & oStyle.Priority & " (expected " & expectedPriority & _
                ") - run WordEditingConfig, save, re-run"
        End If
    Next styleIndex
    PrintStyleViolations "CountApprovedStylesWithWrongPriority", violations, violationList
    CountApprovedStylesWithWrongPriority = violations

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountApprovedStylesWithWrongPriority | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountApprovedStylesWithWrongPriority"
    CountApprovedStylesWithWrongPriority = -1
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
Public Function CountAuditCharacterStyles_ToFile() As Long
    On Error GoTo PROC_ERR
    Dim oStyle As Word.Style
    Dim charStyleNames As Variant
    Dim styleIndex As Long
    Dim absent As Long
    Dim line As String
    Dim fso As Object, outFile As Object, outputPath As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    outputPath = fso.GetParentFolderName(ActiveDocument.FullName) & "\rpt\Character Style Usage.txt"
    Set outFile = fso.CreateTextFile(outputPath, True)
    outFile.WriteLine "=== Approved Character Style Presence ==="
    charStyleNames = GetApprovedStylesByType(wdStyleTypeCharacter)
    For styleIndex = LBound(charStyleNames) To UBound(charStyleNames)
        Set oStyle = ActiveDocument.Styles(charStyleNames(styleIndex))
        If CharStylePresent(oStyle) Then
            line = oStyle.NameLocal & ": present"
        Else
            line = oStyle.NameLocal & ": ABSENT"
            absent = absent + 1
            If m_sharedState.TestHint = "" Then m_sharedState.TestHint = "first absent: " & oStyle.NameLocal
        End If
        outFile.WriteLine line
    Next styleIndex
    outFile.WriteLine "Total absent: " & absent
    outFile.Close
    Set outFile = Nothing
    Set fso = Nothing
    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = absent & " absent - see rpt\Character Style Usage.txt"
    CountAuditCharacterStyles_ToFile = absent

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountAuditCharacterStyles_ToFile | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountAuditCharacterStyles_ToFile"
    Resume PROC_EXIT
End Function

' Test 81: one bounded Find for a run in the style (its own Find, not shared: Word keeps Find options between calls).
Private Function CharStylePresent(ByVal oStyle As Word.Style) As Boolean
    Dim findRng As Word.Range
    Set findRng = ActiveDocument.Content
    With findRng.Find
        .ClearFormatting
        .Style = oStyle
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        CharStylePresent = .Execute
    End With
End Function

'=========================================================================
' CountBuiltInHyperlinkStyleRuns  (Public; wired at slot 89)
' Counts every run anywhere in the document still styled with Word's
' built-in "Hyperlink" character style, regardless of whether it still
' carries an active (clickable) Hyperlink object. Walks all StoryRanges
' and Finds runs by character style "Hyperlink", same technique as
' LockBookHyperlinks' step 1 (basTEST_aeBibleTools.bas) and this module's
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
'
' Public so the Immediate-window stub in basStyleInspector can
' delegate in: ?CountBuiltInHyperlinkStyleRuns resolves via the stub.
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
'
' The walk and the file are StyleParagraphsToFile's, shared with Test 93
' (R1217-19 MP-3b batch 5: the two bodies were the same line for line).
'=========================================================================
Public Function CountPlainTextStyleParagraphs() As Long
    On Error GoTo PROC_ERR
    Const TARGET_STYLE As String = "Plain Text"
    Dim Count As Long

    Count = StyleParagraphsToFile(TARGET_STYLE, "PlainTextStyleParagraphs.txt")
    m_sharedState.TestHint = Count & " paragraph(s) styled """ & TARGET_STYLE & _
                 """ - first occurrence now selected in Word; see also " & _
                 "rpt\PlainTextStyleParagraphs.txt"
    CountPlainTextStyleParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountPlainTextStyleParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountPlainTextStyleParagraphs"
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
Public Function CountNormalStyleParagraphs() As Long
    On Error GoTo PROC_ERR
    Const TARGET_STYLE As String = "Normal"
    Dim Count As Long

    Count = StyleParagraphsToFile(TARGET_STYLE, "NormalStyleParagraphs.txt")
    m_sharedState.TestHint = Count & " paragraph(s) styled """ & TARGET_STYLE & _
                 """ - first occurrence now selected in Word. Run " & _
                 "ReplaceNormalWithBodyText (basFixDocxRoutines.bas) to fix, then re-run " & _
                 "RUN_THE_TESTS(93); see also rpt\NormalStyleParagraphs.txt"
    CountNormalStyleParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountNormalStyleParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountNormalStyleParagraphs"
    Resume PROC_EXIT
End Function

' Tests 92/93: every paragraph of the document in targetStyle, one row each in rpt\<fileName>; the first is selected in Word.
' Returns how many. No handler: an error goes to the calling test's PROC_ERR, as it did when this was its own body.
Private Function StyleParagraphsToFile(ByVal targetStyle As String, ByVal fileName As String) As Long
    Dim para As Word.Paragraph
    Dim Count As Long
    Dim idx As Long
    Dim oStream As Object
    Dim paraTotal As Long

    Set oStream = OpenStyleParagraphsFile(fileName)
    paraTotal = ActiveDocument.Paragraphs.Count
    For Each para In ActiveDocument.Paragraphs
        idx = idx + 1
        If para.Style.NameLocal = targetStyle Then
            Count = Count + 1
            oStream.WriteLine para.Range.Information(wdActiveEndPageNumber) & _
                              vbTab & idx & vbTab & CharCodes(para.Range.Text) & _
                              vbTab & NeighborCells(idx - 1, idx > 1) & _
                              vbTab & NeighborCells(idx + 1, idx < paraTotal)
            If Count = 1 Then para.Range.Select
        End If
    Next para
    oStream.Close
    StyleParagraphsToFile = Count
End Function

' Tests 92/93: rpt\<fileName> (the folder made when missing), ANSI, with its header row.
Private Function OpenStyleParagraphsFile(ByVal fileName As String) As Object
    Dim folderPath As String
    Dim oFSO As Object
    folderPath = ActiveDocument.Path & "\rpt"
    If Dir(folderPath, vbDirectory) = "" Then MkDir folderPath
    ' FSO.CreateTextFile, not "Open For Output" - avoids Err 55 ("File
    ' already open") when a previous run leaked a handle or another
    ' reader (WSL/editor/sync agent) holds an advisory share.
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set OpenStyleParagraphsFile = oFSO.CreateTextFile(folderPath & "\" & fileName, True, False)
    OpenStyleParagraphsFile.WriteLine "page" & vbTab & "paragraph_idx" & vbTab & "char_codes" & _
                      vbTab & "prev_style" & vbTab & "prev_snippet" & _
                      vbTab & "next_style" & vbTab & "next_snippet"
End Function

' Tests 92/93: the character codes of txt, comma-separated.
Private Function CharCodes(ByVal txt As String) As String
    Dim ch As Long
    For ch = 1 To Len(txt)
        If CharCodes <> "" Then CharCodes = CharCodes & ","
        CharCodes = CharCodes & AscW(Mid$(txt, ch, 1))
    Next ch
End Function

' Tests 92/93: "style<Tab>snippet" of paragraph neighborIdx, or "<Tab>" when there is none (first or last paragraph).
Private Function NeighborCells(ByVal neighborIdx As Long, ByVal hasNeighbor As Boolean) As String
    Dim neighborStyle As String
    Dim snippet As String
    If hasNeighbor Then
        neighborStyle = ActiveDocument.Paragraphs(neighborIdx).Style.NameLocal
        snippet = Left$(ActiveDocument.Paragraphs(neighborIdx).Range.Text, NEIGHBOR_SNIPPET_LENGTH)
        snippet = Replace(Replace(Replace(snippet, vbCr, " "), vbLf, " "), vbTab, " ")
        snippet = RTrim$(snippet)
    End If
    NeighborCells = neighborStyle & vbTab & AnsiSafe(snippet)
End Function

' Private helper for AuditNonPaletteStyleColors. Format Font.Color
' for readable output. When value is outside the [0, 0xFFFFFF] RGB
' range it is a sentinel or theme reference, not a real colour -
' label it as such rather than byte-decomposing the low bits.
Private Function ColorDisplay(ByVal fontColor As Long) As String
    If fontColor >= 0 And fontColor <= &HFFFFFF Then
        ColorDisplay = " " & LongToHex(fontColor)
    Else
        ColorDisplay = " (sentinel/theme-encoded)"
    End If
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
' Test 110 (FU-190, owner 2027-01-01): the Words of Jesus (WoJ) red letters line up with the quotation marks. The red runs
' (character styles "Words of Jesus" and "EmphasisRed") of the VerseText paragraphs are joined across gaps of spaces,
' punctuation, verse numbers and footnote marks; then every change between red and black text is checked:
'   enters    black -> red inside a verse must follow an opening mark (or the red text starts with one);
'   leaves    red -> black must follow a closing mark or a dash (or the black text starts with one);
'   starts    a verse that starts red without an opening mark must continue a speech still open (quotation depth > 0);
'   open      a speech left open at the end of a verse must go on red in the next verse;
'   book      red text only in Matthew, Mark, Luke, John, Acts, 1 and 2 Corinthians and Revelation.
' The depth counts the opening marks and the closing marks of the red text (a closing single mark only after
' punctuation: "kings' houses" is an apostrophe); a verse that continues a speech may open again with a double mark.
' Found by the owner at Matt 19:1 ("the" in red), during the KDP release; the scan of the 1.1.1 docx found Matt 6:10
' (twice) and 1 Tim 5:18 as well, and John 8:58 (its closing mark is missing from the text). Each problem goes to the
' Immediate window; the first is the hint (page, book and the words).
'=========================================================================
Public Function CountWordsOfJesusQuoteMismatches() As Long
    Dim redStarts() As Long
    Dim redEnds() As Long
    Dim redCount As Long
    Dim bookStarts() As Long
    Dim bookNames() As String
    Dim bookCount As Long
    Dim speech As WojSpeech
    On Error GoTo PROC_ERR
    m_wojProblemList = ""
    CollectRedRuns redStarts, redEnds, redCount
    CollectBookHeadings bookStarts, bookNames, bookCount
    speech.lastKind = WOJ_BLACK
    speech.paraEnd = -1
    CheckAllWojParagraphs redStarts, redEnds, redCount, bookStarts, bookNames, bookCount, speech
    Debug.Print "CountWordsOfJesusQuoteMismatches: " & redCount & " red runs, " & speech.problems & " problem(s)"
    CountWordsOfJesusQuoteMismatches = speech.problems
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsStylesClass.CountWordsOfJesusQuoteMismatches | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountWordsOfJesusQuoteMismatches"
    CountWordsOfJesusQuoteMismatches = -1
    Resume PROC_EXIT
End Function

' Test 110: the problems of the last run, one per line (rule: page, book: words); the same lines as the Immediate window.
Public Property Get WordsOfJesusProblemList() As String
    WordsOfJesusProblemList = m_wojProblemList
End Property

' Test 110: each VerseText paragraph that holds red runs, in document order, with the runs inside it.
Private Sub CheckAllWojParagraphs(ByRef redStarts() As Long, ByRef redEnds() As Long, ByVal redCount As Long, _
        ByRef bookStarts() As Long, ByRef bookNames() As String, ByVal bookCount As Long, ByRef speech As WojSpeech)
    Dim runIndex As Long
    Dim lastRun As Long
    Dim bookIndex As Long
    Dim paraRng As Word.Range
    runIndex = 1
    Do While runIndex <= redCount
        Set paraRng = ActiveDocument.Range(redStarts(runIndex), redStarts(runIndex)).Paragraphs(1).Range
        lastRun = runIndex
        Do While lastRun < redCount
            If redStarts(lastRun + 1) >= paraRng.End Then Exit Do
            lastRun = lastRun + 1
        Loop
        If paraRng.Paragraphs(1).Style = WOJ_VERSE_STYLE Then
            Do While bookIndex < bookCount
                If bookStarts(bookIndex + 1) > paraRng.Start Then Exit Do
                bookIndex = bookIndex + 1
            Loop
            If bookIndex > 0 Then speech.book = bookNames(bookIndex)
            CheckWojParagraph paraRng, redStarts, redEnds, runIndex, lastRun, speech
        End If
        runIndex = lastRun + 1
        If redEnds(lastRun) > paraRng.End Then   ' a run across the paragraph mark: its rest belongs to the next paragraph
            redStarts(lastRun) = paraRng.End
            runIndex = lastRun
        End If
    Loop
    If WojSpeechOpen(speech) Then NoteWojProblem speech, Nothing, "open", speech.lastText
End Sub

' Test 110: the last red text of a verse leaves a speech open (quotation depth > 0, no closing mark at its end).
Private Function WojSpeechOpen(ByRef speech As WojSpeech) As Boolean
    If speech.lastKind <> WOJ_RED Or speech.depth = 0 Then Exit Function
    WojSpeechOpen = Not HasWojMark(Right$(WojTrim(speech.lastText), 2), WojClosingMarks())
End Function

' Test 110: a VerseText paragraph with words between two positions (a heading between two verses of a speech is not one).
Private Function WojGapHasVerse(ByVal fromPos As Long, ByVal toPos As Long) As Boolean
    Dim gapPara As Word.Paragraph
    If fromPos < 0 Then   ' the first paragraph of the run: nothing before it
        WojGapHasVerse = True
        Exit Function
    End If
    If toPos <= fromPos Then Exit Function
    For Each gapPara In ActiveDocument.Range(fromPos, toPos).Paragraphs
        If gapPara.Style = WOJ_VERSE_STYLE And Not IsWojNeutral(gapPara.Range.Text) Then
            WojGapHasVerse = True
            Exit Function
        End If
    Next gapPara
End Function

' Test 110: one paragraph. A speech left open before it goes on only in the paragraph right after; then its segments.
Private Sub CheckWojParagraph(ByVal paraRng As Word.Range, ByRef redStarts() As Long, ByRef redEnds() As Long, _
        ByVal firstRun As Long, ByVal lastRun As Long, ByRef speech As WojSpeech)
    Dim paraText As String
    Dim segKinds() As String
    Dim segTexts() As String
    Dim segCount As Long
    If speech.book <> speech.lastBook Or WojGapHasVerse(speech.paraEnd, paraRng.Start) Then
        If WojSpeechOpen(speech) Then NoteWojProblem speech, Nothing, "open", speech.lastText
        speech.lastKind = WOJ_BLACK
        speech.depth = 0
    End If
    paraText = paraRng.Text
    BuildWojSegments paraRng.Start, paraText, redStarts, redEnds, firstRun, lastRun, segKinds, segTexts, segCount
    CheckWojSegments paraRng, segKinds, segTexts, segCount, speech
    speech.paraEnd = paraRng.End
    speech.lastBook = speech.book
End Sub

' Test 110: the paragraph as black and red segments, without the neutral ones (spaces, punctuation, verse numbers, marks).
Private Sub BuildWojSegments(ByVal wojParaStart As Long, ByVal paraText As String, ByRef redStarts() As Long, _
        ByRef redEnds() As Long, ByVal firstRun As Long, ByVal lastRun As Long, ByRef segKinds() As String, _
        ByRef segTexts() As String, ByRef segCount As Long)
    Dim runIndex As Long
    Dim atPos As Long
    Dim runEnd As Long
    ReDim segKinds(1 To (lastRun - firstRun + 1) * 2 + 1)
    ReDim segTexts(1 To (lastRun - firstRun + 1) * 2 + 1)
    atPos = wojParaStart
    For runIndex = firstRun To lastRun
        AddWojSegment WOJ_BLACK, Mid$(paraText, atPos - wojParaStart + 1, redStarts(runIndex) - atPos), segKinds, segTexts, segCount
        runEnd = redEnds(runIndex)
        If runEnd > wojParaStart + Len(paraText) Then runEnd = wojParaStart + Len(paraText)
        AddWojSegment WOJ_RED, Mid$(paraText, redStarts(runIndex) - wojParaStart + 1, runEnd - redStarts(runIndex)), _
            segKinds, segTexts, segCount
        atPos = runEnd
    Next runIndex
    AddWojSegment WOJ_BLACK, Mid$(paraText, atPos - wojParaStart + 1), segKinds, segTexts, segCount
End Sub

' Test 110: a segment is added unless it is neutral; two of the same kind in a row are one.
Private Sub AddWojSegment(ByVal segKind As String, ByVal segText As String, ByRef segKinds() As String, _
        ByRef segTexts() As String, ByRef segCount As Long)
    If IsWojNeutral(segText) Then Exit Sub
    If segCount > 0 Then
        If segKinds(segCount) = segKind Then
            segTexts(segCount) = segTexts(segCount) & segText
            Exit Sub
        End If
    End If
    segCount = segCount + 1
    segKinds(segCount) = segKind
    segTexts(segCount) = segText
End Sub

' Test 110: the rules at each change between black and red (see the function header).
Private Sub CheckWojSegments(ByVal paraRng As Word.Range, ByRef segKinds() As String, ByRef segTexts() As String, _
        ByVal segCount As Long, ByRef speech As WojSpeech)
    Dim segIndex As Long
    Dim atStart As Boolean
    For segIndex = 1 To segCount
        atStart = (segIndex = 1)
        If segKinds(segIndex) = WOJ_RED Then
            CheckWojRedSegment paraRng, segTexts(segIndex), atStart, speech
        ElseIf speech.lastKind = WOJ_RED Then
            CheckWojLeave paraRng, segTexts(segIndex), atStart, speech
        End If
        speech.lastKind = segKinds(segIndex)
        speech.lastText = segTexts(segIndex)
    Next segIndex
End Sub

' Test 110: a red segment: its book, how it is entered, and the quotation depth after it.
Private Sub CheckWojRedSegment(ByVal paraRng As Word.Range, ByVal segText As String, ByVal atStart As Boolean, _
        ByRef speech As WojSpeech)
    Dim opens As Boolean
    Dim baseDepth As Long
    If InStr(1, WOJ_SPEECH_BOOKS, "|" & UCase$(speech.book) & "|", vbBinaryCompare) = 0 Then
        NoteWojProblem speech, paraRng, "book", segText
    End If
    opens = HasWojMark(Left$(WojTrim(segText), 2), WojOpeningMarks())
    If speech.lastKind = WOJ_BLACK And Not atStart And Not opens Then
        If Not HasWojMark(Right$(WojTrim(speech.lastText), 1), WojOpeningMarks()) Then
            NoteWojProblem speech, paraRng, "enters", segText
        End If
    End If
    If atStart And Not opens And (speech.lastKind = WOJ_BLACK Or speech.depth = 0) Then
        NoteWojProblem speech, paraRng, "starts", segText
    End If
    If speech.lastKind = WOJ_RED Or Not opens Then baseDepth = speech.depth
    speech.depth = WojDepthAfter(baseDepth, segText, atStart And speech.lastKind = WOJ_RED)
End Sub

' Test 110: red -> black must follow a closing mark or a dash; a verse that starts black leaves only an open speech.
Private Sub CheckWojLeave(ByVal paraRng As Word.Range, ByVal segText As String, ByVal atStart As Boolean, _
        ByRef speech As WojSpeech)
    Dim closes As Boolean
    closes = HasWojMark(Right$(WojTrim(speech.lastText), 2), WojClosingMarks()) _
        Or HasWojMark(Left$(WojTrim(segText), 1), WojClosingMarks())
    If Not closes And (Not atStart Or speech.depth > 0) Then NoteWojProblem speech, paraRng, "leaves", speech.lastText
    If closes Then speech.depth = 0
End Sub

' Test 110: the quotation depth after a red text. A closing single mark counts only after punctuation (else an
' apostrophe); a continued speech may open its verse again with a double mark without going deeper.
Private Function WojDepthAfter(ByVal startDepth As Long, ByVal segText As String, ByVal continued As Boolean) As Long
    Dim trimmed As String
    Dim charIndex As Long
    Dim depthNow As Long
    depthNow = startDepth
    trimmed = WojTrim(segText)
    For charIndex = 1 To Len(trimmed)   ' character codes, not "=": the class compares text by locale (Option Compare Text)
        Select Case AscW(Mid$(trimmed, charIndex, 1))
        Case QUOTE_SINGLE_OPEN
            depthNow = depthNow + 1
        Case QUOTE_DOUBLE_OPEN
            If Not (charIndex = 1 And continued And depthNow >= 1) Then depthNow = depthNow + 1
        Case QUOTE_DOUBLE_CLOSE
            If depthNow > 0 Then depthNow = depthNow - 1
        Case QUOTE_SINGLE_CLOSE
            If charIndex > 1 Then
                If InStr(1, WOJ_CLOSE_AFTER & ChrW(DASH_EM), Mid$(trimmed, charIndex - 1, 1), vbBinaryCompare) > 0 Then
                    If depthNow > 0 Then depthNow = depthNow - 1
                End If
            End If
        End Select
    Next charIndex
    WojDepthAfter = depthNow
End Function

' Test 110: one problem to the Immediate window; the first is the hint.
Private Sub NoteWojProblem(ByRef speech As WojSpeech, ByVal paraRng As Word.Range, ByVal ruleName As String, _
        ByVal segText As String)
    Dim hintPlace As String
    speech.problems = speech.problems + 1
    If paraRng Is Nothing Then   ' an open speech: reported at the verse where it was left open
        Set paraRng = ActiveDocument.Range(speech.paraEnd - 1, speech.paraEnd - 1)
        hintPlace = speech.lastBook
    Else
        hintPlace = speech.book
    End If
    hintPlace = "page " & paraRng.Information(wdActiveEndAdjustedPageNumber) & ", " & hintPlace
    Debug.Print "  Test 110 " & ruleName & ": " & hintPlace & ": " & Left$(WojTrim(segText), WOJ_SNIPPET)
    m_wojProblemList = m_wojProblemList & ruleName & ": " & hintPlace & ": " & Left$(WojTrim(segText), WOJ_SNIPPET) & vbLf
    If m_sharedState.TestHint = "" Then
        m_sharedState.TestHint = hintPlace & ": " & ruleName & " [" & Left$(WojTrim(segText), WOJ_SNIPPET) & "]"
    End If
End Sub

' Test 110: every run of the two red character styles, in document order, touching runs joined.
Private Sub CollectRedRuns(ByRef redStarts() As Long, ByRef redEnds() As Long, ByRef redCount As Long)
    Dim styleIndex As Long
    Dim searchRng As Word.Range
    ReDim redStarts(1 To WOJ_RUN_LIMIT)
    ReDim redEnds(1 To WOJ_RUN_LIMIT)
    For styleIndex = 1 To 2
        Set searchRng = ActiveDocument.Content
        With searchRng.Find
            .ClearFormatting
            .Text = ""
            .Format = True
            .Style = ActiveDocument.Styles(IIf(styleIndex = 1, WOJ_STYLE, WOJ_EMPHASIS_STYLE))
            .Forward = True
            .Wrap = wdFindStop
            Do While .Execute
                If redCount >= WOJ_RUN_LIMIT Then Err.Raise vbObjectError + WOJ_LIMIT_ERROR, , "more red runs than the limit"
                AddRedRun searchRng.Start, searchRng.End, redStarts, redEnds, redCount
                searchRng.Collapse wdCollapseEnd
            Loop
        End With
    Next styleIndex
End Sub

' Test 110: a red run in its place by start (the second style's runs go between the first's), joined to a run it touches.
Private Sub AddRedRun(ByVal runStart As Long, ByVal runEnd As Long, ByRef redStarts() As Long, ByRef redEnds() As Long, _
        ByRef redCount As Long)
    Dim slot As Long
    Dim moveIndex As Long
    slot = redCount + 1
    Do While slot > 1
        If redStarts(slot - 1) <= runStart Then Exit Do
        slot = slot - 1
    Loop
    If slot > 1 Then
        If redEnds(slot - 1) >= runStart Then
            If runEnd > redEnds(slot - 1) Then redEnds(slot - 1) = runEnd
            Exit Sub
        End If
    End If
    For moveIndex = redCount To slot Step -1
        redStarts(moveIndex + 1) = redStarts(moveIndex)
        redEnds(moveIndex + 1) = redEnds(moveIndex)
    Next moveIndex
    redStarts(slot) = runStart
    redEnds(slot) = runEnd
    redCount = redCount + 1
End Sub

' Test 110: the start and the name (upper case, no paragraph mark) of every book heading (Heading 1).
Private Sub CollectBookHeadings(ByRef bookStarts() As Long, ByRef bookNames() As String, ByRef bookCount As Long)
    Dim searchRng As Word.Range
    ReDim bookStarts(1 To WOJ_BOOK_LIMIT)
    ReDim bookNames(1 To WOJ_BOOK_LIMIT)
    Set searchRng = ActiveDocument.Content
    With searchRng.Find
        .ClearFormatting
        .Text = ""
        .Format = True
        .Style = ActiveDocument.Styles(wdStyleHeading1)
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            If bookCount >= WOJ_BOOK_LIMIT Then Exit Do
            bookCount = bookCount + 1
            bookStarts(bookCount) = searchRng.Start
            bookNames(bookCount) = UCase$(WojTrim(Replace(searchRng.Text, vbCr, "")))
            searchRng.Collapse wdCollapseEnd
        Loop
    End With
End Sub

' Test 110: a text of only spaces, punctuation, digits (verse numbers) and marks (footnote reference, paragraph end).
Private Function IsWojNeutral(ByVal segText As String) As Boolean
    Dim charIndex As Long
    For charIndex = 1 To Len(segText)
        If InStr(1, WojNeutralChars(), Mid$(segText, charIndex, 1), vbBinaryCompare) = 0 Then Exit Function
    Next charIndex
    IsWojNeutral = True
End Function

Private Function WojNeutralChars() As String
    WojNeutralChars = WOJ_NEUTRAL_PLAIN & vbTab & vbCr & Chr$(FOOTNOTE_MARK_CHAR) & ChrW(NO_BREAK_SPACE) & _
        ChrW(NARROW_NO_BREAK_SPACE) & Chr$(WORD_OPTIONAL_HYPHEN) & ChrW(SOFT_HYPHEN)
End Function

Private Function WojOpeningMarks() As String
    WojOpeningMarks = ChrW(QUOTE_DOUBLE_OPEN) & ChrW(QUOTE_SINGLE_OPEN)
End Function

Private Function WojClosingMarks() As String
    WojClosingMarks = ChrW(QUOTE_DOUBLE_CLOSE) & ChrW(QUOTE_SINGLE_CLOSE) & ChrW(DASH_EM)
End Function

' Test 110: True when any character of marksIn is one of marks.
Private Function HasWojMark(ByVal marksIn As String, ByVal marks As String) As Boolean
    Dim charIndex As Long
    For charIndex = 1 To Len(marksIn)
        If InStr(1, marks, Mid$(marksIn, charIndex, 1), vbBinaryCompare) > 0 Then HasWojMark = True
    Next charIndex
End Function

' Test 110: the text without spaces, tabs, no-break spaces and the paragraph mark at either end.
Private Function WojTrim(ByVal segText As String) As String
    Dim trimmed As String
    trimmed = Replace(Replace(Replace(segText, vbCr, " "), vbTab, " "), ChrW(NO_BREAK_SPACE), " ")
    trimmed = Replace(trimmed, ChrW(NARROW_NO_BREAK_SPACE), " ")
    WojTrim = Trim$(trimmed)
End Function

' Alone (a basStyleInspector stub, a probe) the class keeps its own state; the runner replaces it with the shared one.
Private Sub Class_Initialize()
    Set m_sharedState = New aeTestStateClass
End Sub

' aeBibleClass: the hint and error of every test go to the runner's one aeTestStateClass.
Friend Sub UseState(ByVal sharedState As aeTestStateClass)
    Set m_sharedState = sharedState
End Sub
