VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeTestsHeadersClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

' Classification: QA / test (RUN_THE_TESTS). Not used by runtime ribbon navigation.
'
' aeTestsHeadersClass - the header and footer family of the aeBibleClass tests (R1217-19 MP-3b batch 2, 2026-12-31): Tests 26 to 31,
' 36, 47, 50 and 84, moved from aeBibleClass.cls unchanged in what they count and in the files they write (Test 50 writes
' rpt/HeaderFooterAudit.txt). aeBibleClass makes one instance and its DispatchTest calls them; a First-hit hint and a function
' error go to aeTestStateClass.

Private m_sharedState As aeTestStateClass   ' the First-hit hint and the function error (aeBibleClass shares its own: UseState)
Private Const INVALID_ARGUMENT_ERROR As Long = 513   ' Err.Raise vbObjectError + this: an argument the function does not accept

Private Const HEADER_STYLE As String = "TheHeaders"
Private Const FOOTER_STYLE As String = "TheFooters"
Private Const AUDIT_FILE As String = "HeaderFooterAudit.txt"
Private Const ASC_TAB As Long = 9
Private Const ASC_CARRIAGE_RETURN As Long = 13
Private Const ASC_FIRST_PRINTABLE As Long = 32
Private Const ASC_LAST_PRINTABLE As Long = 126
Private Const AUDIT_FAILED As Long = -1

' Test 50's tallies, filled by AuditParagraphs, written by WriteAuditResult.
Private m_asciiCount As Object       ' first character code of a paragraph -> paragraphs
Private m_asciiDesc As Object        ' that code -> its description
Private m_allStyles As Object        ' paragraph style -> "Header" or "Footer" (where it was first seen)
Private m_badHeaderStyles As Object  ' "SECTION n = style" of a header paragraph not in HEADER_STYLE
Private m_badFooterStyles As Object  ' the same for a footer paragraph not in FOOTER_STYLE

' Tests 26 ("Empty") and 27 ("NotEmpty"): primary headers with only paragraph marks, or with text. The First-hit hint names the
' first empty header in both modes (an empty header is the diagnostic fact for both), else the section totals.
Public Function CheckAllHeaders(EmptyOrNotEmpty As String) As Long
    On Error GoTo PROC_ERR
    Dim sectionIndex As Long
    Dim headerRange As Word.Range
    Dim emptyCount As Long
    Dim notEmptyCount As Long
    For sectionIndex = 1 To ActiveDocument.Sections.Count
        Set headerRange = ActiveDocument.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range
        If HeaderIsEmpty(headerRange) Then
            emptyCount = emptyCount + 1
            If m_sharedState.TestHint = "" Then m_sharedState.TestHint = "First empty header: Section " & sectionIndex & _
                " (page " & headerRange.Information(wdActiveEndAdjustedPageNumber) & ")"
        Else
            notEmptyCount = notEmptyCount + 1
        End If
    Next sectionIndex
    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = NoEmptyHeaderHint(emptyCount + notEmptyCount, notEmptyCount, emptyCount)
    If EmptyOrNotEmpty = "Empty" Then
        CheckAllHeaders = emptyCount
    ElseIf EmptyOrNotEmpty = "NotEmpty" Then
        CheckAllHeaders = notEmptyCount
    Else
        Err.Raise vbObjectError + INVALID_ARGUMENT_ERROR, "CheckAllHeaders", _
            "EmptyOrNotEmpty must be ""Empty"" or ""NotEmpty"""
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CheckAllHeaders | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CheckAllHeaders"
    Resume PROC_EXIT
End Function

' A header is empty when no paragraph holds more than its paragraph mark.
Private Function HeaderIsEmpty(ByVal headerRange As Word.Range) As Boolean
    Dim oPara As Word.Paragraph
    HeaderIsEmpty = True
    For Each oPara In headerRange.Paragraphs
        If Len(Trim(oPara.Range.Text)) > 1 Then
            HeaderIsEmpty = False
            Exit Function
        End If
    Next oPara
End Function

' No empty header explains a NotEmpty drift against the baseline: the raw totals, so a shortfall is traceable to a changed
' section count (sections added or removed) rather than to emptied headers.
Private Function NoEmptyHeaderHint(ByVal totalHeaders As Long, ByVal notEmptyCount As Long, ByVal emptyCount As Long) As String
    NoEmptyHeaderHint = "No empty headers found - Doc.Sections.Count = " & totalHeaders & _
        " (" & notEmptyCount & " non-empty, " & emptyCount & " empty) - " & _
        "if this is below the expected baseline, the drift is from a changed section Count, not newly-empty headers"
End Function

' Test 28: primary-header paragraphs with a tab followed by a paragraph mark. A match is the normal case, so the hint gives the
' totals, not a first hit (a drift against the baseline is a count-level fact; see Test 27).
Public Function CountTabFollowedByParagraphMarkInHeaders() As Long
    On Error GoTo PROC_ERR
    Dim matchCount As Long
    matchCount = CountHeaderParagraphs(vbTab & vbCr, True)
    m_sharedState.TestHint = "Doc.Sections.Count = " & ActiveDocument.Sections.Count & _
        ", tab+CR matches = " & matchCount & _
        " - if this is below the expected baseline, check whether Test 27's " & _
        "section-Count drift accounts for the shortfall"
    CountTabFollowedByParagraphMarkInHeaders = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountTabFollowedByParagraphMarkInHeaders | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountTabFollowedByParagraphMarkInHeaders"
    Resume PROC_EXIT
End Function

' Test 29: primary-header paragraphs without a tab. A title-only header is the normal case, so the hint gives the totals.
Public Function CountParagraphsWithoutTabInHeaders() As Long
    On Error GoTo PROC_ERR
    Dim matchCount As Long
    matchCount = CountHeaderParagraphs(vbTab, False)
    m_sharedState.TestHint = "Doc.Sections.Count = " & ActiveDocument.Sections.Count & _
        ", no-tab matches = " & matchCount & _
        " - if this is below the expected baseline, check whether Test 27's " & _
        "section-Count drift accounts for the shortfall"
    CountParagraphsWithoutTabInHeaders = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountParagraphsWithoutTabInHeaders | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountParagraphsWithoutTabInHeaders"
    Resume PROC_EXIT
End Function

' The paragraphs of every section's primary header whose text holds sFind (bHolds True) or does not (False); Tests 28 and 29.
Private Function CountHeaderParagraphs(ByVal sFind As String, ByVal bHolds As Boolean) As Long
    Dim sectionIndex As Long
    Dim oPara As Word.Paragraph
    For sectionIndex = 1 To ActiveDocument.Sections.Count
        For Each oPara In ActiveDocument.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range.Paragraphs
            If (InStr(oPara.Range.Text, sFind) > 0) = bHolds Then CountHeaderParagraphs = CountHeaderParagraphs + 1
        Next oPara
    Next sectionIndex
End Function

' Test 30: primary-header paragraphs whose style is not TheHeaders (expected 0). Reads the header stories, not Doc.Content,
' which leaves headers and footers out.
Public Function CountHeaderStyleUsage() As Long
    On Error GoTo PROC_ERR
    Dim oSection As Word.Section
    Dim oHeader As HeaderFooter
    Dim oPara As Word.Paragraph
    Dim matchCount As Long
    For Each oSection In ActiveDocument.Sections
        Set oHeader = oSection.Headers(wdHeaderFooterPrimary)
        If oHeader.Exists Then
            For Each oPara In oHeader.Range.Paragraphs
                If oPara.Style.NameLocal <> HEADER_STYLE Then
                    matchCount = matchCount + 1
                    If m_sharedState.TestHint = "" Then _
                        m_sharedState.TestHint = "Section " & oSection.index & ": style='" & oPara.Style.NameLocal & "'"
                End If
            Next oPara
        End If
    Next oSection
    CountHeaderStyleUsage = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountHeaderStyleUsage | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountHeaderStyleUsage"
    Resume PROC_EXIT
End Function

' Test 31: the paragraphs of a primary header (expected 1). It stops at the first section whose header has more than one
' paragraph and then returns 0, as before the move.
Public Function CountParagraphMarksPerHeaderSection() As Long
    On Error GoTo PROC_ERR
    Dim sectionIndex As Long
    Dim paraCount As Long
    paraCount = 1
    For sectionIndex = 1 To ActiveDocument.Sections.Count
        paraCount = ActiveDocument.Sections(sectionIndex).Headers(wdHeaderFooterPrimary).Range.Paragraphs.Count
        If paraCount > 1 Then
            Debug.Print "Section " & sectionIndex & " header has more than one paragraph mark. Stopping at this section."
            Exit Function
        End If
    Next sectionIndex
    CountParagraphMarksPerHeaderSection = paraCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountParagraphMarksPerHeaderSection | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountParagraphMarksPerHeaderSection"
    Resume PROC_EXIT
End Function

' Test 36: footer paragraphs (every footer of every section) in the style Footer.
Public Function CountFooterParagraphsWithFooterStyle() As Long
    On Error GoTo PROC_ERR
    Dim oSection As Word.Section
    Dim oFooter As HeaderFooter
    Dim oPara As Word.Paragraph
    Dim matchCount As Long
    For Each oSection In ActiveDocument.Sections
        For Each oFooter In oSection.Footers
            If oFooter.Exists Then
                For Each oPara In oFooter.Range.Paragraphs
                    If oPara.Style = "Footer" Then matchCount = matchCount + 1
                Next oPara
            End If
        Next oFooter
    Next oSection
    CountFooterParagraphsWithFooterStyle = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountFooterParagraphsWithFooterStyle | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountFooterParagraphsWithFooterStyle"
    Resume PROC_EXIT
End Function

' Test 47 ("Footer"; "Header" works too): primary header or footer paragraphs that hold only a tab. No para.Range.Select here
' (removed 2026-10-17): selecting a footer paragraph left Word in Draft view with the selection in the last footer for every
' later test, which made style reads 2.5x slower from Test 47 on (the TestLaps.txt canary, review section 28).
Public Function CountTabOnlyParagraphs(areaType As String) As Long
    On Error GoTo PROC_ERR
    Dim oSection As Word.Section
    Dim oStory As HeaderFooter
    Dim oPara As Word.Paragraph
    Dim matchCount As Long
    If LCase(areaType) <> "header" And LCase(areaType) <> "footer" Then
        Debug.Print "Invalid parameter. Use 'Header' or 'Footer'."
        Exit Function
    End If
    For Each oSection In ActiveDocument.Sections
        If LCase(areaType) = "header" Then
            Set oStory = oSection.Headers(wdHeaderFooterPrimary)
        Else
            Set oStory = oSection.Footers(wdHeaderFooterPrimary)
        End If
        If oStory.Exists Then
            For Each oPara In oStory.Range.Paragraphs
                If Trim(Replace(Replace(oPara.Range.Text, vbCr, ""), vbLf, "")) = vbTab Then
                    matchCount = matchCount + 1
                    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = areaType & " Section " & oSection.index
                End If
            Next oPara
        End If
    Next oSection
    CountTabOnlyParagraphs = matchCount

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountTabOnlyParagraphs | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountTabOnlyParagraphs"
    Resume PROC_EXIT
End Function

'=========================================================================
' Test 50: SummarizeHeaderFooterAuditToFile - every header and footer paragraph of every section: its style must be TheHeaders
' or TheFooters. Writes rpt/HeaderFooterAudit.txt (the first character codes of the paragraphs and, when every style is right,
' the validated styles; else the styles found and the mismatches by section). Returns the section count when every style is
' right, else -1. Output format of a mismatch: "[HEADER] SECTION 3 = Normal". See commit changelog #270 for the rationale.
'=========================================================================
Public Function SummarizeHeaderFooterAuditToFile() As Long
    On Error GoTo PROC_ERR
    Dim oSection As Word.Section
    Dim oFile As Object
    Dim rptPath As String
    Dim stylesOk As Boolean
    ResetAuditTallies
    rptPath = ActiveDocument.Path & Application.PathSeparator & "rpt"
    If Dir(rptPath, vbDirectory) = "" Then MkDir rptPath
    Set oFile = CreateObject("Scripting.FileSystemObject").CreateTextFile(rptPath & Application.PathSeparator & AUDIT_FILE, True)
    oFile.WriteLine "=== Header/Footer ASCII Audit Summary ==="
    oFile.WriteLine "Total Sections: " & ActiveDocument.Sections.Count
    stylesOk = True
    For Each oSection In ActiveDocument.Sections
        If Not AuditStories(oSection.Headers, HEADER_STYLE, "Header", oSection.index, m_badHeaderStyles) Then stylesOk = False
        If Not AuditStories(oSection.Footers, FOOTER_STYLE, "Footer", oSection.index, m_badFooterStyles) Then stylesOk = False
    Next oSection
    If stylesOk Then
        WriteAuditPass oFile
        SummarizeHeaderFooterAuditToFile = ActiveDocument.Sections.Count
    Else
        WriteAuditFail oFile
        SummarizeHeaderFooterAuditToFile = AUDIT_FAILED
    End If
    oFile.WriteLine "=== Summary Complete ==="
    oFile.Close
    ResetAuditTallies

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.SummarizeHeaderFooterAuditToFile | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "SummarizeHeaderFooterAuditToFile"
    Resume PROC_EXIT
End Function

' New, empty tallies for Test 50 (also after the run, to free them).
Private Sub ResetAuditTallies()
    Set m_asciiCount = CreateObject("Scripting.Dictionary")
    Set m_asciiDesc = CreateObject("Scripting.Dictionary")
    Set m_allStyles = CreateObject("Scripting.Dictionary")
    Set m_badHeaderStyles = CreateObject("Scripting.Dictionary")
    Set m_badFooterStyles = CreateObject("Scripting.Dictionary")
End Sub

' Test 50: tallies the paragraphs of the existing headers (or footers) of one section; False when a paragraph is not in
' expectedStyle (it is listed in oBadStyles).
Private Function AuditStories(ByVal oStories As HeadersFooters, ByVal expectedStyle As String, ByVal location As String, _
        ByVal sectionIndex As Long, ByVal oBadStyles As Object) As Boolean
    Dim oStory As HeaderFooter
    Dim oPara As Word.Paragraph
    Dim asciiVal As Long
    Dim paraStyle As String
    AuditStories = True
    For Each oStory In oStories
        If oStory.Exists Then
            For Each oPara In oStory.Range.Paragraphs
                asciiVal = AscW(Left(oPara.Range.Text, 1))
                paraStyle = oPara.Style.NameLocal
                If paraStyle <> expectedStyle Then
                    AuditStories = False
                    oBadStyles("SECTION " & sectionIndex & " = " & paraStyle) = ""
                End If
                If Not m_asciiCount.Exists(asciiVal) Then m_asciiCount(asciiVal) = 0
                m_asciiCount(asciiVal) = m_asciiCount(asciiVal) + 1
                If Not m_asciiDesc.Exists(asciiVal) Then m_asciiDesc(asciiVal) = AsciiDescription(asciiVal)
                If Not m_allStyles.Exists(paraStyle) Then m_allStyles(paraStyle) = location
            Next oPara
        End If
    Next oStory
End Function

Private Function AsciiDescription(ByVal asciiVal As Long) As String
    If asciiVal >= ASC_FIRST_PRINTABLE And asciiVal <= ASC_LAST_PRINTABLE Then
        AsciiDescription = ChrW(asciiVal)
    ElseIf asciiVal = ASC_TAB Then
        AsciiDescription = "[Tab]"
    ElseIf asciiVal = ASC_CARRIAGE_RETURN Then
        AsciiDescription = "[CR]"
    Else
        AsciiDescription = "[Non-printable]"
    End If
End Function

' Test 50, every style right: the character codes, and the validated styles when exactly the two expected ones were seen.
Private Sub WriteAuditPass(ByVal oFile As Object)
    Dim codeKey As Variant
    oFile.WriteLine "--- ASCII Value Counts and Descriptions ---"
    For Each codeKey In m_asciiCount.Keys
        oFile.WriteLine "ASCII=" & codeKey & " | Count=" & m_asciiCount(codeKey) & " | Desc=" & m_asciiDesc(codeKey)
    Next codeKey
    If m_allStyles.Count = 2 And m_allStyles.Exists(HEADER_STYLE) And m_allStyles.Exists(FOOTER_STYLE) Then
        oFile.WriteLine "--- Validated Styles ---"
        oFile.WriteLine "Expected Header Style: " & HEADER_STYLE
        oFile.WriteLine "Expected Footer Style: " & FOOTER_STYLE
    End If
    oFile.WriteLine "Style Check: PASS"
End Sub

' Test 50, a style wrong: the styles found and the mismatches by section.
Private Sub WriteAuditFail(ByVal oFile As Object)
    Dim styleKey As Variant
    oFile.WriteLine "Style Check: FAIL"
    oFile.WriteLine "--- Encountered Styles ---"
    For Each styleKey In m_allStyles.Keys
        oFile.WriteLine "STYLE=" & styleKey & " | LOCATION=" & m_allStyles(styleKey)
    Next styleKey
    oFile.WriteLine "--- Style Mismatches by Section ---"
    For Each styleKey In m_badHeaderStyles.Keys
        oFile.WriteLine "[HEADER] " & styleKey
    Next styleKey
    For Each styleKey In m_badFooterStyles.Keys
        oFile.WriteLine "[FOOTER] " & styleKey
    Next styleKey
End Sub

' Test 84: header and footer paragraphs NOT on the approved style (a header not TheHeaders, a footer not TheFooters), across
' every header and footer story, the orphaned first-page and even-page stories included. Counted by
' basVerseStructureAudit.GetHeaderFooterStyleTotals (a StoryRanges/NextStoryRange walk, the same basis as the Style Usage
' Distribution and its report rpt/HeaderFooterStyleAudit.txt, so the two can never disagree). Expected 0. Activated 2026-06-01
' after the front-matter orphans were remediated and the live audit reconciled with the distribution at 0 violations
' (Headers 136 / Footers 4; rvw/Code_review 2026-05-28.md).
Public Function CountHeaderFooterStyleViolations() As Long
    On Error GoTo PROC_ERR
    Dim hdrParas As Long, hdrViolations As Long, ftrParas As Long, ftrViolations As Long
    GetHeaderFooterStyleTotals hdrParas, hdrViolations, ftrParas, ftrViolations
    If m_sharedState.TestHint = "" Then m_sharedState.TestHint = _
        "header viol=" & hdrViolations & " footer viol=" & ftrViolations & _
        " - see rpt\HeaderFooterStyleAudit.txt"
    CountHeaderFooterStyleViolations = hdrViolations + ftrViolations
    Exit Function
PROC_ERR:
    Debug.Print "ERROR in aeTestsHeadersClass.CountHeaderFooterStyleViolations | Erl: " & Erl _
        & " | Err: " & Err.Number & " | " & Err.Description
    m_sharedState.NoteFunctionError "CountHeaderFooterStyleViolations"
End Function

' Alone (a basStyleInspector stub, a probe) the class keeps its own state; the runner replaces it with the shared one.
Private Sub Class_Initialize()
    Set m_sharedState = New aeTestStateClass
End Sub

' aeBibleClass: the hint and error of every test go to the runner's one aeTestStateClass.
Friend Sub UseState(ByVal sharedState As aeTestStateClass)
    Set m_sharedState = sharedState
End Sub
