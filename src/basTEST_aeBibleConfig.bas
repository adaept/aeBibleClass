Attribute VB_Name = "basTEST_aeBibleConfig"
Option Explicit
Option Compare Text
Option Private Module

Private m_TaxFile   As Integer
Private m_TaxPass   As Long
Private m_TaxFail   As Long

'==============================================================================
' basTEST_aeBibleConfig - Configuration for Editing
' ----------------------------------------------------------------------------
' Routines that setup the Word environment for editing.
' Purpose: One top routine that will call others for a consistent experience
' Run manually from the Immediate Window when needed.
'==============================================================================
Public Sub WordEditingConfig()
    ' Add other procedure call as required
    PromoteApprovedStyles
    HideUnapprovedBuiltInStyles
    EnforceHeading2WidowControl
    ' Uncomment this to check priority settings
    DumpPrioritiesSorted
End Sub

'==============================================================================
' GetApprovedStyles  (Public, SSOT)
' ----------------------------------------------------------------------------
' Single source of truth for the list of styles under editorial control in
' this document. Returned as a 0-based Variant array in the order styles
' should appear in the Word Style gallery (Priority assigned by position).
'
' Callers (all must use this rather than redeclare the list):
'   - PromoteApprovedStyles      (this module) - sets Priority by index.
'   - HideUnapprovedBuiltInStyles (basStyleInspector) - hides every
'                                  BuiltIn=True style whose name is NOT in
'                                  this array.
'
' Built-in (Word) styles that ARE approved (currently 6):
'   "Normal", "Title", "Heading 1", "Heading 2",
'   "Footnote Reference", "Footnote Text"
' Every other entry below is a project-custom style and is unaffected by
' the BuiltIn=True hide-sweep.
'==============================================================================
Public Function GetApprovedStyles() As Variant
    GetApprovedStyles = Array( _
                     "TheHeaders", "BodyText", "TheFooters", _
                     "FrontPageTopLine", "TitleEyebrow", "Title", "TitleVersion", "FrontPageBodyText", _
                     "BodyTextTopLineCPBB", "Acknowledgments", "AuthorBodyText", _
                     "Contents", "ContentsRef", _
                     "BibleIndexEyebrow", "BibleIndex", "BibleIndexList", "Introduction", _
                     "TitleOnePage", _
                     "AuthorListItem", "AuthorListItemBody", "AuthorListItemTab", _
                     "AuthorBookRefHeader", "AuthorBookRef", "AuthorBookSections", "CenterSubText", _
                     "Heading 1", "CustomParaAfterH1", "Brief", "DatAuthRef", _
                     "Heading 2", "Chapter Verse marker", "Verse marker", _
                     "VerseText", _
                     "Default Paragraph Font", _
                     "Footnote Reference", "BookHyperlink", "Footnote Text", "Psalms BOOK", _
                     "PsalmSuperscription", "Selah", "PsalmAcrostic", _
                     "SpeakerLabel", _
                     "EmphasisBlack", "EmphasisRed", _
                     "Words of Jesus", _
                     "DivineName", "DivineNameEmphasis", _
                     "AuthorSectionHead", "ParallelHeader", "ParallelText", _
                     "RWBFrontTitle", "RWBFrontEpigraph", "RWBFrontHeading", "RWBFrontBody", _
                     "RWBFrontSignature", "RWBFrontCopyright", "RWBFrontItalic", _
                     "RWBBackHeading", "RWBBackBody", _
                     "Normal")
End Function

'==============================================================================
' GetApprovedStylesByType  (Public)
' ----------------------------------------------------------------------------
' Returns the subset of GetApprovedStyles() whose Word style Type matches
' wantType (e.g. wdStyleTypeCharacter, wdStyleTypeParagraph). The SSOT stays
' the flat GetApprovedStyles list; this helper materializes the para/char
' taxonomy by asking Word - the authoritative source for style type.
'
' Missing styles (not present in ActiveDocument.Styles) are skipped silently;
' PromoteApprovedStyles already reports missing approved styles.
'==============================================================================
Public Function GetApprovedStylesByType(ByVal wantType As WdStyleType) As Variant
    Dim approved As Variant
    Dim i As Long
    Dim s As Word.Style
    Dim hits As Collection
    Set hits = New Collection

    approved = GetApprovedStyles()
    For i = LBound(approved) To UBound(approved)
        Set s = Nothing
        On Error Resume Next
        Set s = ActiveDocument.Styles(approved(i))
        On Error GoTo 0
        If Not s Is Nothing Then
            If s.Type = wantType Then hits.Add approved(i)
        End If
    Next i

    Dim out() As String
    If hits.Count = 0 Then
        GetApprovedStylesByType = Array()
        Exit Function
    End If
    ReDim out(0 To hits.Count - 1)
    For i = 1 To hits.Count
        out(i - 1) = hits(i)
    Next i
    GetApprovedStylesByType = out
End Function

Private Sub PromoteApprovedStyles()
    Dim s As Word.Style
    Dim approved As Variant
    Dim i As Long
    Dim missing As Collection
    Set missing = New Collection

    approved = GetApprovedStyles()

    'Push everything else down
    For Each s In ActiveDocument.Styles
        If s.Type = wdStyleTypeParagraph Or s.Type = wdStyleTypeCharacter Then
            s.Priority = 99
        End If
    Next s

    'Promote approved styles + diagnostic guard
    For i = LBound(approved) To UBound(approved)
        On Error Resume Next
        Set s = ActiveDocument.Styles(approved(i))
        On Error GoTo 0

        If s Is Nothing Then
            missing.Add approved(i)
        Else
            s.Priority = i + 1
            ' UnhideWhenUsed=True silently re-surfaces an approved style in
            ' the gallery the moment any run touches it (paste, direct
            ' formatting, etc. - see Test 77/rvw/Code_review 2026-09-14.md,
            ' recurred 2026-09-16 on "Default Paragraph Font" after this
            ' session's heavy direct editing). Reset alongside Priority so
            ' one call fixes both, instead of a remembered ad-hoc line.
            On Error Resume Next
            s.UnhideWhenUsed = False
            On Error GoTo 0
        End If

        Set s = Nothing
    Next i

    'Report missing styles
    If missing.Count > 0 Then
        Dim msg As String
        msg = "WARNING: The following styles were NOT found:" & vbCrLf

        For i = 1 To missing.Count
            msg = msg & " -> " & missing(i) & vbCrLf
        Next i

        'MsgBox msg, vbExclamation, "PromoteApprovedStyles Diagnostics"
        Debug.Print msg & " style is missing!"
    End If

    Debug.Print "PromoteApprovedStyles: Done!"
End Sub

' EnforceHeading2WidowControl
' ---------------------------
' Enforces layout rules for Heading 2 paragraphs: KeepWithNext on the
' Heading 2 style itself, plus WidowControl=True/KeepTogether=False on
' every Heading 2-styled paragraph, so a heading never gets orphaned at
' the bottom of a page. Split out 2026-09-24 from CountAndCreateDefinitionForH2
' (aeBibleClass.cls), which used to apply this formatting as a side effect
' of RUN_THE_TESTS(51) - that Case is now a pure read-only Count
' (CountHeading2); this Sub is the explicit repair, run like every other
' style fix in this module.
Private Sub EnforceHeading2WidowControl()
    Dim Count As Long
    Count = 0

    Application.ScreenUpdating = False

    Dim s As Word.Style
    Set s = ActiveDocument.Styles("Heading 2")
    s.ParagraphFormat.KeepWithNext = True

    Dim para As Word.Paragraph
    For Each para In ActiveDocument.Paragraphs
        If para.Style = ActiveDocument.Styles("Heading 2") Then
            Count = Count + 1
            With para
                .WidowControl = True    ' enforces both widow and orphan control for that paragraph
                .KeepTogether = False
            End With

            If Count Mod 50 = 0 Then
                DoEvents  ' Keep UI responsive every 50 updates
            End If
        End If
    Next para

    Application.ScreenUpdating = True
    Debug.Print "EnforceHeading2WidowControl: Done! Count = " & Count
End Sub

Private Sub DumpPrioritiesSorted()
    Dim s As Word.Style
    Dim arr() As Variant
    Dim Count As Long
    Dim i As Long, j As Long
    Dim tmpName As String, tmpPri As Long

    'First pass: Count eligible styles
    For Each s In ActiveDocument.Styles
        If s.Type = wdStyleTypeParagraph Or s.Type = wdStyleTypeCharacter Then
            Count = Count + 1
        End If
    Next s

    'Allocate array: 1-based, 2 columns (Name, Priority)
    ReDim arr(1 To Count, 1 To 2)

    'Second pass: fill array
    Count = 1
    For Each s In ActiveDocument.Styles
        If s.Type = wdStyleTypeParagraph Or s.Type = wdStyleTypeCharacter Then
            arr(Count, 1) = s.NameLocal
            arr(Count, 2) = s.Priority
            Count = Count + 1
        End If
    Next s

    'Sort array by Priority ascending (simple bubble sort, fast enough for <500 styles)
    For i = LBound(arr, 1) To UBound(arr, 1) - 1
        For j = i + 1 To UBound(arr, 1)
            If arr(j, 2) < arr(i, 2) Then
                'swap
                tmpName = arr(i, 1)
                tmpPri = arr(i, 2)

                arr(i, 1) = arr(j, 1)
                arr(i, 2) = arr(j, 2)

                arr(j, 1) = tmpName
                arr(j, 2) = tmpPri
            End If
        Next j
    Next i

    'Print sorted results
    Debug.Print "---- Sorted by Priority ----"
    For i = LBound(arr, 1) To UBound(arr, 1)
        If arr(i, 2) <> 99 Then
            Debug.Print arr(i, 1) & "  ->  " & arr(i, 2)
        End If
    Next i
End Sub

Private Function CountOrphanedShapes(Doc As Document) As Long
    Dim shp As shape
    Dim Count As Long
    For Each shp In Doc.Shapes
        If shp.Anchor Is Nothing Then Count = Count + 1
    Next shp
    CountOrphanedShapes = Count
End Function

Private Function CountOrphanedBookmarks(Doc As Document) As Long
    Dim bm As Bookmark
    Dim Count As Long
    For Each bm In Doc.Bookmarks
        If bm.Range.Text = "" Then Count = Count + 1
    Next bm
    CountOrphanedBookmarks = Count
End Function

'==============================================================================
' RUN_TAXONOMY_STYLES / AuditOneStyle
' PURPOSE:
'   Audits every paragraph/character style listed below via AuditOneStyle,
'   plus the tab-stop specs further down via AuditStyleTabs. The run-time
'   pass/fail summary printed to Immediate and to rpt\StyleTaxonomyAudit.txt
'   is the authoritative Count; literal totals are not maintained in this
'   docstring (they went stale within 2 days every time previously - see
'   Code_review 2026-05-16.md section 17).
'   Style audit buckets:
'     Fully specified (all properties verified) - BodyText, VerseText,
'                            Heading 1, Heading 2, ContentsRef,
'                            AuthorBookRefHeader, AuthorBookRef, CustomParaAfterH1,
'                            DatAuthRef, Brief, Psalms BOOK, Footnote Text,
'                            PsalmAcrostic, PsalmSuperscription,
'                            FrontPageTopLine, TitleEyebrow, Title, TitleVersion,
'                            FrontPageBodyText, BodyTextTopLineCPBB, Acknowledgments,
'                            AuthorBodyText, Contents, BibleIndexEyebrow, BibleIndex,
'                            Introduction, TitleOnePage,
'                            AuthorListItem, AuthorListItemBody, AuthorListItemTab,
'                            CenterSubText,
'                            SpeakerLabel, AuthorSectionHead, AuthorBookSections,
'                            BibleIndexList, ParallelHeader, ParallelText,
'                            TheHeaders, TheFooters,
'                            Footnote Reference, Selah, EmphasisBlack,
'                            EmphasisRed, Words of Jesus,
'                            Chapter Verse marker, Verse marker
'     Existence-verified - bucket currently empty; reserved for future
'                           styles awaiting DumpStyleProperties capture.
'     Not yet created     - bucket retired 2026-05-17; placeholders
'                           BodyTextContinuation / AppendixTitle / AppendixBody
'                           removed from GetApprovedStyles per
'                           Code_review 2026-05-16.md section 16.
'   Tab-stop audits:
'      TheFooters          (1 stop at 7.2 pt, Left, Spaces)
'      AuthorListItem      (1 stop at 36 pt, Left, Spaces)
'      AuthorListItemTab   (2 stops at 144 / 252 pt, Left, Spaces)
'      AuthorBookRef       (2 stops at 36 / 378 pt; Left+Spaces / Right+Dots)
'      AuthorBookRefHeader (1 stop at 381.6 pt, Right, Spaces)
'      ContentsRef         (1 stop at 378 pt, Right, Dots)
'      AuthorBookSections  (1 stop at 378 pt, Right, Dots)
'      BibleIndexList      (1 stop at 172.8 pt, Right, Dots)
'      ParallelText        (6 stops at 7.2 / 57.6 / 108 / 158.4 / 208.8 / 259.2 pt, Left, Spaces)
'   AuditOneStyle now also accepts optional Bold / Italic / Color args
'   (sentinel -2 = skip); descriptive specs for those properties on
'   bucket-1 entries. Color check enables character-style promotion
'   (item 1 of rvw/Code_review 2026-05-11.md).
'   Specs encoded as descriptive (capture current document state); see
'   rvw/Code_review 2026-04-25.md "Spec promotion: descriptive vs prescriptive"
'   for the decision and rationale.
'
' DESIGN:
'   AuditOneStyle (Private) checks up to 7 properties per style. Sentinel
'   values suppress individual checks where the spec is not yet defined:
'     sExpFont        = ""    -> skip font-name check
'     dExpSize        = 0     -> skip font-size check
'     lExpAlign       = -1   -> skip alignment check  (wdAlignParagraphJustify=3)
'     dExpFirstIndent = -999 -> skip first-indent check
'     lExpLineRule    = -1   -> skip line-spacing-rule check (wdLineSpaceExactly=4)
'     dExpLineSpacing = -999 -> skip line-spacing point value (pair with Exactly rule)
'     dExpSpaceBefore = -999 -> skip space-before check
'     dExpSpaceAfter  = -999 -> skip space-after check
'
' RERUN SAFE: overwrites rpt\StyleTaxonomyAudit.txt each run.
' RUN:        RUN_TAXONOMY_STYLES  (Immediate Window or Ribbon)
'==============================================================================
Public Sub RUN_TAXONOMY_STYLES()
    On Error GoTo PROC_ERR
    Dim sPath As String

    sPath = ActiveDocument.Path & "\rpt\StyleTaxonomyAudit.txt"
    m_TaxFile = FreeFile
    m_TaxPass = 0
    m_TaxFail = 0

    Open sPath For Output As #m_TaxFile

    Print #m_TaxFile, "=== Style Taxonomy Audit ==="
    Print #m_TaxFile, "Date    : " & Format(Now, "yyyy-mm-dd hh:mm:ss")
    Print #m_TaxFile, "Document: " & ActiveDocument.Name
    Print #m_TaxFile, String(72, "=")

    ' -- Fully specified styles (all properties verified) -----------------------------------
    Print #m_TaxFile, ""
    Print #m_TaxFile, "-- Fully specified (all properties verified) --"
    '                                   Font          Sz  Align  Indent  LineRule  LineSp  SpB   SpA   Bold  Italic
    '                                                 0=skip -1=skip -999=skip                          -2=skip
    AuditOneStyle "BodyText", "Carlito", 9, 3, 0, 4, 10, 0, 0, 0, 0
    AuditOneStyle "VerseText", "Carlito", 9, 3, 0, 4, 10, 0, 0, 0, 0
    AuditOneStyle "Heading 1", "Noto Sans", 24, 1, 0, 0, 12, 144, 0, -1, 0, ""
    AuditOneStyle "Heading 2", "Noto Sans", 8, 1, 0, 0, 12, 12, 8, -1, 0, ""
    AuditOneStyle "ContentsRef", "Carlito", 11, 0, -18, 0, 12, 0, 11, -1, 0, ""
    AuditOneStyle "AuthorBookRefHeader", "Liberation Serif", 11, 0, 0, 0, 12, 0, 11, -1, 0, ""
    AuditOneStyle "AuthorBookRef", "Carlito", 11, 0, -18, 0, 12, 0, 11, -1, 0, ""
    AuditOneStyle "CustomParaAfterH1", "Noto Sans", 10, 1, 0, 0, 12, 0, 62, 0, 0, ""
    AuditOneStyle "DatAuthRef", "Noto Sans", 8, 1, 0, 0, 12, 11, 0, -1, 0, ""
    AuditOneStyle "Brief", "Noto Sans", 10, 1, 0, 5, 13.9, 0, 8, -1, 0, ""
    AuditOneStyle "Psalms BOOK", "Carlito", 9, 0, 0, 0, 12, 10, 8, 0, 0, ""
    ' Footnote Text: Exactly 8 is the known exception - Single caused space
    ' irregularity on the line carrying the Footnote Reference number.
    ' May require i18n adjustment due to font differences.
    AuditOneStyle "Footnote Text", "Carlito", 7, 3, 0, 4, 8, 0, 0, 0, 0, ""
    AuditOneStyle "PsalmAcrostic", "Carlito", 9, 1, 0, 0, 12, 3, 3, 0, 0, ""
    AuditOneStyle "PsalmSuperscription", "Carlito", 8, 0, 0, 5, 13.9, 2, 2, 0, -1, ""

    ' Front matter & TOC styles (priorities 4-17) - promoted to bucket 1 on 2026-05-06
    AuditOneStyle "FrontPageTopLine", "Liberation Serif", 16, 1, 0, 0, 12, 0, 0, 0, 0, ""
    AuditOneStyle "TitleEyebrow", "Liberation Serif", 22, 1, 0, 0, 12, 30, 0, 0, 0, ""
    AuditOneStyle "Title", "Liberation Serif", 36, 1, 0, 0, 12, 0, 0, 0, 0, ""
    AuditOneStyle "TitleVersion", "Liberation Serif", 22, 1, 0, 0, 12, 30, 30, 0, 0, ""
    AuditOneStyle "FrontPageBodyText", "Liberation Serif", 11, 1, 0, 0, 12, 0, 11, 0, 0, ""
    AuditOneStyle "BodyTextTopLineCPBB", "Carlito", 9, 1, 0, 0, 12, 0, 0, 0, 0, ""
    AuditOneStyle "Acknowledgments", "Liberation Serif", 22, 1, 0, 0, 12, 144, 30, 0, 0, ""
    AuditOneStyle "AuthorBodyText", "Liberation Serif", 12, 3, 23.75, 0, 12, 0, 12, 0, 0, ""
    AuditOneStyle "Contents", "Liberation Serif", 22, 1, 0, 0, 12, 72, 72, 0, 0, ""
    AuditOneStyle "BibleIndexEyebrow", "Liberation Serif", 14, 1, 0, 0, 12, 6, 0, 0, 0, ""
    AuditOneStyle "BibleIndex", "Liberation Serif", 22, 1, 0, 0, 12, 0, 12, 0, 0, ""
    AuditOneStyle "Introduction", "Liberation Serif", 22, 1, 0, 0, 12, 12, 12, 0, 0, ""
    AuditOneStyle "TitleOnePage", "Liberation Serif", 36, 1, 0, 0, 12, 144, 8, 0, 0, ""
    AuditOneStyle "AuthorListItem", "Carlito", 11, 0, -18, 0, 12, 0, 0, -1, -1, ""
    AuditOneStyle "AuthorListItemBody", "Carlito", 11, 0, 0, 0, 12, 0, 11, 0, 0, ""
    AuditOneStyle "AuthorListItemTab", "Carlito", 11, 0, 0, 0, 12, 0, 11, 0, 0, ""
    AuditOneStyle "CenterSubText", "Liberation Serif", 12, 1, 0, 0, 12, 12, 12, 0, 0, ""

    ' RWB front matter (RT-22a, 2026-11-11): specification in basRwbFrontMatter (prescriptive, new styles)
    AuditOneStyle "RWBFrontTitle", "Liberation Serif", 33, 1, 0, 0, 12, 0, 12, 0, 0, ""
    AuditOneStyle "RWBFrontEpigraph", "Liberation Serif", 12, 1, 0, 0, 12, 12, 30, 0, 0, ""
    AuditOneStyle "RWBFrontHeading", "Liberation Serif", 22, 1, 0, 0, 12, 72, 12, 0, 0, ""
    AuditOneStyle "RWBFrontBody", "Liberation Serif", 12, 3, 0, 0, 12, 0, 12, 0, 0, ""
    AuditOneStyle "RWBFrontSignature", "Liberation Serif", 12, 2, 0, 0, 12, 12, 0, 0, 0, ""
    AuditOneStyle "RWBFrontCopyright", "Liberation Serif", 10, 1, 0, 0, 12, 0, 6, 0, 0, ""
    ' RT-142 (2026-12-01): the back-matter twins of RWBFrontHeading and RWBFrontBody (same specification)
    AuditOneStyle "RWBBackHeading", "Liberation Serif", 22, 1, 0, 0, 12, 72, 12, 0, 0, ""
    AuditOneStyle "RWBBackBody", "Liberation Serif", 12, 3, 0, 0, 12, 0, 12, 0, 0, ""
    ' Character style: italic only, based on Default Paragraph Font; font, size and colour skipped (it keeps the paragraph's font)
    AuditOneStyle "RWBFrontItalic", "", 0, -1, -999, -1, -999, -999, -999, -2, -1, "Default Paragraph Font", -2
    ' K-12 (2026-12-06): small capitals only, based on Default Paragraph Font (basDivineNameStyle); font, size and colour skipped, not bold, not italic
    AuditOneStyle "DivineName", "", 0, -1, -999, -1, -999, -999, -999, 0, 0, "Default Paragraph Font", -2
    ' K-12 Q&A 2026-12-06 (option 1): a LORD place inside EmphasisBlack; based on EmphasisBlack (bold from the base) + small capitals
    AuditOneStyle "DivineNameEmphasis", "", 0, -1, -999, -1, -999, -999, -999, -1, 0, "EmphasisBlack", -2

    ' Paragraph styles promoted to bucket 1 on 2026-05-07 (specs captured via DumpStyleProperties)
    AuditOneStyle "SpeakerLabel", "Carlito", 9, 0, 0, 0, 12, 3, 2, 0, 0, ""
    AuditOneStyle "AuthorSectionHead", "Liberation Serif", 14, 0, 0, 0, 12, 12, 6, 0, -1, ""
    AuditOneStyle "AuthorBookSections", "Carlito", 11, 0, 0, 0, 12, 0, 8, 0, 0, ""

    ' Paragraph styles promoted to bucket 1 on 2026-05-10 (specs captured via DumpStyleProperties)
    AuditOneStyle "BibleIndexList", "Liberation Serif", 11, 1, 0, 0, 12, 0, 0, 0, 0, ""
    AuditOneStyle "ParallelHeader", "Carlito", 11, 0, 0, 0, 12, 0, 8, -1, 0, ""
    AuditOneStyle "ParallelText", "Carlito", 7, 0, 0, 0, 12, 0, 8, -1, 0, ""

    ' Paragraph styles promoted to bucket 1 on 2026-05-11 (header/footer pair)
    AuditOneStyle "TheHeaders", "Noto Sans", 9, 1, 0, 0, 12, 0, 0, 0, 0, "", -16777216
    AuditOneStyle "TheFooters", "Noto Sans", 9, 1, 0, 0, 12, 0, 0, 0, 0, "", -16777216

    ' Character styles promoted to bucket 1 on 2026-05-11 (item 1 of 2026-05-11
    ' review; uses AuditOneStyle Color extension). Paragraph-property args use
    ' skip sentinels because character styles do not carry paragraph formatting.
    ' Note: Selah / EmphasisBlack carry wdColorAutomatic (-16777216); item 2
    ' of the 2026-05-11 review will replace these with explicit literals.
    AuditOneStyle "Default Paragraph Font", "Carlito", 9, -1, -999, -1, -999, -999, -999, 0, 0, "", -16777216
    AuditOneStyle "Footnote Reference", "Carlito", 9, -1, -999, -1, -999, -999, -999, -1, 0, "Default Paragraph Font", 16711680
    AuditOneStyle "BookHyperlink", "Carlito", 9, -1, -999, -1, -999, -999, -999, 0, 0, "Default Paragraph Font", 8388608
    AuditOneStyle "Selah", "Carlito", 9, -1, -999, -1, -999, -999, -999, 0, 0, "Default Paragraph Font", -16777216
    AuditOneStyle "EmphasisBlack", "Carlito", 9, -1, -999, -1, -999, -999, -999, -1, 0, "Default Paragraph Font", -16777216
    AuditOneStyle "EmphasisRed", "Carlito", 9, -1, -999, -1, -999, -999, -999, -1, 0, "Default Paragraph Font", 128
    AuditOneStyle "Words of Jesus", "Carlito", 9, -1, -999, -1, -999, -999, -999, 0, 0, "Default Paragraph Font", 128
    AuditOneStyle "Chapter Verse marker", "Noto Sans", 5, -1, -999, -1, -999, -999, -999, -1, 0, "Default Paragraph Font", 42495
    AuditOneStyle "Verse marker", "Noto Sans", 8, -1, -999, -1, -999, -999, -999, -1, 0, "Default Paragraph Font", 7915600

    ' -- Existence verified bucket is currently empty; all dumped styles have
    ' been promoted to bucket 1. Reserved here for future styles awaiting
    ' DumpStyleProperties capture (e.g. Chapter Verse marker, Verse marker
    ' pending dumps per 2026-05-11 item 1).

    ' -- Not yet created bucket retired 2026-05-17 (section 16 / Code_review 2026-05-16.md).
    '    BodyTextContinuation / AppendixTitle / AppendixBody removed from the
    '    approved array; Define routines for Appendix* remain in
    '    basFixDocxRoutines.bas as dormant code if the work is ever revived.

    ' -- Tab stops verified (per-style explicit tab-stop validation) -----------------------------
    Print #m_TaxFile, ""
    Print #m_TaxFile, "-- Tab stops verified --"
    AuditStyleTabs "TheFooters", _
        Array(7.2, wdAlignTabLeft, wdTabLeaderSpaces)
    AuditStyleTabs "AuthorListItem", _
        Array(36, wdAlignTabLeft, wdTabLeaderSpaces)
    AuditStyleTabs "AuthorListItemTab", _
        Array(144, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(252, wdAlignTabLeft, wdTabLeaderSpaces)
    AuditStyleTabs "AuthorBookRef", _
        Array(36, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(378, wdAlignTabRight, wdTabLeaderDots)
    AuditStyleTabs "AuthorBookRefHeader", _
        Array(381.6, wdAlignTabRight, wdTabLeaderSpaces)
    AuditStyleTabs "ContentsRef", _
        Array(378, wdAlignTabRight, wdTabLeaderDots)
    AuditStyleTabs "AuthorBookSections", _
        Array(378, wdAlignTabRight, wdTabLeaderDots)
    AuditStyleTabs "BibleIndexList", _
        Array(172.8, wdAlignTabRight, wdTabLeaderDots)
    AuditStyleTabs "ParallelText", _
        Array(7.2, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(57.6, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(108, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(158.4, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(208.8, wdAlignTabLeft, wdTabLeaderSpaces), _
        Array(259.2, wdAlignTabLeft, wdTabLeaderSpaces)

    Print #m_TaxFile, ""
    Print #m_TaxFile, String(72, "=")
    Print #m_TaxFile, "Summary: " & m_TaxPass & " PASS   " & m_TaxFail & " FAIL"
    Print #m_TaxFile, "=== End Style Taxonomy Audit ==="

    Close #m_TaxFile
    m_TaxFile = 0

    Debug.Print "RUN_TAXONOMY_STYLES: " & m_TaxPass & " PASS  " & m_TaxFail & " FAIL  -> " & sPath
    Debug.Print "Style Taxonomy Audit complete." & vbCrLf & _
           m_TaxPass & " PASS   " & m_TaxFail & " FAIL" & vbCrLf & _
           "Report: rpt\StyleTaxonomyAudit.txt"; " ["; "RUN_TAXONOMY_STYLES"; "]"

PROC_EXIT:
    If m_TaxFile > 0 Then Close #m_TaxFile
    m_TaxFile = 0
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
           ") in procedure RUN_TAXONOMY_STYLES of Module basTEST_aeBibleConfig"
    Resume PROC_EXIT
End Sub

'------------------------------------------------------------------------------
' AuditOneStyle  (Private)
' Checks one style against expected values; writes Result to open report file.
' Called only by RUN_TAXONOMY_STYLES.
'------------------------------------------------------------------------------
Private Sub AuditOneStyle(ByVal sName As String, _
                          ByVal sExpFont As String, _
                          ByVal dExpSize As Double, _
                          ByVal lExpAlign As Long, _
                          ByVal dExpFirstIndent As Double, _
                          ByVal lExpLineRule As Long, _
                          ByVal dExpLineSpacing As Double, _
                          ByVal dExpSpaceBefore As Double, _
                          ByVal dExpSpaceAfter As Double, _
                          Optional ByVal vExpBold As Variant = -2, _
                          Optional ByVal vExpItalic As Variant = -2, _
                          Optional ByVal sExpBaseStyle As String = "<skip>", _
                          Optional ByVal vExpColor As Variant = -2)
    On Error GoTo PROC_ERR
    Dim oStyle  As Word.Style
    Dim bPass   As Boolean
    Dim sDetail As String

    On Error Resume Next
    Set oStyle = ActiveDocument.Styles(sName)
    On Error GoTo PROC_ERR

    If oStyle Is Nothing Then
        Print #m_TaxFile, "FAIL  " & sName
        Print #m_TaxFile, "      NOT FOUND in document"
        m_TaxFail = m_TaxFail + 1
        GoTo PROC_EXIT
    End If

    bPass = True
    sDetail = ""

    If sExpFont <> "" Then
        If oStyle.Font.Name <> sExpFont Then
            bPass = False
            sDetail = sDetail & "      Font     : expected """ & sExpFont & _
                      """ got """ & oStyle.Font.Name & """" & vbCrLf
        End If
    End If

    If dExpSize <> 0 Then
        If oStyle.Font.Size <> dExpSize Then
            bPass = False
            sDetail = sDetail & "      Size     : expected " & dExpSize & _
                      " got " & oStyle.Font.Size & vbCrLf
        End If
    End If

    If lExpAlign <> -1 Then
        If oStyle.ParagraphFormat.Alignment <> lExpAlign Then
            bPass = False
            sDetail = sDetail & "      Alignment: expected " & lExpAlign & _
                      " got " & oStyle.ParagraphFormat.Alignment & vbCrLf
        End If
    End If

    If dExpFirstIndent <> -999 Then
        If Abs(oStyle.ParagraphFormat.FirstLineIndent - dExpFirstIndent) > 0.1 Then
            bPass = False
            sDetail = sDetail & "      Indent   : expected " & dExpFirstIndent & _
                      " got " & oStyle.ParagraphFormat.FirstLineIndent & vbCrLf
        End If
    End If

    If lExpLineRule <> -1 Then
        If oStyle.ParagraphFormat.LineSpacingRule <> lExpLineRule Then
            bPass = False
            sDetail = sDetail & "      LineRule : expected " & lExpLineRule & _
                      " got " & oStyle.ParagraphFormat.LineSpacingRule & vbCrLf
        End If
    End If

    If dExpLineSpacing <> -999 Then
        If Abs(oStyle.ParagraphFormat.LineSpacing - dExpLineSpacing) > 0.1 Then
            bPass = False
            sDetail = sDetail & "      LineSpacing: expected " & dExpLineSpacing & _
                      "pt got " & oStyle.ParagraphFormat.LineSpacing & "pt" & vbCrLf
        End If
    End If

    If dExpSpaceBefore <> -999 Then
        If Abs(oStyle.ParagraphFormat.SpaceBefore - dExpSpaceBefore) > 0.1 Then
            bPass = False
            sDetail = sDetail & "      SpaceBef : expected " & dExpSpaceBefore & _
                      " got " & oStyle.ParagraphFormat.SpaceBefore & vbCrLf
        End If
    End If

    If dExpSpaceAfter <> -999 Then
        If Abs(oStyle.ParagraphFormat.SpaceAfter - dExpSpaceAfter) > 0.1 Then
            bPass = False
            sDetail = sDetail & "      SpaceAft : expected " & dExpSpaceAfter & _
                      " got " & oStyle.ParagraphFormat.SpaceAfter & vbCrLf
        End If
    End If

    If CLng(vExpBold) <> -2 Then
        If oStyle.Font.Bold <> CLng(vExpBold) Then
            bPass = False
            sDetail = sDetail & "      Bold     : expected " & CLng(vExpBold) & _
                      " got " & oStyle.Font.Bold & vbCrLf
        End If
    End If

    If CLng(vExpItalic) <> -2 Then
        If oStyle.Font.Italic <> CLng(vExpItalic) Then
            bPass = False
            sDetail = sDetail & "      Italic   : expected " & CLng(vExpItalic) & _
                      " got " & oStyle.Font.Italic & vbCrLf
        End If
    End If

    If CLng(vExpColor) <> -2 Then
        If oStyle.Font.Color <> CLng(vExpColor) Then
            bPass = False
            sDetail = sDetail & "      Color    : expected " & CLng(vExpColor) & _
                      " got " & oStyle.Font.Color & vbCrLf
        End If
    End If

    If sExpBaseStyle <> "<skip>" Then
        Dim sActualBase As String
        On Error Resume Next
        sActualBase = oStyle.BaseStyle
        On Error GoTo PROC_ERR
        If sActualBase <> sExpBaseStyle Then
            bPass = False
            sDetail = sDetail & "      BaseStyle: expected """ & sExpBaseStyle & _
                      """ got """ & sActualBase & """" & vbCrLf
        End If
    End If

    If bPass Then
        Print #m_TaxFile, "PASS  " & sName
        m_TaxPass = m_TaxPass + 1
    Else
        Print #m_TaxFile, "FAIL  " & sName
        If Len(sDetail) >= 2 Then _
            Print #m_TaxFile, Left(sDetail, Len(sDetail) - 2)
        m_TaxFail = m_TaxFail + 1
    End If

PROC_EXIT:
    Set oStyle = Nothing
    Exit Sub
PROC_ERR:
    Print #m_TaxFile, "ERROR " & sName & " -- Erl=" & Erl & _
          "  Err=" & Err.Number & "  " & Err.Description
    m_TaxFail = m_TaxFail + 1
    Resume PROC_EXIT
End Sub

'------------------------------------------------------------------------------
' AuditStyleTabs  (Public)
' Validates a paragraph style's explicit tab-stop list against expected specs.
' Each ParamArray element is a 3-element Array(Position, Alignment, Leader).
' Pass with no expected entries to assert "no explicit tab stops".
'
' Output channel matches AuditOneStyle: writes via Print #m_TaxFile and
' increments m_TaxPass / m_TaxFail. Result lines tagged "(TabStops)" so
' they don't collide with AuditOneStyle entries on the same style name.
'
' Position tolerance: 0.1 pt (Word stores tab positions as Double).
'
' Called only by RUN_TAXONOMY_STYLES.
'------------------------------------------------------------------------------
Public Sub AuditStyleTabs(ByVal sName As String, ParamArray expected() As Variant)
    On Error GoTo PROC_ERR
    Dim oStyle As Word.Style
    Dim bPass As Boolean
    Dim sDetail As String

    On Error Resume Next
    Set oStyle = ActiveDocument.Styles(sName)
    On Error GoTo PROC_ERR

    If oStyle Is Nothing Then
        Print #m_TaxFile, "FAIL  " & sName & " (TabStops)"
        Print #m_TaxFile, "      NOT FOUND in document"
        m_TaxFail = m_TaxFail + 1
        GoTo PROC_EXIT
    End If

    ' Compute expected Count - empty ParamArray has LBound > UBound in VBA.
    Dim expCount As Long
    If LBound(expected) > UBound(expected) Then
        expCount = 0
    Else
        expCount = UBound(expected) - LBound(expected) + 1
    End If

    Dim actCount As Long
    actCount = oStyle.ParagraphFormat.TabStops.Count

    bPass = True
    sDetail = ""

    If actCount <> expCount Then
        bPass = False
        sDetail = sDetail & "      Count    : expected " & expCount & _
                  " got " & actCount & vbCrLf
    Else
        Dim i As Long
        Dim ts As Word.TabStop
        Dim spec As Variant
        Dim expPos As Double, expAlign As Long, expLeader As Long
        For i = 0 To expCount - 1
            spec = expected(LBound(expected) + i)
            expPos = CDbl(spec(0))
            expAlign = CLng(spec(1))
            expLeader = CLng(spec(2))

            Set ts = oStyle.ParagraphFormat.TabStops(i + 1)

            If Abs(ts.Position - expPos) > 0.1 Then
                bPass = False
                sDetail = sDetail & "      Tab " & (i + 1) & _
                          " Position: expected " & expPos & _
                          " got " & ts.Position & vbCrLf
            End If
            If ts.Alignment <> expAlign Then
                bPass = False
                sDetail = sDetail & "      Tab " & (i + 1) & _
                          " Align   : expected " & TabAlignName(expAlign) & _
                          " got " & TabAlignName(ts.Alignment) & vbCrLf
            End If
            If ts.Leader <> expLeader Then
                bPass = False
                sDetail = sDetail & "      Tab " & (i + 1) & _
                          " Leader  : expected " & TabLeaderName(expLeader) & _
                          " got " & TabLeaderName(ts.Leader) & vbCrLf
            End If
        Next i
    End If

    If bPass Then
        Print #m_TaxFile, "PASS  " & sName & " (TabStops)"
        m_TaxPass = m_TaxPass + 1
    Else
        Print #m_TaxFile, "FAIL  " & sName & " (TabStops)"
        If Len(sDetail) >= 2 Then _
            Print #m_TaxFile, Left(sDetail, Len(sDetail) - 2)
        m_TaxFail = m_TaxFail + 1
    End If

PROC_EXIT:
    Set oStyle = Nothing
    Exit Sub
PROC_ERR:
    Print #m_TaxFile, "ERROR " & sName & " (TabStops) -- Erl=" & Erl & _
          "  Err=" & Err.Number & "  " & Err.Description
    m_TaxFail = m_TaxFail + 1
    Resume PROC_EXIT
End Sub

'STAGE 0 - FINAL GOAL (redefined)
'
'Stage 0 is complete when:
'1. All BODY text uses a print-safe (free) font
'2. All TITLE/SERIF text uses a print-safe (free) serif font
'3. Layout shift is minimized (hyphenation preserved as much as possible)
'4. No direct overrides interfere with future layout tuning
'5. Screen-only fonts (Word defaults) are eliminated from print paths

'-> Replacement for Calibri (Body)
'similar metrics
'similar line length
'Minimal reflow
'Best candidate:
'
'-> Carlito
'Property    Value
'License Open (Google / SIL OFL)
'Metric compatibility - Designed to match Calibri
'Hyphenation impact  Minimal

'-> Replacement for Times New Roman (Serif)
'classic book serif
'Close metrics
'stable print behavior
'Best candidates:
'Option A (closest match):
'
'-> Liberation Serif
'Property    Value
'Metric compatibility - Times-compatible
'License Open (SIL)
'Layout shift    Minimal

