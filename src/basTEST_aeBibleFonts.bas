Attribute VB_Name = "basTEST_aeBibleFonts"
Option Explicit
Option Compare Text
Option Private Module

' Classification: font/style audit and maintenance utilities.
'   Not used by runtime ribbon navigation.

Public Const MODULE_NOT_EMPTY_DUMMY As String = vbNullString

Public Sub CheckOpenFontsWithDownloads()
    On Error GoTo PROC_ERR
    Dim fontList As Variant
    Dim fontName As Variant
    Dim fontStatus As String
    Dim InstalledFonts As String
    Dim MissingFonts As String
    Dim DownloadLinks As String
    Dim FontInstalled As Boolean
    Dim FontURL As String

    ' Array of open-source fonts and their download URLs
    fontList = Array( _
        Array("Libre Franklin", "https://fonts.google.com/specimen/Libre+Franklin"), _
        Array("Noto Sans", "https://fonts.google.com/specimen/Noto+Sans"), _
        Array("Roboto", "https://fonts.google.com/specimen/Roboto"), _
        Array("Libre Baskerville", "https://fonts.google.com/specimen/Libre+Baskerville"), _
        Array("Source Sans 3", "https://fonts.google.com/specimen/Source+Sans+3") _
    )

    InstalledFonts = ""
    MissingFonts = ""
    DownloadLinks = ""

    Dim i As Integer
    For i = LBound(fontList) To UBound(fontList)
        fontName = fontList(i)(0)
        FontURL = fontList(i)(1)
        FontInstalled = IsFontInstalled(CStr(fontName))

        If FontInstalled Then
            InstalledFonts = InstalledFonts & "> " & fontName & vbCrLf
        Else
            MissingFonts = MissingFonts & "X " & fontName & vbCrLf
            DownloadLinks = DownloadLinks & fontName & ": " & FontURL & vbCrLf
        End If
    Next i

    'MsgBox "Open Font Availability Report:" & vbCrLf & vbCrLf & _
           "Installed Fonts:" & vbCrLf & InstalledFonts & vbCrLf & _
           "Missing Fonts:" & vbCrLf & MissingFonts & _
           IIf(DownloadLinks <> "", vbCrLf & "Download Missing Fonts:" & vbCrLf & DownloadLinks, ""), _
           vbInformation, "Open Font Check"
    Debug.Print "Open Font Availability Report:" & vbCrLf & vbCrLf & _
           "Installed Fonts:" & vbCrLf & InstalledFonts & vbCrLf & _
           "Missing Fonts:" & vbCrLf & MissingFonts & _
           IIf(DownloadLinks <> "", vbCrLf & "Download Missing Fonts:" & vbCrLf & DownloadLinks, "")

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure CheckOpenFontsWithDownloads of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Private Function IsFontInstalled(fontName As String) As Boolean
    On Error GoTo PROC_ERR
    Dim TestDoc As Document
    Dim testRange As Word.Range
    On Error Resume Next
    Set TestDoc = Documents.Add(Visible:=False)
    Set testRange = TestDoc.Content
    testRange.Text = "Test"
    testRange.Font.Name = fontName
    IsFontInstalled = (testRange.Font.Name = fontName)
    TestDoc.Close SaveChanges:=False
    On Error GoTo 0
    On Error GoTo PROC_ERR

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure IsFontInstalled of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Function

Public Sub CreateEmphasisBlackStyle()
    On Error GoTo PROC_ERR
    Dim charStyle As Word.Style

    ' Check if the style already exists
    On Error Resume Next
    Set charStyle = ActiveDocument.Styles("EmphasisBlack")
    On Error GoTo 0
    On Error GoTo PROC_ERR

    ' If the style doesn't exist, create it
    If charStyle Is Nothing Then
        Set charStyle = ActiveDocument.Styles.Add(name:="EmphasisBlack", Type:=wdStyleTypeCharacter)
    End If

    ' Apply formatting
    With charStyle.Font
        .Name = "Arial Black"
        .Size = 8
        .Bold = True
    End With

    ' Add to style gallery
    charStyle.Priority = 1

    charStyle.QuickStyle = True

    Debug.Print "Character style 'EmphasisBlack' created and added to the Style Gallery."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure CreateEmphasisBlackStyle of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub AuditStyleUsage_Footnote()
    On Error GoTo PROC_ERR
    Dim r As Word.Range, hitCount As Long
    Dim logBuffer As String

    logBuffer = "=== Audit: Style Usage for ->Footnote<- ===" & vbCrLf

    Set r = ActiveDocument.Content
    With r.Find
        .ClearFormatting
        .Style = ActiveDocument.Styles("Footnote")
        .Text = ""
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            hitCount = hitCount + 1
            logBuffer = logBuffer & "* Style hit at Char " & r.Start & " - ->" & Left(r.Text, 40) & "...<-" & vbCrLf
            r.Start = r.Start + 1
            r.End = ActiveDocument.Content.End
        Loop
    End With

    logBuffer = logBuffer & vbCrLf & "Total ->Footnote<- style instances: " & hitCount
    Debug.Print logBuffer
    Debug.Print "Audit complete. See Immediate Window for details."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure AuditStyleUsage_Footnote of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub RedefineFootnoteStyle_NotoSans()
    On Error GoTo PROC_ERR
    Dim s As Word.Style
    Set s = ActiveDocument.Styles("Footnote")

    With s.Font
        .Name = "Noto Sans"
        .Size = 8
        .Bold = True
        .Italic = False
        .Underline = wdUnderlineNone
        .Color = wdColorAutomatic
    End With

    Debug.Print "->Footnote<- style updated to Noto Sans, 7pt."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure RedefineFootnoteStyle_NotoSans of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub AuditStyleUsage_FootnoteNormal()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim hitCount As Long
    Dim logBuffer As String

    logBuffer = "=== Audit: Paragraph Style Usage for 'Footnote normal' ===" & vbCrLf

    For Each para In ActiveDocument.Paragraphs
        If para.Style = ActiveDocument.Styles("Footnote normal") Then
            hitCount = hitCount + 1
            logBuffer = logBuffer & "* Paragraph at Char " & para.Range.Start & " -> """ & _
            Replace(Left(para.Range.Text, 40), vbCr, "") & "...""" & vbCrLf
        End If
    Next para

    logBuffer = logBuffer & vbCrLf & "Total 'Footnote normal' style instances: " & hitCount
    Debug.Print logBuffer
    Debug.Print "Audit complete. See Immediate Window for details."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure AuditStyleUsage_FootnoteNormal of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub RedefineFootnoteNormalStyle_NotoSans()
    On Error GoTo PROC_ERR
    Dim s As Word.Style
    Set s = ActiveDocument.Styles("Footnote normal")

    With s.Font
        .Name = "Noto Sans"
        .Size = 7
        .Bold = False
        .Italic = False
        .Underline = wdUnderlineNone
        .Color = wdColorAutomatic
    End With

    Debug.Print "'Footnote normal' style updated to Noto Sans, 7pt."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure RedefineFootnoteNormalStyle_NotoSans of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub AuditStyleUsage_PictureCaption()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim hitCount As Long
    Dim logBuffer As String
    Dim s As Word.Style

    logBuffer = "=== Audit: Paragraph Style Usage for 'Picture Caption' ===" & vbCrLf

    On Error Resume Next
    Set s = ActiveDocument.Styles("Picture Caption")
    On Error GoTo 0
    On Error GoTo PROC_ERR

    If s Is Nothing Then
        Debug.Print "Style 'Picture Caption' not found in this document."
        GoTo PROC_EXIT
    End If

    For Each para In ActiveDocument.Paragraphs
        If para.Style = s Then
            hitCount = hitCount + 1
            logBuffer = logBuffer & "* Paragraph at Char " & para.Range.Start & " -> """ & _
                Replace(Left(para.Range.Text, 40), vbCr, "") & "...""" & vbCrLf
        End If
    Next para

    logBuffer = logBuffer & vbCrLf & "Total 'Picture Caption' style instances: " & hitCount
    Debug.Print logBuffer
    Debug.Print "Audit complete. See Immediate Window for details."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure AuditStyleUsage_PictureCaption of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub RedefinePictureCaptionStyle_NotoSans()
    On Error GoTo PROC_ERR
    Dim s As Word.Style
    On Error Resume Next
    Set s = ActiveDocument.Styles("Picture Caption")
    On Error GoTo 0
    On Error GoTo PROC_ERR

    If s Is Nothing Then
        Debug.Print "'Picture Caption' style not found in this document."
        GoTo PROC_EXIT
    End If

    With s.Font
        .Name = "Noto Sans"
        .Size = 9
        .Bold = False
        .Italic = False
        .Underline = wdUnderlineNone
        .Color = wdColorAutomatic
    End With

    Debug.Print "'Picture Caption' style updated to Noto Sans, 9pt."
    Debug.Print "'Picture Caption' style redefined to Noto Sans, 9pt."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure RedefinePictureCaptionStyle_NotoSans of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub Identify_ArialUnicodeMS_Paragraphs()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim paraIndex As Long
    Dim secIndex As Long
    Dim hfIndex As Long
    Dim hfTypes As Variant
    Dim hfKind As Variant
    Dim logBuffer As String
    Dim sec As Word.Section
    Dim hf As HeaderFooter
    Dim fontName As String

    logBuffer = "=== Arial Unicode MS Paragraph Identification ===" & vbCrLf

    ' Scan body
    paraIndex = 0
    For Each para In ActiveDocument.Paragraphs
        paraIndex = paraIndex + 1
        fontName = para.Range.Characters(1).Font.Name
        If fontName = "Arial Unicode MS" Then
            logBuffer = logBuffer & "[Body] Para #" & paraIndex & " - Style: " & para.Style & vbCrLf
            logBuffer = logBuffer & "Text: " & Left(para.Range.Text, 120) & vbCrLf & vbCrLf
        End If
    Next para

    ' Header/footer types
    hfTypes = Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)

    ' Scan headers/footers
    secIndex = 0
    For Each sec In ActiveDocument.Sections
        secIndex = secIndex + 1
        For Each hfKind In hfTypes
            Set hf = sec.Headers(hfKind)
            If hf.Exists Then
                paraIndex = 0
                For Each para In hf.Range.Paragraphs
                    paraIndex = paraIndex + 1
                    fontName = para.Range.Characters(1).Font.Name
                    If fontName = "Arial Unicode MS" Then
                        logBuffer = logBuffer & "[Header] Sec " & secIndex & ", Type " & hfKind & ", Para #" & paraIndex & vbCrLf
                        logBuffer = logBuffer & "Style: " & para.Style & vbCrLf
                        logBuffer = logBuffer & "Text: " & Left(para.Range.Text, 120) & vbCrLf & vbCrLf
                    End If
                Next
            End If
            Set hf = sec.Footers(hfKind)
            If hf.Exists Then
                paraIndex = 0
                For Each para In hf.Range.Paragraphs
                    paraIndex = paraIndex + 1
                    fontName = para.Range.Characters(1).Font.Name
                    If fontName = "Arial Unicode MS" Then
                        logBuffer = logBuffer & "[Footer] Sec " & secIndex & ", Type " & hfKind & ", Para #" & paraIndex & vbCrLf
                        logBuffer = logBuffer & "Style: " & para.Style & vbCrLf
                        logBuffer = logBuffer & "Text: " & Left(para.Range.Text, 120) & vbCrLf & vbCrLf
                    End If
                Next
            End If
        Next hfKind
    Next sec

    Debug.Print logBuffer
    Debug.Print "Arial Unicode MS detection complete. See Immediate Window."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure Identify_ArialUnicodeMS_Paragraphs of Module basTEST_aeBibleFonts"
    Resume PROC_EXIT
End Sub

Public Sub FindParagraphsUsingFont(targetFont As String)
    Dim p As Word.Paragraph
    Dim rng As Word.Range
    Dim paraFont As String
    Dim Count As Long

    Debug.Print "=== Paragraphs Using Font: " & targetFont & " ==="

    For Each p In ActiveDocument.Paragraphs
        Set rng = p.Range
        paraFont = rng.Font.Name

        'Check effective font
        If StrComp(paraFont, targetFont, vbTextCompare) = 0 Then
            Count = Count + 1
            Debug.Print Count & ". Sec " & rng.Sections(1).index & _
                        ", Para " & p.Range.ListFormat.ListString & _
                        "  |  """ & Left$(Trim$(rng.Text), 80) & """"
        End If
    Next p

    Debug.Print "=== Total paragraphs found: " & Count & " ==="
End Sub

Public Sub AuditFontUsage_ParagraphsAndHeadersFooters()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim fontMap As Object
    Dim fName As String
    Dim keyVar As Variant
    Dim logBuffer As String
    Dim sec As Word.Section
    Dim hf As HeaderFooter
    Dim hfTypes As Variant
    Dim hfKind As Variant

    Set fontMap = CreateObject("Scripting.Dictionary")

    ' Scan body paragraphs
    For Each para In ActiveDocument.Paragraphs
        fName = para.Range.Characters(1).Font.Name
        If Not fontMap.Exists(fName) Then
            fontMap.Add fName, 1
        Else
            fontMap(fName) = fontMap(fName) + 1
        End If
    Next para

    ' Define header/footer types
    hfTypes = Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)

    ' Scan header/footer paragraphs
    For Each sec In ActiveDocument.Sections
        For Each hfKind In hfTypes
            Set hf = sec.Headers(hfKind)
            If hf.Exists Then
                For Each para In hf.Range.Paragraphs
                    fName = para.Range.Characters(1).Font.Name
                    If Not fontMap.Exists(fName) Then
                        fontMap.Add fName, 1
                    Else
                        fontMap(fName) = fontMap(fName) + 1
                    End If
                Next para
            End If

            Set hf = sec.Footers(hfKind)
            If hf.Exists Then
                For Each para In hf.Range.Paragraphs
                    fName = para.Range.Characters(1).Font.Name
                    If Not fontMap.Exists(fName) Then
                        fontMap.Add fName, 1
                    Else
                        fontMap(fName) = fontMap(fName) + 1
                    End If
                Next para
            End If
        Next hfKind
    Next sec

    ' Output results
    logBuffer = "=== Font Usage Across Body, Headers, and Footers ===" & vbCrLf
    For Each keyVar In fontMap.Keys
        logBuffer = logBuffer & "- " & keyVar & ": " & fontMap(keyVar) & " paragraph(s)" & vbCrLf
    Next

    Debug.Print logBuffer
    Debug.Print "Full font audit complete. See Immediate Window."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure AuditFontUsage_ParagraphsAndHeadersFooters of Module Module1"
    Resume PROC_EXIT
End Sub

Public Sub FindParagraphsByFirstCharFont_BodyHeadersFooters(targetFont As String)
    Dim para As Word.Paragraph
    Dim sec As Word.Section
    Dim hf As HeaderFooter
    Dim hfTypes As Variant
    Dim hfKind As Variant
    Dim Count As Long
    Dim fName As String
    Dim snippet As String
    Dim token As String
    Dim pg As Long
    Dim startPos As Long

    Debug.Print "=== Paragraphs whose FIRST CHARACTER is font: " & targetFont & " ==="

    hfTypes = Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)

    '-----------------------------
    ' BODY PARAGRAPHS
    '-----------------------------
    For Each para In ActiveDocument.Paragraphs
        fName = para.Range.Characters(1).Font.Name

        If StrComp(fName, targetFont, vbTextCompare) = 0 Then
            Count = Count + 1

            ' Unique search token
            token = "@@FONT_HIT_" & Format(Count, "000") & "@@"

            ' Clean snippet
            snippet = CleanSnippet(para.Range.Text)

            ' Page number
            pg = para.Range.Information(wdActiveEndPageNumber)

            ' Absolute position
            startPos = para.Range.Start

            Debug.Print token & _
                        " | Body" & _
                        " | Sec " & para.Range.Sections(1).index & _
                        " | Pg " & pg & _
                        " | Pos " & startPos & _
                        " | """ & snippet & """"
        End If
    Next para

    '-----------------------------
    ' HEADERS / FOOTERS
    '-----------------------------
    For Each sec In ActiveDocument.Sections
        For Each hfKind In hfTypes

            ' Headers
            Set hf = sec.Headers(hfKind)
            If hf.Exists Then
                For Each para In hf.Range.Paragraphs
                    fName = para.Range.Characters(1).Font.Name
                    If StrComp(fName, targetFont, vbTextCompare) = 0 Then
                        Count = Count + 1
                        token = "@@FONT_HIT_" & Format(Count, "000") & "@@"
                        snippet = CleanSnippet(para.Range.Text)
                        pg = para.Range.Information(wdActiveEndPageNumber)
                        startPos = para.Range.Start

                        Debug.Print token & _
                                    " | Header-" & HeaderFooterLabel(hfKind) & _
                                    " | Sec " & sec.index & _
                                    " | Pg " & pg & _
                                    " | Pos " & startPos & _
                                    " | """ & snippet & """"
                    End If
                Next para
            End If

            ' Footers
            Set hf = sec.Footers(hfKind)
            If hf.Exists Then
                For Each para In hf.Range.Paragraphs
                    fName = para.Range.Characters(1).Font.Name
                    If StrComp(fName, targetFont, vbTextCompare) = 0 Then
                        Count = Count + 1
                        token = "@@FONT_HIT_" & Format(Count, "000") & "@@"
                        snippet = CleanSnippet(para.Range.Text)
                        pg = para.Range.Information(wdActiveEndPageNumber)
                        startPos = para.Range.Start

                        Debug.Print token & _
                                    " | Footer-" & HeaderFooterLabel(hfKind) & _
                                    " | Sec " & sec.index & _
                                    " | Pg " & pg & _
                                    " | Pos " & startPos & _
                                    " | """ & snippet & """"
                    End If
                Next para
            End If

        Next hfKind
    Next sec

    Debug.Print "=== Total paragraphs found: " & Count & " ==="
End Sub

Private Function HeaderFooterLabel(ByVal kind As WdHeaderFooterIndex) As String
    Select Case kind
        Case wdHeaderFooterPrimary:   HeaderFooterLabel = "Primary"
        Case wdHeaderFooterFirstPage: HeaderFooterLabel = "FirstPage"
        Case wdHeaderFooterEvenPages: HeaderFooterLabel = "EvenPages"
        Case Else:                    HeaderFooterLabel = "Other"
    End Select
End Function

Private Function CleanSnippet(t As String) As String
    Dim s As String
    s = Trim$(t)

    ' Remove page breaks, CR/LF, control chars
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(12), " ") ' page break
    s = Replace(s, ChrW(&HB), " ")  ' vertical tab
    s = Replace(s, ChrW(&H2028), " ") ' line sep
    s = Replace(s, ChrW(&H2029), " ") ' paragraph sep

    ' Collapse multiple spaces
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    CleanSnippet = s
End Function

Public Sub GoToCharPos(ByVal pos As Long)
    ActiveDocument.Range(pos, pos).Select
End Sub

Public Sub Find_Aptos_Body_Effectively()
    Dim p As Word.Paragraph
    Dim r As Word.Range

    For Each p In ActiveDocument.Paragraphs
        Set r = p.Range

        ' Theme-based detection
        If Left(r.Font.Name, 1) = "+" Then
            Debug.Print "THEME FONT FOUND: " & r.Font.Name & _
                        " | " & Trim(Left(r.Text, 80))

        ' Visual detection fallback
        ElseIf InStr(1, r.Font.Name, "Aptos", vbTextCompare) > 0 Then
            Debug.Print "APTOS RESOLVED FONT: " & r.Font.Name & _
                        " | " & Trim(Left(r.Text, 80))
        End If
    Next p
End Sub

Public Sub Inspect_Aptos_Sources()
    Dim p As Word.Paragraph
    Dim r As Word.Range
    Dim StyleName As String
    Dim fontName As String
    Dim i As Long

    Debug.Print "=========================================="
    Debug.Print " APTOS SOURCE INSPECTOR"
    Debug.Print "=========================================="

    i = 0
    For Each p In ActiveDocument.Paragraphs

        Set r = p.Range
        fontName = r.Font.Name
        StyleName = p.Style

        If InStr(1, fontName, "Aptos", vbTextCompare) > 0 _
           Or Left(fontName, 1) = "+" Then
            i = i + 1

            Debug.Print "----------------------------------"
            Debug.Print "HIT #" & i
            Debug.Print "Text: " & CleanText(r.Text)
            Debug.Print "Font.Name: " & fontName
            Debug.Print "Style: " & StyleName
            Debug.Print "Style Font: " & p.Style.Font.Name

            On Error Resume Next
            Debug.Print "Style Font Size: " & p.Style.Font.Size
            On Error GoTo 0
        End If
    Next p

    Debug.Print "=========================================="
    Debug.Print "Total Aptos-related hits: " & i
    Debug.Print "=========================================="
End Sub

Private Function CleanText(s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(11), " ")
    CleanText = Trim(Left(s, 120))
End Function

Public Sub Check_Aptos_Is_Real_Or_Display()
    Dim p As Word.Paragraph
    Dim realHits As Long

    For Each p In ActiveDocument.Paragraphs
        If p.Range.Font.Name = "Aptos" Then
            realHits = realHits + 1
            Debug.Print "REAL APTOS: " & Left(p.Range.Text, 80)
        End If
    Next p

    Debug.Print "REAL stored Aptos hits: " & realHits
End Sub

'==============================================================================
' AuditFontsUsage
'==============================================================================
' List all fonts used in the docx and track problem fonts
' Arial / Times New Roman
'
' Usage:
'   AuditFontsUsage "ArialTimes"           ' immediate and docx
'   AuditFontsUsage "ArialTimes", True     ' rpt\ file, docx and immediate
'==============================================================================
Public Sub AuditFontsUsage(ByVal sFontsUsage As String, _
                               Optional ByVal bWriteFile As Boolean = False)
    On Error GoTo PROC_ERR

    Dim oDoc As Document
    Dim oStory As Word.Range
    Dim oPara As Word.Paragraph
    Dim oRng As Word.Range
    Dim dictFonts As Object
    Dim dictHits As Object
    Dim sFont As String
    Dim sKey As String
    Dim sText As String
    Dim sStyle As String
    Dim sReport As String
    Dim vKey As Variant

    Set oDoc = ActiveDocument
    Set dictFonts = Nothing
    Set dictHits = Nothing

    Set dictFonts = CreateObject("Scripting.Dictionary")
    Set dictHits = CreateObject("Scripting.Dictionary")

    Application.ScreenUpdating = False
    Application.StatusBar = "Scanning fonts..."

    '=========================================================
    ' SCAN STORIES
    '=========================================================
    For Each oStory In oDoc.StoryRanges
        Set oRng = oStory
        Do
            For Each oPara In oRng.Paragraphs
                sFont = Trim$(oPara.Range.Font.Name)

                If Len(sFont) > 0 Then
                    sKey = UCase$(sFont)

                    If Not dictFonts.Exists(sKey) Then
                        dictFonts.Add sKey, sFont
                    End If

                    '-----------------------------------------
                    ' Track problem fonts only
                    '-----------------------------------------
                    If sKey = "ARIAL" _
                    Or sKey = "TIMES NEW ROMAN" Then

                        sStyle = ""

                        On Error Resume Next
                        sStyle = CStr(oPara.Range.Style)
                        On Error GoTo PROC_ERR

                        sText = CleanSnippetShort(oPara.Range.Text)
                        If Not dictHits.Exists(sKey) Then
                            dictHits.Add sKey, ""
                        End If

                        dictHits(sKey) = _
                            dictHits(sKey) & _
                            "Page " & _
                            oPara.Range.Information( _
                                wdActiveEndAdjustedPageNumber) & _
                            " | Style: " & sStyle & _
                            " | " & sText & vbCrLf
                    End If
                End If
            Next oPara
            Set oRng = oRng.NextStoryRange
        Loop Until oRng Is Nothing
    Next oStory

    '=========================================================
    ' BUILD REPORT
    '=========================================================

    sReport = ""
    sReport = sReport & "FONTS USED IN DOCUMENT" & vbCrLf
    sReport = sReport & String(50, "=") & vbCrLf & vbCrLf

    For Each vKey In SortedKeys(dictFonts)
        sReport = sReport & dictFonts(vKey) & vbCrLf
    Next vKey

    sReport = sReport & vbCrLf & vbCrLf
    sReport = sReport & "ARIAL / TIMES NEW ROMAN USAGE" & vbCrLf
    sReport = sReport & String(50, "=") & vbCrLf & vbCrLf
    Debug.Print sReport

    If dictHits.Exists("ARIAL") Then
        sReport = sReport & _
            "ARIAL" & vbCrLf & _
            String(20, "-") & vbCrLf & _
            dictHits("ARIAL") & vbCrLf
        Debug.Print sReport
    End If

    If dictHits.Exists("TIMES NEW ROMAN") Then
        sReport = sReport & _
            "TIMES NEW ROMAN" & vbCrLf & _
            String(20, "-") & vbCrLf & _
            dictHits("TIMES NEW ROMAN") & vbCrLf
        Debug.Print sReport
    End If

    If bWriteFile Then WriteFontAuditFile sReport
    Documents.Add.Range.Text = sReport
    
    Application.StatusBar = False
    Application.ScreenUpdating = True
    
    Debug.Print "Font audit complete."

PROC_EXIT:
    Exit Sub

PROC_ERR:
    Application.StatusBar = False
    Application.ScreenUpdating = True

    Debug.Print Err.Number & " - " & Err.Description
    Resume PROC_EXIT
End Sub

Private Function CleanSnippetShort(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbTab, " ")

    s = Trim$(s)
    If Len(s) > 80 Then
        s = Left$(s, 80) & "..."
    End If
    CleanSnippetShort = s
End Function

Private Function SortedKeys(ByVal dict As Object) As Variant
    Dim arr() As String
    Dim i As Long
    Dim j As Long
    Dim tmp As String

    ReDim arr(0 To dict.Count - 1)
    For i = 0 To dict.Count - 1
        arr(i) = dict.Keys()(i)
    Next i

    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If UCase$(arr(j)) < UCase$(arr(i)) Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i

    SortedKeys = arr
End Function

Private Sub WriteFontAuditFile(ByVal sContent As String)
    Dim oFSO    As Object
    Dim oStream As Object
    Dim sPath   As String
    sPath = ActiveDocument.Path & "\rpt\FontAuditFile.txt"
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set oStream = oFSO.CreateTextFile(sPath, True, False)    ' ASCII
    oStream.Write sContent
    oStream.Close
End Sub

