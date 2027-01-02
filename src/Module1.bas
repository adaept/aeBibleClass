Attribute VB_Name = "Module1"
'==============================================================================
' Module1 - General Utility Functions
' ----------------------------------------------------------------------------
' Miscellaneous diagnostic and utility routines that support document auditing,
' navigation, and analysis. Not part of the core test pipeline.
'
' Contents:
'   - Character/text analysis    : ViewCodeDetails, PrintFontProperties
'   - Document navigation        : PrintBibleBook, GoToParagraphIndex,
'                                  GoToParagraphByCount
'   - Paragraph counting         : CountTextWrappingBreakParagraphs,
'                                  CountNextPageSectionBreakParagraphs, etc.
'   - Empty paragraph analysis   : CountTotallyEmptyParagraphs,
'                                  CountTypesTrulyEmptyParagraph
'   - Font and color utilities   : DetectFontColors, ChangeFontColorRGB,
'                                  AuditFontUsage_ParagraphsAndHeadersFooters
'   - Footnote diagnostics       : CountAndDiagnoseFootnoteFormatting
'   - Document structure         : CreateTemplateWithoutText,
'                                  GetVerticalAlignmentName
'   - String/parsing utilities   : CenturyRangeToYears, ParseAndValidateString
'   - File utilities             : AppendToFile
'==============================================================================
Option Explicit
Option Compare Text
Option Private Module

Public Const MODULE_NOT_EMPTY_DUMMY As String = vbNullString

Public Const wdThemeColorNone As Long = -1
Public Const wdPaperB5Jis As Integer = 11
'---------------------------------------------

Sub ViewCodeDetails()
    On Error GoTo PROC_ERR
    Dim selectedText As String
    Dim msg As String
    Dim i As Integer

    ' Get the selected text
    selectedText = Selection.Text

    ' Initialize the message string
    msg = "Code details for the selected text:" & vbCrLf & vbCrLf

    ' Loop through each character in the selected text
    For i = 1 To Len(selectedText)
        Dim ch As String
        ch = Mid$(selectedText, i, 1)
        msg = msg & "Character " & i & ": " & ch & " (ASCII: " & Asc(ch) & ")" & vbCrLf
    Next i

    ' Display the code details in a message box
    MsgBox msg

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure ViewCodeDetails of Module Module1"
    Resume PROC_EXIT
End Sub

Sub PrintFontProperties()
    On Error GoTo PROC_ERR
    Dim Sel As Selection
    Set Sel = Selection
    With Sel.Font
        Debug.Print "Name: " & .Name
        Debug.Print "Size: " & .Size
        Debug.Print "Bold: " & .Bold
        Debug.Print "Italic: " & .Italic
        Debug.Print "Underline: " & .Underline
        Debug.Print "Color: " & .Color
        Debug.Print "StrikeThrough: " & .StrikeThrough
        Debug.Print "DoubleStrikeThrough: " & .DoubleStrikeThrough
        Debug.Print "Subscript: " & .Subscript
        Debug.Print "Superscript: " & .Superscript
        Debug.Print "Shadow: " & .Shadow
        Debug.Print "Outline: " & .Outline
        Debug.Print "Emboss: " & .Emboss
        Debug.Print "Engrave: " & .Engrave
        Debug.Print "AllCaps: " & .AllCaps
        Debug.Print "Hidden: " & .Hidden
        Debug.Print "SmallCaps: " & .SmallCaps
        Debug.Print "Kerning: " & .Kerning
        Debug.Print "Spacing: " & .Spacing
        Debug.Print "Scaling: " & .Scaling
        Debug.Print "Position: " & .Position
        Debug.Print "Ligatures: " & .Ligatures
        Debug.Print "NumberForm: " & .NumberForm
        Debug.Print "NumberSpacing: " & .NumberSpacing
        Debug.Print "StylisticSet: " & .StylisticSet
        Debug.Print "ContextualAlternates: " & .ContextualAlternates
    End With

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure PrintFontProperties of Module Module1"
    Resume PROC_EXIT
End Sub

Sub PrintBibleBook()
    On Error GoTo PROC_ERR
    Dim heading1Name As String
    Dim para As Word.Paragraph
    Dim startProcessing As Boolean
    Dim heading1Found As Boolean
    Dim heading2Found As Boolean

    ' Prompt user to enter the name of Heading 1
    heading1Name = InputBox("Enter the name of Heading 1:")
    heading1Name = UCase(heading1Name)
    
    startProcessing = False
    heading1Found = False
    heading2Found = False
    
    ' Loop through all paragraphs in the document
    For Each para In ActiveDocument.Paragraphs
        If para.Style = "Heading 1" Then
            If InStr(para.Range.Text, heading1Name) > 0 Then
                Debug.Print "Heading 1: " & para.Range.Text
                startProcessing = True
                heading1Found = True
            Else
                startProcessing = False
                heading1Found = False
            End If
        End If
        
        If startProcessing Then
            If Len(Trim(para.Range.Text)) = 1 Then   ' Skip empty paragraph
                GoTo EmptyPara
            End If

            If para.Style = "Heading 2" Then
                Debug.Print "Heading 2: " & para.Range.Text
                heading2Found = True
            ElseIf heading2Found Then
                Debug.Print para.Range.Text
            End If
        End If
        
        If heading1Found And para.Style = "Heading 1" And InStr(para.Range.Text, heading1Name) = 0 Then
            Exit For
        End If
EmptyPara:
    Next para

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure PrintBibleBook of Module Module1"
    Resume PROC_EXIT
End Sub

Function IsParagraphEmpty(paragraph As Word.Range) As Boolean
    ' Check if the paragraph is empty
    If Len(paragraph.Text) = 1 And paragraph.Text = vbCr Then
        IsParagraphEmpty = True
    Else
        IsParagraphEmpty = False
    End If
End Function

Sub GoToParagraphIndex()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim paraIndex As Integer
    Dim targetIndex As Integer

    ' Prompt user to enter the index of the paragraph
    Dim sInput As String
    sInput = InputBox("Enter the index of the paragraph you want to go to:")
    If sInput = "" Then GoTo PROC_EXIT
    If Not IsNumeric(sInput) Then
        MsgBox "Please enter a number.", vbExclamation, "GoToParagraphIndex"
        GoTo PROC_EXIT
    End If
    targetIndex = CLng(sInput)

    ' Validate the entered index
    If targetIndex > 0 And targetIndex <= ActiveDocument.Paragraphs.Count Then
        paraIndex = 1
        For Each para In ActiveDocument.Paragraphs
            If paraIndex = targetIndex Then
                para.Range.Select
                GoTo PROC_EXIT
            End If
            paraIndex = paraIndex + 1
        Next para
    Else
        MsgBox "Invalid index entered. Please enter a valid index between 1 and " & ActiveDocument.Paragraphs.Count & "."
    End If

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure GoToParagraphIndex of Module Module1"
    Resume PROC_EXIT
End Sub

Function CountTextWrappingBreakParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim Count As Long
    Count = 0
    For Each para In ActiveDocument.Paragraphs
        With para.Range.Find
            .ClearFormatting
            .Text = "^m"
            If .Execute Then
                Count = Count + 1
            End If
        End With
    Next para
    CountTextWrappingBreakParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountTextWrappingBreakParagraphs of Module Module1"
    Resume PROC_EXIT
End Function

Function CountNextPageSectionBreakParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim Count As Long
    Count = 0
    For Each para In ActiveDocument.Paragraphs
        If para.Range.Sections.Count > 0 Then
            If para.Range.Sections(1).PageSetup.SectionStart = wdSectionNewPage Then
                Count = Count + 1
            End If
        End If
    Next para
    CountNextPageSectionBreakParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountNextPageSectionBreakParagraphs of Module Module1"
    Resume PROC_EXIT
End Function

Function CountContinuousSectionBreakParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim Count As Long
    Count = 0
    For Each para In ActiveDocument.Paragraphs
        If para.Range.Sections.Count > 0 Then
            If para.Range.Sections(1).PageSetup.SectionStart = wdSectionContinuous Then
                Count = Count + 1
            End If
        End If
    Next para
    CountContinuousSectionBreakParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountContinuousSectionBreakParagraphs of Module Module1"
    Resume PROC_EXIT
End Function

Function CountEvenPageSectionBreakParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim Count As Long
    Count = 0
    For Each para In ActiveDocument.Paragraphs
        If para.Range.Sections.Count > 0 Then
            If para.Range.Sections(1).PageSetup.SectionStart = wdSectionEvenPage Then
                Count = Count + 1
            End If
        End If
    Next para
    CountEvenPageSectionBreakParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountEvenPageSectionBreakParagraphs of Module Module1"
    Resume PROC_EXIT
End Function

Function CountOddPageSectionBreakParagraphs() As Long
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim Count As Long
    Count = 0
    For Each para In ActiveDocument.Paragraphs
        If para.Range.Sections.Count > 0 Then
            If para.Range.Sections(1).PageSetup.SectionStart = wdSectionOddPage Then
                Count = Count + 1
            End If
        End If
    Next para
    CountOddPageSectionBreakParagraphs = Count

PROC_EXIT:
    Exit Function
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountOddPageSectionBreakParagraphs of Module Module1"
    Resume PROC_EXIT
End Function

Sub AppendToFile(filePath As String, text As String)
    On Error GoTo PROC_ERR
    Dim fileNum As Integer
    fileNum = FreeFile
    Open filePath For Append As fileNum
    Print #fileNum, text
    Close fileNum
PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure AppendToFile of Module Module1"
    Resume PROC_EXIT
End Sub

Sub SearchParagraphs()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim para As Word.Paragraph
    Dim Count As Integer
    Dim firstOccurrenceIndex As Integer
    Dim foundFirst As Boolean

    Set Doc = ActiveDocument
    Count = 0
    firstOccurrenceIndex = -1
    foundFirst = False

    ' Loop through all paragraphs in the document
    For Each para In Doc.Paragraphs
        ' Check if the paragraph contains only a page break or continuous page break
        If para.Range.Text = Chr(12) Or para.Range.Text = Chr(14) Then
            Count = Count + 1
            If Not foundFirst Then
                firstOccurrenceIndex = para.Range.Start
                foundFirst = True
            End If
        End If
    Next para
    
    ' Print the Count and first occurrence index to the console
    Debug.Print "Count of paragraphs with only a page break and continuous page break: " & Count
    Debug.Print "Index of the first occurrence: " & firstOccurrenceIndex
    
    ' Go to the first Result in the document
    If firstOccurrenceIndex <> -1 Then
        Doc.Range(firstOccurrenceIndex, firstOccurrenceIndex).Select
    End If

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure SearchParagraphs of Module Module1"
    Resume PROC_EXIT
End Sub

Sub CountEmptyParagraphsWithAutomaticFont()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim para As Word.Paragraph
    Dim Count As Integer

    Set Doc = ActiveDocument
    Count = 0

    ' Loop through all paragraphs in the document
    For Each para In Doc.Paragraphs
        ' Check if the paragraph is empty and has the font set to automatic
        If Len(para.Range.Text) = 1 And para.Range.Font.Color = wdColorAutomatic Then
            Count = Count + 1
        End If
    Next para

    ' Print the Count to the console
    Debug.Print "Count of empty paragraphs with font set to automatic: " & Count

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountEmptyParagraphsWithAutomaticFont of Module Module1"
    Resume PROC_EXIT
End Sub

Sub GoToParagraphByCount(paragraphNumber As Integer)
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim para As Word.Paragraph
    Dim Count As Integer

    Set Doc = ActiveDocument
    Count = 0

    ' Loop through all paragraphs in the document
    For Each para In Doc.Paragraphs
        Count = Count + 1
        ' Check if the current paragraph is the one we want to go to
        If Count = paragraphNumber Then
            ' Select the paragraph
            para.Range.Select
            GoTo PROC_EXIT
        End If
    Next para

    ' If the paragraph number is out of range, print a message to the console
    Debug.Print "Paragraph number " & paragraphNumber & " is out of range."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure GoToParagraphByCount of Module Module1"
    Resume PROC_EXIT
End Sub
 
Sub DetectFontColors()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim rng As Word.Range
    Dim colorUsed As Boolean
    Dim themeColorUsed As Boolean
    Dim paraCount As Integer

    paraCount = 0

    For Each para In ActiveDocument.Paragraphs
        paraCount = paraCount + 1
        Set rng = para.Range
        colorUsed = False
        themeColorUsed = False
        
        If rng.Font.Color <> wdColorAutomatic Then
            colorUsed = True
        End If
        
        If rng.Font.TextColor.ObjectThemeColor <> wdThemeColorNone Then
            themeColorUsed = True
        End If
        
        If colorUsed Or themeColorUsed Then
            Debug.Print "Paragraph number with font or theme color: " & paraCount
            GoTo PROC_EXIT
        End If
    Next para

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure DetectFontColors of Module Module1"
    Resume PROC_EXIT
End Sub

Sub UpdateBlackToAutomatic()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim rng As Word.Range
    Dim storyRange As Word.Range

    Set Doc = ActiveDocument

    ' Turn off screen updating for better performance
    Application.ScreenUpdating = False
    
    ' Loop through each story in the document
    For Each storyRange In Doc.StoryRanges
        Set rng = storyRange
        Do
            ' Loop through each character in the range
            With rng.Find
                .ClearFormatting
                .Font.Color = wdColorBlack
                .Replacement.ClearFormatting
                .Replacement.Font.Color = wdColorAutomatic
                .Text = ""
                .Replacement.Text = ""
                .Forward = True
                .Wrap = wdFindContinue
                .Format = True
            End With
            rng.Find.Execute Replace:=wdReplaceAll
            
            ' Move to the next linked story range
            Set rng = rng.NextStoryRange
        Loop Until rng Is Nothing
    Next storyRange
    
    ' Turn on screen updating
    Application.ScreenUpdating = True
    
    ' Display a message indicating completion
    MsgBox "All black font colors have been updated to automatic."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Application.ScreenUpdating = True
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure UpdateBlackToAutomatic of Module Module1"
    Resume PROC_EXIT
End Sub

Sub ChangeFontColorRGB(oldR As Long, oldG As Long, oldB As Long, newR As Long, newG As Long, newB As Long)
    On Error GoTo PROC_ERR
    Dim rng As Word.Range
    Dim oldColor As Long
    Dim newColor As Long
    Dim r As Long, g As Long, b As Long

    ' Define the old and new colors using RGB values
    oldColor = RGB(oldR, oldG, oldB)
    newColor = RGB(newR, newG, newB)

    ' Loop through each word in the document
    For Each rng In ActiveDocument.words
        ' Extract the RGB values of the current font color
        r = (rng.Font.Color And &HFF)
        g = (rng.Font.Color \ &H100 And &HFF)
        b = (rng.Font.Color \ &H10000 And &HFF)
        
        ' Compare the RGB values directly
        If r = oldR And g = oldG And b = oldB Then
            rng.Font.Color = newColor
        End If
    Next rng

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure ChangeFontColorRGB of Module Module1"
    Resume PROC_EXIT
End Sub

Sub ChangeSpecificColor()
    On Error GoTo PROC_ERR
    'Call ChangeFontColorRGB(255, 0, 1, 255, 0, 0)
    Call ChangeFontColorRGB(37, 37, 37, 0, 0, 0)
PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure ChangeSpecificColor of Module Module1"
    Resume PROC_EXIT
End Sub

Sub EnsureFootnoteReferenceStyleColor()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim para As Word.Paragraph
    Dim rng As Word.Range
    Dim rgbColor As Long
    Dim Count As Integer

    ' Target color sourced from basBiblePalette (single source of truth).
    ' Was: hardcoded "#663399" Purple. Corrected 2026-05-13 after the live
    ' style was confirmed Blue (#0000FF, 16711680) - Purple would have
    ' corrupted 296 existing references. See Code_review 2026-05-12 item 10.
    rgbColor = ColorFromName("Blue")

    ' Initialize variables
    Set Doc = ActiveDocument

    Count = 0
    ' Loop through each paragraph in the document
    For Each para In Doc.Paragraphs
        ' Check if the paragraph style is Footnote Reference
        If para.Style = "Footnote Reference" Then
            Count = Count + 1
            Set rng = para.Range
            ' Check if the style color is correctly set to the desired color
            If rng.Font.Color <> rgbColor Then
                ' Set the style color to the desired color
                rng.Font.Color = rgbColor
            End If
        End If
    Next para
    
    ' Display a message indicating the process is complete
    'MsgBox "Footnote Reference styles checked and updated to the desired color where necessary."
    Debug.Print "Count of Footnote Reference = " & Count

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure EnsureFootnoteReferenceStyleColor of Module Module1"
    Resume PROC_EXIT
End Sub

' HexToRGB: thin shim. Real implementation now lives in
' basBiblePalette.HexToLong. Kept here so any external caller still
' resolving this name continues to work; new code should call
' basBiblePalette.HexToLong directly.
Function HexToRGB(hexColor As String) As Long
    HexToRGB = HexToLong(hexColor)
End Function

Function FirstPageFooterNotEmpty() As Boolean
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim footerRange As Word.Range

    ' Set the document
    Set Doc = ActiveDocument

    ' Get the range of the footer on the first page
    Set footerRange = Doc.Sections(1).Footers(wdHeaderFooterPrimary).Range

    ' Check if the footer is not empty
    If Len(Trim(footerRange.Text)) > 0 Then
        'MsgBox "The footer on the first page is not empty."
        FirstPageFooterNotEmpty = True
    Else
        'MsgBox "The footer on the first page is empty."
        FirstPageFooterNotEmpty = False
    End If

PROC_EXIT:
    Exit Function
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure FirstPageFooterNotEmpty of Module Module1"
    Resume PROC_EXIT
End Function

Function IsEmptyParagraph(p As Word.Paragraph) As Boolean
' Function to check if a paragraph is truly empty
    IsEmptyParagraph = (Len(p.Range.Text) = 1 And p.Range.Text = vbCr)
End Function

Sub CountTotallyEmptyParagraphs()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim para As Word.Paragraph
    Dim sec As Word.Section
    Dim hdr As HeaderFooter
    Dim ftr As HeaderFooter
    Dim footnote As footnote
    Dim shp As shape
    Dim emptyParaCount As Long
    Dim emptyParaCountHeaders As Long
    Dim emptyParaCountFooters As Long
    Dim emptyParaCountFootnotes As Long
    Dim emptyParaCountTextBoxes As Long
    Dim grandTotal As Long
    Dim pageNum As Long

    Set Doc = ActiveDocument
        
    ' Count empty paragraphs in the main document
    emptyParaCount = 0
    For Each para In Doc.Paragraphs
        If IsEmptyParagraph(para) Then
            emptyParaCount = emptyParaCount + 1
        End If
    Next para
    
    ' Count empty paragraphs in headers
    emptyParaCountHeaders = 0
    For Each sec In Doc.Sections
        For Each hdr In sec.Headers
            For Each para In hdr.Range.Paragraphs
                If IsEmptyParagraph(para) Then
                    emptyParaCountHeaders = emptyParaCountHeaders + 1
                    para.Range.Select
                    Debug.Print "Found an empty paragraph in a Header. Stopping at this location."
                    Exit Sub
                End If
            Next para
        Next hdr
    Next sec
    
    ' Count empty paragraphs in footers and print page number to console
    emptyParaCountFooters = 0
    For Each sec In Doc.Sections
        For Each ftr In sec.Footers
            For Each para In ftr.Range.Paragraphs
                ' Work around as IsEmptyParagraph does not work on first page with space as footer
                If Not FirstPageFooterNotEmpty Then
                    emptyParaCountFooters = emptyParaCountFooters + 1
                    ' Print page number to console
                    pageNum = para.Range.Information(wdActiveEndPageNumber)
                    Debug.Print "Empty paragraph found in footer on page: " & pageNum
                    ' Stop at the location of the first empty paragraph found in a footer
                    para.Range.Select
                    'MsgBox "Found an empty paragraph in a footer. Stopping at this location."
                    Debug.Print "Found an empty paragraph in a footer. Stopping at this location."
                    Exit Sub
                End If
            Next para
        Next ftr
    Next sec
    
    ' Count empty paragraphs in footnotes
    emptyParaCountFootnotes = 0
    For Each footnote In Doc.Footnotes
        For Each para In footnote.Range.Paragraphs
            If IsEmptyParagraph(para) Then
                emptyParaCountFootnotes = emptyParaCountFootnotes + 1
            End If
        Next para
    Next footnote
    
    ' Count empty paragraphs in text boxes and stop at the first one found
    emptyParaCountTextBoxes = 0
    For Each shp In Doc.Shapes
        If shp.Type = msoTextBox Then
            For Each para In shp.TextFrame.textRange.Paragraphs
                If IsEmptyParagraph(para) Then
                    emptyParaCountTextBoxes = emptyParaCountTextBoxes + 1
                    ' Stop at the location of the first empty paragraph found in a text box
                    para.Range.Select
                    'MsgBox "Found an empty paragraph in a text box. Stopping at this location."
                    Debug.Print "Found an empty paragraph in a text box. Stopping at this location."
                    Exit Sub
                End If
            Next para
        End If
    Next shp
    
    ' Calculate grand total
    grandTotal = emptyParaCount + emptyParaCountHeaders + emptyParaCountFooters + emptyParaCountFootnotes + emptyParaCountTextBoxes
    
    ' Display counts
    'MsgBox "Empty Paragraphs in Main Document: " & emptyParaCount & vbCrLf & _
    '       "Empty Paragraphs in Headers: " & emptyParaCountHeaders & vbCrLf & _
    '       "Empty Paragraphs in Footers: " & emptyParaCountFooters & vbCrLf & _
    '       "Empty Paragraphs in Footnotes: " & emptyParaCountFootnotes & vbCrLf & _
    '       "Empty Paragraphs in Text Boxes: " & emptyParaCountTextBoxes & vbCrLf & _
    '       "Grand Total: " & grandTotal
    Debug.Print "Empty Paragraphs in Main Document: " & emptyParaCount & vbCrLf & _
           "Empty Paragraphs in Headers: " & emptyParaCountHeaders & vbCrLf & _
           "Empty Paragraphs in Footers: " & emptyParaCountFooters & vbCrLf & _
           "Empty Paragraphs in Footnotes: " & emptyParaCountFootnotes & vbCrLf & _
           "Empty Paragraphs in Text Boxes: " & emptyParaCountTextBoxes & vbCrLf & _
           "Grand Total: " & grandTotal

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountTotallyEmptyParagraphs of Module Module1"
    Resume PROC_EXIT
End Sub

Sub CountTypesTrulyEmptyParagraph()
    On Error GoTo PROC_ERR
    Dim para As Word.Paragraph
    Dim paraText As String
    Dim paraRange As Word.Range
    Dim sectionBreakFound As Boolean
    Dim NextChar As String

    Dim trulyEmptyCount As Long
    Dim sectionFormattedEmptyCount As Long
    Dim firstFound As Boolean

    trulyEmptyCount = 0
    sectionFormattedEmptyCount = 0
    firstFound = False

    For Each para In ActiveDocument.Paragraphs
        Set paraRange = para.Range
        paraText = Trim(paraRange.Text)

        ' Remove final paragraph mark if present
        If Len(paraText) > 0 Then
            If Right(paraText, 1) = Chr(13) Or Right(paraText, 1) = Chr(11) Then
                paraText = Left(paraText, Len(paraText) - 1)
            End If
        End If

        ' Only process if the paragraph is effectively empty
        If paraText = "" Then
            sectionBreakFound = False

            ' Check for section break characters in the paragraph
            If InStr(paraRange.Text, Chr(12)) > 0 Then
                sectionBreakFound = True
            End If

            ' Check if the paragraph spans multiple sections
            If paraRange.Sections.Count > 1 Then
                sectionBreakFound = True
            End If

            ' Check the next character only if not at end of Doc
            If paraRange.End < ActiveDocument.Content.End Then
                NextChar = paraRange.Next(Unit:=wdCharacter, Count:=1).Text
                If NextChar = Chr(12) Then
                    sectionBreakFound = True
                End If
            End If

            ' Count accordingly
            If sectionBreakFound Then
                sectionFormattedEmptyCount = sectionFormattedEmptyCount + 1
            Else
                trulyEmptyCount = trulyEmptyCount + 1

                If Not firstFound Then
                    paraRange.Select
                    firstFound = True
                End If
            End If
        End If
    Next para

    ' Final message
    'MsgBox "Empty paragraph counts:" & vbCrLf & _
    '       "- Truly empty (no section formatting): " & trulyEmptyCount & vbCrLf & _
    '       "- Empty with section formatting: " & sectionFormattedEmptyCount, vbInformation, "Paragraph Summary"
    Debug.Print "Empty paragraph counts:" & vbCrLf & _
           "- Truly empty (no section formatting): " & trulyEmptyCount & vbCrLf & _
           "- Empty with section formatting: " & sectionFormattedEmptyCount

    If Not firstFound Then
        MsgBox "No truly empty paragraph found to select.", vbExclamation
    End If

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountTypesTrulyEmptyParagraph of Module Module1"
    Resume PROC_EXIT
End Sub

Sub FindSpecificFontOutsideMainBody()
    On Error GoTo PROC_ERR
    Dim targetFont As String
    targetFont = "Gentium" ' <-- change this to the font you want to find

    Dim storyRange As Word.Range
    Dim para As Word.Paragraph
    Dim fontName As String

    Application.ScreenUpdating = False
    Application.StatusBar = "Searching for font: " & targetFont

    For Each storyRange In ActiveDocument.StoryRanges
        If storyRange.StoryType <> wdMainTextStory Then
            Do
                For Each para In storyRange.Paragraphs
                    fontName = para.Range.Font.Name
                    If StrComp(fontName, targetFont, vbTextCompare) = 0 Then
                        para.Range.Select
                        Application.StatusBar = False
                        Application.ScreenUpdating = True
                        MsgBox "Found font '" & targetFont & "' in non-main content.", vbInformation
                        Exit Sub
                    End If
                Next para
                Set storyRange = storyRange.NextStoryRange
            Loop While Not storyRange Is Nothing
        End If
    Next storyRange

    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Font '" & targetFont & "' not found outside the main text.", vbInformation

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure FindSpecificFontOutsideMainBody of Module Module1"
    Resume PROC_EXIT
End Sub

Sub CreateTemplateWithoutText()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim templateDoc As Document
    Dim templatePath As String

    ' Get the current active document
    Set Doc = ActiveDocument
    
    ' Create a new blank document based on styles and configurations from the original document
    Set templateDoc = Documents.Add
    
    ' Copy the entire content from the original document (styles and configurations)
    Doc.Range.copy
    
    ' Paste the copied content into the new document (keeping the formatting)
    templateDoc.Range.PasteAndFormat wdFormatOriginalFormatting
    
    ' Remove all the text from the new document (leave the styles and formatting)
    templateDoc.Content.Delete
    
    ' Specify the path to save the template as a macro-enabled template
    templatePath = "C:\adaept\aeBibleClass\BibleTemplate.dotm" ' Modify this path as needed
    
    ' Save as a Word macro-enabled template (.dotm) using the numeric value 13
    ' 13 = wdFormatTemplateMacroEnabled (macro-enabled template)
    templateDoc.SaveAs2 fileName:=templatePath, FileFormat:=13 ' 13 = wdFormatTemplateMacroEnabled
    
    ' Close the new template document
    templateDoc.Close
    
    ' Notify the user
    MsgBox "Template without text has been saved successfully as: " & templatePath

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CreateTemplateWithoutText of Module Module1"
    Resume PROC_EXIT
End Sub

Function GetVerticalAlignmentName(valign As WdVerticalAlignment) As String
    Select Case valign
        Case wdAlignVerticalTop: GetVerticalAlignmentName = "Top"
        Case wdAlignVerticalCenter: GetVerticalAlignmentName = "Center"
        Case wdAlignVerticalJustify: GetVerticalAlignmentName = "Justify"
        Case wdAlignVerticalBottom: GetVerticalAlignmentName = "Bottom"
        Case Else: GetVerticalAlignmentName = "Unknown"
    End Select
End Function

Function PointsToInches(Points As Single) As String
    PointsToInches = Format(Points / 72, "0.00")
End Function

Function GetBorderStyle(border As border) As String
    If border.LineStyle = wdLineStyleNone Then
        GetBorderStyle = "None"
    Else
        GetBorderStyle = border.LineStyle & ", Color: " & border.Color
    End If
End Function

Sub CountTabParagraphsFull()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim sec As Word.Section
    Dim hdr As HeaderFooter
    Dim ftr As HeaderFooter
    Dim para As Word.Paragraph
    Dim rng As Word.Range
    Dim bodyCount As Long
    Dim headerCount As Long
    Dim footerCount As Long
    Dim grandTotal As Long

    Set Doc = ActiveDocument
    bodyCount = 0
    headerCount = 0
    footerCount = 0

    ' Count in main document body
    For Each para In Doc.Paragraphs
        Set rng = para.Range
        rng.End = rng.End - 1 ' Exclude the final paragraph mark
        If rng.Text = vbTab Then
            bodyCount = bodyCount + 1
        End If
    Next para

    ' Count in headers and footers across all sections
    For Each sec In Doc.Sections
        For Each hdr In sec.Headers
            For Each para In hdr.Range.Paragraphs
                Set rng = para.Range
                rng.End = rng.End - 1
                If rng.Text = vbTab Then
                    headerCount = headerCount + 1
                End If
            Next para
        Next hdr
        
        For Each ftr In sec.Footers
            For Each para In ftr.Range.Paragraphs
                Set rng = para.Range
                rng.End = rng.End - 1
                If rng.Text = vbTab Then
                    footerCount = footerCount + 1
                End If
            Next para
        Next ftr
    Next sec

    ' Calculate grand total
    grandTotal = bodyCount + headerCount + footerCount

    ' Display results
    MsgBox "Tab-Only Paragraphs Count:" & vbCrLf & _
           "Document Body: " & bodyCount & vbCrLf & _
           "Headers: " & headerCount & vbCrLf & _
           "Footers: " & footerCount & vbCrLf & _
           "Grand Total: " & grandTotal, _
           vbInformation, "Tab Paragraph Count"

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountTabParagraphsFull of Module Module1"
    Resume PROC_EXIT
End Sub

Sub CompareHeading1sWithShowHideToggle()
    On Error GoTo PROC_ERR
    Dim showList As Collection, hideList As Collection
    Dim i As Long, j As Long, k As Long
    Dim jShow(1 To 66) As Integer, kHide(1 To 66) As Integer
    Dim showTrue As String, showFalse As String
    Dim maxPage As Long
    Dim headingText As String
    Dim pageRange As Word.Range
    Dim para As Word.Paragraph
    Dim originalShowAll As Boolean

    Set showList = New Collection
    Set hideList = New Collection
    maxPage = ActiveDocument.Range.Information(wdNumberOfPagesInDocument)

    ' --- Preserve original Show/Hide state ---
    originalShowAll = ActiveWindow.View.ShowAll

    Debug.Print "=== Comparison of Heading 1s with Show/Hide ON vs OFF ==="

    ' --- Pass 1: Show/Hide ON ---
    ActiveWindow.View.ShowAll = True
    j = 0
    For i = 1 To maxPage
        Set pageRange = ActiveDocument.GoTo(What:=wdGoToPage, name:=i)
        Set pageRange = pageRange.GoTo(What:=wdGoToBookmark, name:="\page")

        headingText = ""
        For Each para In pageRange.Paragraphs
            If para.Style = "Heading 1" Then
                headingText = Replace(para.Range.Text, vbCr, "")
                showList.Add headingText
                j = j + 1
                jShow(j) = j
                showTrue = showTrue & " " & jShow(j) & ">" & i & "," & headingText
                'Debug.Print " " & jShow(j) & ">" & i & "," & headingText,
                Exit For
            End If
        Next para
    Next i
    Debug.Print showTrue
    Debug.Print "length = " & Len(showTrue)

    ' --- Pass 2: Show/Hide OFF ---
    ActiveWindow.View.ShowAll = False
    k = 0
    For i = 1 To maxPage
        Set pageRange = ActiveDocument.GoTo(What:=wdGoToPage, name:=i)
        Set pageRange = pageRange.GoTo(What:=wdGoToBookmark, name:="\page")

        headingText = ""
        For Each para In pageRange.Paragraphs
            If para.Style = "Heading 1" Then
                headingText = Replace(para.Range.Text, vbCr, "")
                hideList.Add headingText
                k = k + 1
                kHide(k) = k
                showFalse = showFalse & " " & kHide(k) & ">" & i & "," & headingText
                'Debug.Print " " & kHide(k) & ">" & i & "," & headingText,
                Exit For
            End If
        Next para
    Next i
    Debug.Print showFalse
    Debug.Print "length = " & Len(showFalse)

    ' --- Restore original Show/Hide state ---
    ActiveWindow.View.ShowAll = originalShowAll

    Debug.Print "! Comparison complete."

PROC_EXIT:
    Exit Sub
PROC_ERR:
    ActiveWindow.View.ShowAll = originalShowAll
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CompareHeading1sWithShowHideToggle of Module Module1"
    Resume PROC_EXIT
End Sub

Sub CountAndDiagnoseFootnoteFormatting()
    On Error GoTo PROC_ERR
    Dim Doc As Document
    Dim i As Long
    Dim ref As Word.Range
    Dim fn As footnote
    Dim errCount As Long
    Dim totalChecked As Long
    Dim posReported As Boolean

    Set Doc = ActiveDocument
    errCount = 0
    totalChecked = 0
    posReported = False

    Debug.Print "Checking Footnote References..."

    ' Check main Doc footnote references
    For i = 1 To Doc.Footnotes.Count
        Set ref = Doc.Footnotes(i).Reference
        totalChecked = totalChecked + 1

        If Not IsFootnoteRefFormattedCorrectly(ref) Then
            errCount = errCount + 1
            If Not posReported Then
                Debug.Print "First incorrect formatting at character position: " & ref.Start
                Debug.Print "Mismatch details:"
                Debug.Print " - Font Name: " & ref.Font.Name
                Debug.Print " - Font Size: " & ref.Font.Size
                Debug.Print " - Font Color: " & ref.Font.Color
                Debug.Print " - Superscript: " & ref.Font.Superscript
                posReported = True
            End If
        End If

        If i Mod 100 = 0 Then Debug.Print "Checked: " & i & " footnotes..."
    Next i

    ' Check footnote numbers inside footnote text
    For Each fn In Doc.Footnotes
        Set ref = fn.Range.Paragraphs(1).Range.words(1)
        totalChecked = totalChecked + 1

        If Not IsFootnoteRefFormattedCorrectly(ref) Then
            errCount = errCount + 1
            If Not posReported Then
                Debug.Print "First incorrect footnote text number formatting at: " & ref.Start
                Debug.Print "Mismatch details:"
                Debug.Print " - Font Name: " & ref.Font.Name
                Debug.Print " - Font Size: " & ref.Font.Size
                Debug.Print " - Font Color: " & ref.Font.Color
                Debug.Print " - Superscript: " & ref.Font.Superscript
                posReported = True
            End If
        End If
    Next fn

    Debug.Print "Total checked: " & totalChecked
    Debug.Print "Total incorrect: " & errCount

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountAndDiagnoseFootnoteFormatting of Module Module1"
    Resume PROC_EXIT
End Sub

Function IsFootnoteRefFormattedCorrectly(rng As Word.Range) As Boolean
    With rng.Font
        IsFootnoteRefFormattedCorrectly = (.Name = "Segoe UI" Or .Name = "Segoe UI Bold") _
            And .Size = 8 _
            And .Color = wdColorBlue _
            And .Superscript = True
    End With
End Function

Sub TestPageRangeEnd()
    On Error GoTo PROC_ERR
    Selection.GoTo What:=wdGoToPage, name:="70"
    Selection.MoveRight Unit:=wdCharacter, Count:=1
    Dim pageEnd As Long
    pageEnd = Selection.Bookmarks("\Page").Range.End
    Selection.GoTo What:=wdGoToPage, name:="71"
    Selection.MoveRight Unit:=wdCharacter, Count:=1
    Dim page71Start As Long
    page71Start = Selection.Start
    Debug.Print "Page 70 ends at: " & pageEnd
    Debug.Print "Page 71 starts at: " & page71Start
PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure TestPageRangeEnd of Module Module1"
    Resume PROC_EXIT
End Sub

Function CenturyRangeToYears(StartCentury As Long, EndCentury As Long) As String
    Dim sStart As Long, sEnd As Long
    Dim eStart As Long, eEnd As Long
    Dim Era As String

    ' AD (positive centuries)
    If StartCentury > 0 And EndCentury > 0 Then
        Era = "AD"

        ' Start of first century in range
        sStart = (StartCentury - 1) * 100 + 1
        ' End of last century in range
        eEnd = EndCentury * 100

        CenturyRangeToYears = CStr(sStart) & " to " & CStr(eEnd) & " Years " & Era
        Exit Function
    End If

    ' BC (negative centuries)
    If StartCentury < 0 And EndCentury < 0 Then
        Era = "BC"

        ' Convert to positive for math
        StartCentury = Abs(StartCentury)
        EndCentury = Abs(EndCentury)

        ' BC counts backward
        sStart = EndCentury * 100
        eEnd = (StartCentury - 1) * 100 + 1

        CenturyRangeToYears = CStr(sStart) & " to " & CStr(eEnd) & " Years " & Era
        Exit Function
    End If

    ' Mixed BC/AD ranges are historically invalid
    CenturyRangeToYears = ""
End Function

Public Sub CountLeftAligned(pageNumStart As Long, pageNumEnd As Long, ByRef someCount As Long)
    On Error GoTo PROC_ERR
    ' Passes someCount by reference, initiaize to -1 when calling and assign actual Result at end of routine
    Dim pgRange As Word.Range
    Dim pageStart As Long, pageEnd As Long

    Set pgRange = ActiveDocument.GoTo(What:=wdGoToPage, name:=CStr(pageNumStart))
    pageStart = pgRange.Start
    Set pgRange = ActiveDocument.GoTo(What:=wdGoToPage, name:=CStr(pageNumEnd))
    pageEnd = pgRange.Start - 1
    Debug.Print "pageStart = " & pageStart
    Debug.Print "pageEnd   = " & pageEnd
    Debug.Print "someCount = " & someCount

    someCount = 40
    Debug.Print "someCount = " & someCount

    Dim i As Long
    i = pageStart

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure CountLeftAligned of Module Module1"
    Resume PROC_EXIT
End Sub

Sub ParseAndValidateString()
    On Error GoTo PROC_ERR
    Dim s As String
    Dim i As Long
    Dim spaceCount As Long
    Dim colonCount As Long
    Dim colonPos As Long
    Dim IsValid As Boolean

    ' Get input from user
    s = InputBox("Enter a string to validate:", "String Parser")

    ' User cancelled
    If Len(s) = 0 Then
        Debug.Print "INPUT : [<empty or cancelled>]"
        Debug.Print "Result: INVALID"
        GoTo PROC_EXIT
    End If
    
    IsValid = True
    
    ' Print input
    Debug.Print "INPUT : [" & s & "]"
    
    ' -------------------------
    ' Rule 1: Max 2 consecutive spaces
    ' -------------------------
    spaceCount = 0
    For i = 1 To Len(s)
        If Mid$(s, i, 1) = " " Then
            spaceCount = spaceCount + 1
            If spaceCount > 2 Then
                IsValid = False
                Exit For
            End If
        Else
            spaceCount = 0
        End If
    Next i
    
    ' -------------------------
    ' Rule 2: Colon rules
    ' -------------------------
    If IsValid Then
        colonCount = Len(s) - Len(Replace$(s, ":", ""))
        
        If colonCount > 1 Then
            IsValid = False
        ElseIf colonCount = 1 Then
            colonPos = InStr(s, ":")
            
            ' Must have digit before and after colon
            If colonPos = 1 Or colonPos = Len(s) Then
                IsValid = False
            ElseIf Not IsNumeric(Mid$(s, colonPos - 1, 1)) _
                Or Not IsNumeric(Mid$(s, colonPos + 1, 1)) Then
                IsValid = False
            End If
        End If
    End If
    
    ' Print Result
    Debug.Print "Result: " & IIf(IsValid, "VALID", "INVALID")
    Debug.Print String(40, "-")

PROC_EXIT:
    Exit Sub
PROC_ERR:
    MsgBox "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure ParseAndValidateString of Module Module1"
    Resume PROC_EXIT
End Sub

Public Sub Probe_StoryRanges()
    Dim r As Word.Range
    Dim s As Word.Range
    Dim p As Word.Paragraph
    Dim seen As String
    Dim nm As String

    Debug.Print "Type", "Paras", "Styles"
    For Each r In ActiveDocument.StoryRanges
        Set s = r
        Do
            seen = "|"
            For Each p In s.Paragraphs
                nm = p.Style.NameLocal
                If InStr(seen, "|" & nm & "|") = 0 Then
                    seen = seen & nm & "|"
                End If
            Next p
            Debug.Print s.StoryType, _
                s.Paragraphs.Count, seen
            Set s = s.NextStoryRange
        Loop Until s Is Nothing
    Next r
    Debug.Print "Probe done"
End Sub

' Probe for review 2026-10-20 G-4a. Read-only. Checks the two exporter changes after the import.
Public Sub VerifyG4a()
    On Error GoTo PROC_ERR
    Dim keepList As Variant, purgeList As Variant
    Dim settings As Object
    Dim i As Long, j As Long
    Dim hasBookHyperlink As Boolean
    Dim overlap As String

    keepList = basBibleOnlyExport.GetScriptureOnlyStyles()
    purgeList = basBibleOnlyExport.GetPurgeStyles()
    Set settings = basBibleOnlyExport.GetExportSettings()

    For i = LBound(keepList) To UBound(keepList)
        If StrComp(CStr(keepList(i)), "BookHyperlink", vbTextCompare) = 0 Then hasBookHyperlink = True
        For j = LBound(purgeList) To UBound(purgeList)
            If StrComp(CStr(keepList(i)), CStr(purgeList(j)), vbTextCompare) = 0 Then
                overlap = overlap & CStr(keepList(i)) & "; "
            End If
        Next j
    Next i

    Debug.Print "Scripture keep list: " & (UBound(keepList) - LBound(keepList) + 1) & " styles (expect 13)"
    Debug.Print "BookHyperlink in keep list: " & hasBookHyperlink & " (expect False)"
    Debug.Print "Keep and purge overlap: " & overlap & "(expect: EmphasisBlack; EmphasisRed; only)"
    Debug.Print "ExportVersion: " & settings("ExportVersion") & " (expect 1.1)"

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in VerifyG4a | Erl: " & Erl & " | Err: " & Err.Number & " | " & Err.Description
    Resume PROC_EXIT
End Sub

Public Sub RT142_InsertBackMatterInDocm()
    Dim nStyles As Long
    Dim nParas As Long
    nStyles = basRwbFrontMatter.CreateBackMatterStyles(ActiveDocument.Name)
    Debug.Print "CreateBackMatterStyles: " & nStyles & " (-1 = failed: " & basRwbFrontMatter.FrontMatterLastError() & ")"
    If nStyles < 0 Then Exit Sub
    nParas = basRwbFrontMatter.InsertBackMatter("C:\adaept\aeBibleClass\frontmatter\rwb-back-matter.txt", ActiveDocument.Name)
    Debug.Print "InsertBackMatter: " & nParas & " paragraph(s) (-1 = refused or failed: " & basRwbFrontMatter.FrontMatterLastError() & ")"
End Sub

'==============================================================================
' FU-190 (owner 2027-01-01): four Words of Jesus (WoJ) style slips found by the WoJ quotation scan of the 1.1.1 release.
'   Matt 19:1   "the" (narration) carries the WoJ style          -> the style of the narration around it
'   Matt 6:10   "Y" of "Your Kingdom come" is not WoJ           -> the style of the rest of the prayer
'   Matt 6:10   "Your will be done " is not WoJ                 -> the style of the rest of the prayer
'   1 Tim 5:18  the quotation "The laborer ..." is WoJ (owner: not intended) -> the style of the narration before it
'   John 8:58   the closing double mark after "I am." is missing (WEB has it) -> inserted, in the style of the "." before it
'               (owner 2027-01-01: add it; the 1.1.1 text fingerprint moves, the only TEXT change of this routine)
' Each piece gets the character style of a reference character next to it (so EmphasisRed or Words of Jesus is kept as
' the verse has it). Only John 8:58 changes the text. Default is a dry run; the owner saves the docm.
'   FixWordsOfJesusFU190          report only
'   FixWordsOfJesusFU190 True     apply, then report the character-style sequence of each verse
'==============================================================================
Public Sub FixWordsOfJesusFU190(Optional ByVal applyFix As Boolean = False)
    Dim lq As String
    Dim rq As String
    Dim okCount As Long
    On Error GoTo PROC_ERR
    lq = ChrW(8220)
    rq = ChrW(8221)
    Debug.Print "FU-190 Words of Jesus fixes - " & IIf(applyFix, "APPLY", "DRY RUN (nothing is changed)")
    okCount = okCount - WojSlipFixed("Matt 19:1", "departed from Galilee and came into the borders of Judea", _
        "the", "borders", applyFix)
    okCount = okCount - WojSlipFixed("Matt 6:10 (Y)", "Your Kingdom come. Your will be done on earth as it is in heaven.", _
        "Y", "our Kingdom", applyFix)
    okCount = okCount - WojSlipFixed("Matt 6:10 (Your will be done)", _
        "Your Kingdom come. Your will be done on earth as it is in heaven.", "Your will be done ", "on earth", applyFix)
    okCount = okCount - WojSlipFixed("1 Tim 5:18", "And, " & lq & "The laborer is worthy of his wages." & rq, _
        lq & "The laborer is worthy of his wages." & rq, "And", applyFix)
    okCount = okCount - ClosingMarkAdded("John 8:58", "before Abraham came into existence, I am.", rq, applyFix)
    Debug.Print "FU-190: " & okCount & " of 5 pieces " & IIf(applyFix, "fixed or already right", "found and checked")
PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "ERROR in FixWordsOfJesusFU190 | Err: " & Err.Number & " | " & Err.Description
    Resume PROC_EXIT
End Sub

' One slip: the anchor must occur exactly once in the main text; the piece and the reference are found inside it.
' Returns True when the piece was found (and, with applyFix, now has the reference's character style).
Private Function WojSlipFixed(ByVal label As String, ByVal anchorText As String, ByVal pieceText As String, _
        ByVal refText As String, ByVal applyFix As Boolean) As Boolean
    Dim anchorRng As Word.Range
    Dim pieceRng As Word.Range
    Dim refRng As Word.Range
    Dim wanted As String
    Set anchorRng = UniqueAnchor(anchorText, label)
    If anchorRng Is Nothing Then Exit Function
    Set pieceRng = InnerRange(anchorRng, pieceText, Len(pieceText))
    Set refRng = InnerRange(anchorRng, refText, 1)
    If pieceRng Is Nothing Or refRng Is Nothing Then
        Debug.Print "FAIL  " & label & ": piece or reference not found inside the anchor"
        Exit Function
    End If
    wanted = CharStyleName(refRng)
    Debug.Print "      " & label & ": piece [" & pieceText & "] now " & StyleRuns(pieceRng) & "; wanted " & wanted
    If applyFix Then pieceRng.Style = ActiveDocument.Styles(wanted)
    Debug.Print "      " & label & " verse: " & StyleRuns(anchorRng.Paragraphs(1).Range)
    WojSlipFixed = True
End Function

' John 8:58: the mark after the anchor, in the character style of the anchor's last character; nothing when it is there.
' Returns True when the anchor was found (and, with applyFix, the mark now follows it).
Private Function ClosingMarkAdded(ByVal label As String, ByVal anchorText As String, ByVal markText As String, _
        ByVal applyFix As Boolean) As Boolean
    Dim anchorRng As Word.Range
    Dim markRng As Word.Range
    Dim wanted As String
    Set anchorRng = UniqueAnchor(anchorText, label)
    If anchorRng Is Nothing Then Exit Function
    wanted = CharStyleName(ActiveDocument.Range(anchorRng.End - 1, anchorRng.End))
    Set markRng = ActiveDocument.Range(anchorRng.End, anchorRng.End + 1)
    If markRng.Text = markText Then
        Debug.Print "      " & label & ": the mark is there already (" & CharStyleName(markRng) & ")"
    Else
        Debug.Print "      " & label & ": the mark is missing; it gets " & wanted
        If applyFix Then
            Set markRng = ActiveDocument.Range(anchorRng.End, anchorRng.End)
            markRng.InsertAfter markText
            markRng.Style = ActiveDocument.Styles(wanted)
        End If
    End If
    Debug.Print "      " & label & " verse: " & StyleRuns(anchorRng.Paragraphs(1).Range)
    ClosingMarkAdded = True
End Function

' The one range of the main text that holds anchorText (case and characters exact), or Nothing (with the reason).
Private Function UniqueAnchor(ByVal anchorText As String, ByVal label As String) As Word.Range
    Dim searchRng As Word.Range
    Dim firstRng As Word.Range
    Dim anchorCount As Long
    Set searchRng = ActiveDocument.Content
    With searchRng.Find
        .ClearFormatting
        .Text = anchorText
        .MatchCase = True
        .MatchWildcards = False
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            anchorCount = anchorCount + 1
            If anchorCount = 1 Then Set firstRng = searchRng.Duplicate
            searchRng.Collapse wdCollapseEnd
        Loop
    End With
    If anchorCount <> 1 Then
        Debug.Print "FAIL  " & label & ": the anchor is found " & anchorCount & " times (expected once): " & anchorText
        Exit Function
    End If
    Set UniqueAnchor = firstRng
End Function

' The part of outerRng that starts where innerText first occurs in it, keepLength characters long; Nothing if absent.
Private Function InnerRange(ByVal outerRng As Word.Range, ByVal innerText As String, ByVal keepLength As Long) As Word.Range
    Dim atPos As Long
    Dim innerRng As Word.Range
    atPos = InStr(1, outerRng.Text, innerText, vbBinaryCompare)
    If atPos = 0 Then Exit Function
    Set innerRng = ActiveDocument.Range(outerRng.Start + atPos - 1, outerRng.Start + atPos - 1 + keepLength)
    If innerRng.Text <> Left$(innerText, keepLength) Then Exit Function
    Set InnerRange = innerRng
End Function

' The character style of the first character of a range ("Default Paragraph Font" when none is applied).
Private Function CharStyleName(ByVal someRng As Word.Range) As String
    CharStyleName = someRng.Characters(1).CharacterStyle.NameLocal
End Function

' The character styles of a range as runList: [style]text[style]text ...
Private Function StyleRuns(ByVal someRng As Word.Range) As String
    Dim oneChar As Word.Range
    Dim styleNow As String
    Dim styleBefore As String
    Dim runList As String
    For Each oneChar In someRng.Characters
        styleNow = CharStyleName(oneChar)
        If styleNow <> styleBefore Then runList = runList & "[" & styleNow & "]"
        runList = runList & Replace(oneChar.Text, vbCr, "")
        styleBefore = styleNow
    Next oneChar
    StyleRuns = runList
End Function
