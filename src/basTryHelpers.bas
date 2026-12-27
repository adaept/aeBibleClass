Attribute VB_Name = "basTryHelpers"
Option Explicit
Option Compare Text
Option Private Module

' Classification: shared helpers (R1224-17, aeBibleAddin review 2026-12-24, owner 2026-12-26). Not used by the aeRibbon modules.
'
' One place for the calls whose failure is an expected answer ("is there a style of this name?"). They used to be written out in
' each module as On Error Resume Next, the call, On Error GoTo ... Each helper here catches its own error with a label, so no
' Resume Next stays open and the caller's own error handler stays as it was.
'
' Do not call these from the modules copied into aeRibbon/src (aeBibleCitationClass.cls, aeRibbonClass.cls, basBibleRibbonSetup.bas,
' basSBL_VerseCountsGenerator.bas, basUIStrings.bas): this module is not part of aeRibbon.

' The style of this name in oDoc, or Nothing when there is none. Replaces the copies that were in basDivineNameStyle and
' basRwbFrontMatter (FindStyle) and the written-out lookups of 10 modules.
Public Function FindStyle(ByVal oDoc As Word.Document, ByVal sName As String) As Word.Style
    On Error GoTo NOT_FOUND
    Set FindStyle = oDoc.Styles(sName)
    Exit Function
NOT_FOUND:
    Set FindStyle = Nothing
End Function

' True when oDoc has a style of this name. Replaces the copies that were in basAuthorStyles (Public) and basBibleOnlyExport (Private).
Public Function StyleExists(ByVal oDoc As Word.Document, ByVal sName As String) As Boolean
    StyleExists = Not FindStyle(oDoc, sName) Is Nothing
End Function

' Batch 2 (family B): style names. Each returns "" when the name cannot be read; a caller with another fallback maps "" to it.
' The rule for every caller: the argument is a variable, or a property that was already read on an earlier line or cannot fail
' (a paragraph's Range); whatever can fail is read inside the helper, so the caller evaluates nothing the old Resume Next protected.

' The name of a style's base style, or "" when it has none. Replaces the copy that was in basDivineNameStyle.
Public Function StyleBaseName(ByVal oStyle As Object) As String
    On Error GoTo NOT_READ
    StyleBaseName = CStr(oStyle.BaseStyle)
NOT_READ:
End Function

' The character style of a range, or "" when the range mixes character styles (Word then returns Nothing). Replaces the copy
' that was in basDivineNameStyle.
Public Function CharStyleName(ByVal oRng As Object) As String
    On Error GoTo NOT_READ
    CharStyleName = oRng.CharacterStyle.NameLocal
NOT_READ:
End Function

' The character style of the document range lStart to lEnd, or "".
Public Function CharStyleNameAt(ByVal oDoc As Word.Document, ByVal lStart As Long, ByVal lEnd As Long) As String
    On Error GoTo NOT_READ
    CharStyleNameAt = oDoc.Range(lStart, lEnd).CharacterStyle.NameLocal
NOT_READ:
End Function

' The paragraph style of the first paragraph of a range, or "".
Public Function ParagraphStyleName(ByVal oRng As Object) As String
    On Error GoTo NOT_READ
    ParagraphStyleName = oRng.Paragraphs(1).Style.NameLocal
NOT_READ:
End Function

' The style of anything with a Style property (a range, a paragraph range, a table), or "".
Public Function StyleNameOf(ByVal oItem As Object) As String
    On Error GoTo NOT_READ
    StyleNameOf = CStr(oItem.Style.NameLocal)
NOT_READ:
End Function

' Batch 3 (family C): closing files in exit and error paths. Every On Error statement resets Err, here and in the caller, so an
' error handler reports Err (Debug.Print, the text given to PrintLineQuietly) BEFORE it calls these. The old written-out form
' put On Error Resume Next before the report, so the report showed error 0 whenever a file was open (fixed 2026-12-26).

' Closes a file number of Open ... As #n; nothing when it is 0 or the close fails (already closed).
Public Sub CloseFileQuietly(ByVal nFile As Long)
    If nFile <= 0 Then Exit Sub
    On Error GoTo NOT_CLOSED
    Close #nFile
NOT_CLOSED:
End Sub

' Writes one line to an open file number; nothing when it is 0 or the write fails. sText is built by the caller, before Err is reset.
Public Sub PrintLineQuietly(ByVal nFile As Long, ByVal sText As String)
    If nFile <= 0 Then Exit Sub
    On Error GoTo NOT_WRITTEN
    Print #nFile, sText
NOT_WRITTEN:
End Sub

' Closes a text stream (Scripting.TextStream or ADODB.Stream); nothing when it is Nothing or already closed.
Public Sub CloseStreamQuietly(ByVal oStream As Object)
    If oStream Is Nothing Then Exit Sub
    On Error GoTo NOT_CLOSED
    oStream.Close
NOT_CLOSED:
End Sub

' Batch 4 (families D, G, E, F): documents, page numbers, font properties. Like the ones above: call them after any report of
' Err, and pass a variable (the rule above). Not in an error handler whose PROC_EXIT does work that can fail (a report write):
' there the handler's Resume Next still covers PROC_EXIT after Resume, and with a helper an error in PROC_EXIT would loop
' back to PROC_ERR (RegenerateBibleIndexInDocx and ExportScripturePdf keep their Resume Next for that reason).

' Closes a document without saving it; nothing when it is Nothing or already closed.
Public Sub CloseDocumentUnsaved(ByVal oDoc As Object)
    If oDoc Is Nothing Then Exit Sub
    On Error GoTo NOT_CLOSED
    oDoc.Close SaveChanges:=wdDoNotSaveChanges
NOT_CLOSED:
End Sub

' Makes oPrevious the active document again, unless it is Nothing or is oCurrent; nothing when that fails (closed meanwhile).
Public Sub RestorePreviousDocument(ByVal oPrevious As Object, ByVal oCurrent As Object)
    If oPrevious Is Nothing Then Exit Sub
    If oPrevious Is oCurrent Then Exit Sub
    On Error GoTo NOT_ACTIVATED
    oPrevious.Activate
NOT_ACTIVATED:
End Sub

' The page number where a range ends, or -1 when Word cannot say.
Public Function PageNumberOf(ByVal oRng As Object) As Long
    PageNumberOf = -1
    On Error GoTo NOT_READ
    PageNumberOf = oRng.Information(wdActiveEndPageNumber)
NOT_READ:
End Function

' The font name of a style or range ("" when it cannot be read, or when a range mixes fonts and Word returns "").
Public Function FontNameOf(ByVal oItem As Object) As String
    On Error GoTo NOT_READ
    FontNameOf = oItem.Font.Name
NOT_READ:
End Function

' The font size of a style or range, or Empty when it cannot be read.
Public Function FontSizeOf(ByVal oItem As Object) As Variant
    FontSizeOf = Empty
    On Error GoTo NOT_READ
    FontSizeOf = oItem.Font.Size
NOT_READ:
End Function

' The font colour (RGB Long) of a style or range, or 0 when it cannot be read (the old written-out reads used 0 too).
Public Function FontColorOf(ByVal oItem As Object) As Long
    On Error GoTo NOT_READ
    FontColorOf = oItem.Font.Color
NOT_READ:
End Function
