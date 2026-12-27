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
' Every property access happens inside the helper, so nothing the old Resume Next protected is evaluated by the caller.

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
