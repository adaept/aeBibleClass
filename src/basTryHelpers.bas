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
