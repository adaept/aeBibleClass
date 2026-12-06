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
'   ? CreateDivineNameStyle              creates the style when it is missing and (re)sets its specification; returns 1 when created,
'                                        0 when it already existed, -1 = failed (DivineNameStyleLastError). Never touches text: it
'                                        compares the text length before and after. Run it on a COPY first.

Public Const STYLE_DIVINE_NAME As String = "DivineName"
' Which version of this module is loaded (changes with every edit; printed by DescribeDivineNameStyle).
Public Const DIVINE_NAME_STYLE_VERSION As String = "2026-12-06 c (K-12 step 1: create and check the style; helper renamed StyleBaseName, no casing clash)"

Private Const BASE_CHARACTER_STYLE As String = "Default Paragraph Font"

Private m_LastError As String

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

' One line per difference from the specification, separated by vbLf ("" = matches). A missing style is one difference.
Private Function SpecDifferences(ByVal oDoc As Word.Document) As String
    Dim oStyle As Word.Style
    Dim s As String

    Set oStyle = FindStyle(oDoc, STYLE_DIVINE_NAME)
    If oStyle Is Nothing Then
        SpecDifferences = STYLE_DIVINE_NAME & " is missing"
        Exit Function
    End If
    If oStyle.Type <> wdStyleTypeCharacter Then s = s & "type " & oStyle.Type & ", expected character (" & wdStyleTypeCharacter & ")" & vbLf
    If StyleBaseName(oStyle) <> BASE_CHARACTER_STYLE Then s = s & "based on [" & StyleBaseName(oStyle) & "], expected [" & BASE_CHARACTER_STYLE & "]" & vbLf
    If oStyle.Font.SmallCaps <> True Then s = s & "small caps " & oStyle.Font.SmallCaps & ", expected True" & vbLf
    If oStyle.Font.AllCaps <> False Then s = s & "all caps " & oStyle.Font.AllCaps & ", expected False" & vbLf
    If oStyle.Font.Bold <> False Then s = s & "bold " & oStyle.Font.Bold & ", expected False" & vbLf
    If oStyle.Font.Italic <> False Then s = s & "italic " & oStyle.Font.Italic & ", expected False" & vbLf
    If Len(s) > 0 Then s = Left$(s, Len(s) - 1)
    SpecDifferences = s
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

Public Sub DescribeDivineNameStyle(Optional ByVal sDocName As String = "")
    Dim oDoc As Word.Document
    Dim oStyle As Word.Style
    Dim sDiff As String

    On Error GoTo PROC_ERR
    Set oDoc = ResolveDoc(sDocName)
    Debug.Print "basDivineNameStyle " & DIVINE_NAME_STYLE_VERSION & " | document " & oDoc.Name
    Set oStyle = FindStyle(oDoc, STYLE_DIVINE_NAME)
    If oStyle Is Nothing Then
        Debug.Print STYLE_DIVINE_NAME & " | MISSING"
        Exit Sub
    End If
    Debug.Print STYLE_DIVINE_NAME & " | type " & oStyle.Type & " | base [" & StyleBaseName(oStyle) & "] | small caps " & oStyle.Font.SmallCaps & _
                " | all caps " & oStyle.Font.AllCaps & " | in use " & oStyle.InUse & " | priority " & oStyle.Priority & _
                " | unhide when used " & oStyle.UnhideWhenUsed
    sDiff = SpecDifferences(oDoc)
    If Len(sDiff) = 0 Then
        Debug.Print STYLE_DIVINE_NAME & " | matches the specification"
    Else
        Debug.Print STYLE_DIVINE_NAME & " | differs: " & Replace(sDiff, vbLf, "; ")
    End If
    Exit Sub
PROC_ERR:
    Debug.Print "DescribeDivineNameStyle: " & Err.Number & " " & Err.Description
End Sub

Public Function CreateDivineNameStyle(Optional ByVal sDocName As String = "") As Long
    Dim oDoc As Word.Document
    Dim oStyle As Word.Style
    Dim nCreated As Long
    Dim nLenBefore As Long
    Dim sDiff As String

    On Error GoTo PROC_ERR
    m_LastError = ""
    Set oDoc = ResolveDoc(sDocName)
    nLenBefore = Len(oDoc.Content.Text)

    Set oStyle = FindStyle(oDoc, STYLE_DIVINE_NAME)
    If oStyle Is Nothing Then
        Set oStyle = oDoc.Styles.Add(name:=STYLE_DIVINE_NAME, Type:=wdStyleTypeCharacter)
        nCreated = 1
    ElseIf oStyle.Type <> wdStyleTypeCharacter Then
        m_LastError = "CreateDivineNameStyle: a style named " & STYLE_DIVINE_NAME & " exists but is not a character style (type " & oStyle.Type & "); nothing changed."
        Debug.Print m_LastError
        CreateDivineNameStyle = -1
        Exit Function
    End If

    ' A new character style is already based on Default Paragraph Font. Set the base only when it differs, and as the style OBJECT: Word
    ' resolves a style NAME in the ACTIVE document (error 5170 when another document is active, as under the COM harness).
    If StyleBaseName(oStyle) <> BASE_CHARACTER_STYLE Then oStyle.BaseStyle = oDoc.Styles(BASE_CHARACTER_STYLE)
    ' Only small caps is SET. Bold, italic and all caps are only checked (SpecDifferences): setting them to False would write an
    ' explicit "off" into the style, and a Lord inside italic or bold text would lose it.
    oStyle.Font.SmallCaps = True

    If Len(oDoc.Content.Text) <> nLenBefore Then
        m_LastError = "CreateDivineNameStyle: the document text length changed (" & nLenBefore & " -> " & Len(oDoc.Content.Text) & ")."
        Debug.Print m_LastError
        CreateDivineNameStyle = -1
        Exit Function
    End If
    sDiff = SpecDifferences(oDoc)
    If Len(sDiff) > 0 Then
        m_LastError = "CreateDivineNameStyle: the style differs from the specification after setting it: " & Replace(sDiff, vbLf, "; ")
        Debug.Print m_LastError
        CreateDivineNameStyle = -1
        Exit Function
    End If
    Debug.Print "CreateDivineNameStyle: " & IIf(nCreated = 1, "created", "already present, specification re-set") & _
                ". Text length unchanged (" & nLenBefore & "). Next: WordEditingConfig (gallery priority, Tests 77 and 78)."
    CreateDivineNameStyle = nCreated
    Exit Function
PROC_ERR:
    m_LastError = "CreateDivineNameStyle: " & Err.Number & " " & Err.Description
    Debug.Print m_LastError
    CreateDivineNameStyle = -1
End Function
