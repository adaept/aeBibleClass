Attribute VB_Name = "basDataFiles"
'
' basDataFiles - read the data files beside the docm (R1217-19 MP-2, 2026-12-31). UTF-8 text read with ADODB.Stream;
' a line that starts with "#" and an empty line are skipped.
'   ReadKeyValueFile  "key = value" lines as a Scripting.Dictionary (data/historical-parallels.<tag>.txt, data/tests.<tag>.txt)
'   ReadTsvRows       the TAB-separated rows of a table as a Collection of String arrays (data/tests.tsv)
' Both return Nothing when the file is missing (silently) or cannot be read (with the reason on the Immediate window).
'   AnsiSafe          the other way: a snippet for a report file the tests write as ANSI (moved here from basTestState with
'                     R1217-19 MPD-10, 2026-12-31: it holds no state, the family test classes and aeBibleClass share it)
Option Explicit

Private Const AD_TYPE_TEXT As Long = 2                ' ADODB.Stream: a text stream
Private Const COMMENT_MARK As String = "#"
Private Const KEY_SEPARATOR As String = "="

' The lines of a UTF-8 text file without their line ends; False when the file is missing or cannot be read.
Private Function ReadUtf8Lines(ByVal sPath As String, ByRef vLines As Variant) As Boolean
    Dim oStream As Object
    On Error GoTo PROC_ERR
    If Len(Dir$(sPath)) = 0 Then Exit Function
    Set oStream = CreateObject("ADODB.Stream")
    oStream.Type = AD_TYPE_TEXT
    oStream.Charset = "utf-8"
    oStream.Open
    oStream.LoadFromFile sPath
    vLines = Split(Replace(oStream.ReadText, vbCr, vbNullString), vbLf)
    oStream.Close
    ReadUtf8Lines = True
    Exit Function
PROC_ERR:
    Debug.Print "basDataFiles: cannot read " & sPath & " (error " & Err.Number & ": " & Err.Description & ")"
End Function

' The "key = value" lines of a file; spaces around the key and the value are trimmed, a later key replaces an earlier one.
Public Function ReadKeyValueFile(ByVal sPath As String) As Object
    Dim vLines As Variant
    Dim vLine As Variant
    Dim sLine As String
    Dim nEq As Long
    Dim oData As Object
    If Not ReadUtf8Lines(sPath, vLines) Then Exit Function
    Set oData = CreateObject("Scripting.Dictionary")
    For Each vLine In vLines
        sLine = Trim$(vLine)
        nEq = InStr(sLine, KEY_SEPARATOR)
        If Left$(sLine, 1) <> COMMENT_MARK And nEq > 1 Then oData(Trim$(Left$(sLine, nEq - 1))) = Trim$(Mid$(sLine, nEq + 1))
    Next vLine
    Set ReadKeyValueFile = oData
End Function

' The rows of a TAB-separated file, each as the String array of its fields (not trimmed).
Public Function ReadTsvRows(ByVal sPath As String) As Collection
    Dim vLines As Variant
    Dim vLine As Variant
    Dim oRows As Collection
    If Not ReadUtf8Lines(sPath, vLines) Then Exit Function
    Set oRows = New Collection
    For Each vLine In vLines
        If Len(vLine) > 0 And Left$(vLine, 1) <> COMMENT_MARK Then oRows.Add Split(vLine, vbTab)
    Next vLine
    Set ReadTsvRows = oRows
End Function

' A snippet for a report file opened as ANSI (CreateTextFile(..., False)): a character the ANSI code page cannot hold is written as
' U+XXXX. Without it TextStream.WriteLine stops with Err 5 (Test 93 on the timeline tables' arrow U+2192, owner's run 2026-12-27).
Public Function AnsiSafe(ByVal sText As String) As String
    Dim charIndex As Long
    Dim oneChar As String
    For charIndex = 1 To Len(sText)
        oneChar = Mid$(sText, charIndex, 1)
        If Chr$(Asc(oneChar)) <> oneChar Then oneChar = "U+" & Right$("000" & Hex$(AscW(oneChar) And &HFFFF&), 4)
        AnsiSafe = AnsiSafe & oneChar
    Next charIndex
End Function
