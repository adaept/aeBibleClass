Attribute VB_Name = "basTestState"
Option Explicit
Option Compare Text
Option Private Module

' Classification: QA / test support (RUN_THE_TESTS). Not used by runtime ribbon navigation.
'
' basTestState - the state a test function shares with the runner of aeBibleClass (R1217-19 MP-3b, 2026-12-31): the First-hit
' hint of the current test and the error of its function. It is a standard module, so the family modules (basTestsNotes, ...)
' and the class read and write the same values. aeBibleClass.GetPassFail clears it before each test (ClearTestState) and reads
' it after (TestHint, FunctionErrorRaised, LastFunctionError).

Private m_hint As String            ' the first violation of the current test, set by its function
Private m_functionError As Boolean  ' True after any test function's PROC_ERR (NoteFunctionError)
Private m_errorText As String       ' that error: procedure, Err number and text
Private m_softHyphenSplit As String ' Test 102: its main and footnote counts, the {split} of its FAIL hint (RT-146a)

Public Property Get TestHint() As String
    TestHint = m_hint
End Property

Public Property Let TestHint(ByVal sHint As String)
    m_hint = sHint
End Property

Public Property Get SoftHyphenSplit() As String
    SoftHyphenSplit = m_softHyphenSplit
End Property

Public Property Let SoftHyphenSplit(ByVal sSplit As String)
    m_softHyphenSplit = sSplit
End Property

' Called in every PROC_ERR of a test function and of the class, so the error is kept for the report (owner bug 2026-12-27: the
' Immediate window loses it past about 200 lines). No On Error here: Err still holds the error of the caller.
Public Sub NoteFunctionError(ByVal procName As String)
    m_functionError = True
    m_errorText = procName & ": Err " & Err.Number & " " & Err.Description
End Sub

Public Function FunctionErrorRaised() As Boolean
    FunctionErrorRaised = m_functionError
End Function

Public Function LastFunctionError() As String
    LastFunctionError = m_errorText
End Function

' Before each test: no error, no hint, no Test 102 split.
Public Sub ClearTestState()
    m_functionError = False
    m_errorText = ""
    m_hint = ""
    m_softHyphenSplit = ""
End Sub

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
