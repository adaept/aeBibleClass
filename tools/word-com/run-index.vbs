' run-index.vbs - regenerate and verify the Bible index of a LANGUAGE edition docx (RT-153, FU-135), in a hidden Word.
'
'   cscript //nologo run-index.vbs <src folder> <language docx> <result.txt>
'   cscript //nologo run-index.vbs <src folder> <exported docx> <result.txt> verify
'
' RT-158 (2026-12-01): with the fourth argument "verify" it runs only Pass 8 (VerifyBibleIndexPageNumbers, read-only) on the docx:
' the export's own Pass 8, run by the outer runner (aeRWB export-file-steps.mjs) after the file steps, so Word starts no shell.
' The docx is NOT changed in that mode; the last line of <result.txt> is the same "mismatches N".
'
' Imports every module of <src folder> into a scratch document (as run-pdf.vbs does) and runs
' basBibleOnlyExport.RegenerateBibleIndexInDocx on the docx: Pass 6 (repaginate, patch the index page numbers until stable),
' a save without rsid marks, then Pass 8 on the saved file. The docx IS changed (its index page numbers): give it a working
' copy in its own folder under C:/adaept/aeTest/ (rwb.pilot step 2 gives the copy in <work>/export/). The last line of
' <result.txt> is "mismatches N": N = 0 is the only good result, -1 = it could not run (see rpt/RegenerateBibleIndex.txt beside
' the docx). Runtime errors land in <result.txt>.err.txt. Refuses to run while any Word is open (README.md).
Option Explicit

Dim gWord, gScratch, gOut, gFso, gErrText, gOutPath

Sub RefuseIfWordRunning()
  Dim svc, procs
  Set svc = GetObject("winmgmts:" & Chr(92) & Chr(92) & "." & Chr(92) & "root" & Chr(92) & "cimv2")
  Set procs = svc.ExecQuery("select ProcessId from Win32_Process where Name = 'WINWORD.EXE'")
  If procs.Count > 0 Then
    WScript.Echo "A Word is already running (" & procs.Count & " process(es)). Close it first: CreateObject may hand this script that Word, and Quit would close it."
    WScript.Quit 2
  End If
End Sub

Sub Fail(text)
  gErrText = text & " (error " & Err.Number & ": " & Err.Description & ")"
  Err.Clear
End Sub

Sub Main(srcFolder, docx, routine)
  Dim folder, file, nm, n, tmp, t0, vbc, mismatches
  On Error Resume Next
  Set gWord = CreateObject("Word.Application")
  If Err.Number <> 0 Then Fail "cannot start Word": Exit Sub
  gWord.Visible = False
  gWord.DisplayAlerts = 0
  Set gScratch = gWord.Documents.Add()
  Set folder = gFso.GetFolder(srcFolder)
  gScratch.VBProject.VBComponents.Import folder.Files.Item("IaeLongProcessClass.cls").Path
  For Each file In folder.Files
    nm = file.Name
    If (LCase(Right(nm, 4)) = ".bas" Or LCase(Right(nm, 4)) = ".cls") And nm <> "ThisDocument.cls" And nm <> "Module1.bas" And Left(nm, 1) <> "X" And nm <> "IaeLongProcessClass.cls" Then
      gScratch.VBProject.VBComponents.Import file.Path
      If Err.Number <> 0 Then Fail "import failed: " & nm: Exit Sub
      n = n + 1
    End If
  Next
  gOut.WriteLine "imported " & n & " modules"
  ' A wrapper with its own error trap, so a runtime error inside the routine is written to <result.txt>.err.txt.
  Set vbc = gScratch.VBProject.VBComponents.Add(1)
  vbc.Name = "zRunIndex"
  vbc.CodeModule.AddFromString "Public Function zRun(ByVal docx As String, ByVal errFile As String) As Long" & vbCrLf & _
    "    On Error GoTo E" & vbCrLf & _
    "    zRun = basBibleOnlyExport." & routine & "(docx)" & vbCrLf & _
    "    Exit Function" & vbCrLf & _
    "E:" & vbCrLf & _
    "    zRun = -1" & vbCrLf & _
    "    Dim f As Integer: f = FreeFile" & vbCrLf & _
    "    Open errFile For Output As #f" & vbCrLf & _
    "    Print #f, Err.Number & "" | "" & Err.Description & "" | "" & Err.Source" & vbCrLf & _
    "    Close #f" & vbCrLf & _
    "End Function" & vbCrLf
  tmp = gFso.BuildPath(CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%"), "scratch-run-index.docm")
  If gFso.FileExists(tmp) Then gFso.DeleteFile tmp
  gScratch.SaveAs2 tmp, 13
  gScratch.Activate
  gOut.WriteLine "start " & Now & " docx " & docx
  gOut.Flush
  t0 = Timer
  Err.Clear
  mismatches = gWord.Run("zRunIndex.zRun", docx, gOutPath & ".err.txt")
  If Err.Number <> 0 Then Fail "the index routine raised an error": Exit Sub
  gOut.WriteLine "returned after " & FormatNumber(Timer - t0, 0) & " s"
  gOut.WriteLine "mismatches " & mismatches
End Sub

If WScript.Arguments.Count < 3 Then
  WScript.Echo "usage: cscript //nologo run-index.vbs <src folder> <language docx> <result.txt> [verify]"
  WScript.Quit 1
End If
Dim gRoutine
gRoutine = "RegenerateBibleIndexInDocx"
If WScript.Arguments.Count >= 4 Then
  If WScript.Arguments(3) <> "verify" Then
    WScript.Echo "the fourth argument can only be: verify"
    WScript.Quit 1
  End If
  gRoutine = "VerifyBibleIndexPageNumbers"
End If
RefuseIfWordRunning
Set gFso = CreateObject("Scripting.FileSystemObject")
gOutPath = WScript.Arguments(2)
Set gOut = gFso.CreateTextFile(WScript.Arguments(2), True, False)
Main WScript.Arguments(0), WScript.Arguments(1), gRoutine
If gErrText <> "" Then gOut.WriteLine "FAILED: " & gErrText
gOut.Close
On Error Resume Next
If Not gScratch Is Nothing Then gScratch.Close False
If Not gWord Is Nothing Then gWord.Quit
On Error GoTo 0
If gErrText <> "" Then
  WScript.Echo "FAILED: " & gErrText
  WScript.Quit 1
End If
WScript.Echo "done: " & WScript.Arguments(2)
