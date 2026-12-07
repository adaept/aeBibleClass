' run-and-save.vbs - run public functions of VBA modules against a COPY of a document in a hidden Word of its own, and SAVE the copy
' only when every function returned a number >= 0 (K-12 step 2, 2026-12-06; the writable twin of run-counts.vbs).
'
'   cscript //nologo run-and-save.vbs <copy.docm> <modules.bas;more.cls> <Module.Function;Module.Other> <result.txt>
'
' The modules are imported into a scratch document; the copy is opened WRITABLE with macros off (AutomationSecurity 3, so
' Document_Open never runs); each "Module.Function" is run with the copy's file name as its argument, in order, and its result written
' to <result.txt>. A result that is not a number, or is below 0, or a run error stops the run and the copy is closed WITHOUT saving.
' Refuses a copy outside C:\adaept\aeTest\ (never the real docm). Example (K-12 step 2):
'   run-and-save.vbs C:\adaept\aeTest\k12-style\copy.docm C:\adaept\aeBibleClass\src\basDivineNameStyle.bas
'     "basDivineNameStyle.CreateDivineNameStyle;basDivineNameStyle.ApplyDivineNameStyle;basDivineNameStyle.ApplyDivineNameStyle" result.txt
' Rules (README.md): close every Word first (refused otherwise); verify the SAVED file afterwards, outside Word.
Option Explicit

Const SAFE_ROOT = "c:\adaept\aetest\"
Const FORMAT_DOCM = 13

Dim gWord, gScratch, gDoc, gOut, gFso, gErrText, gAllOk

Sub RefuseIfWordRunning()
  Dim svc, procs
  Set svc = GetObject("winmgmts:\\.\root\cimv2")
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

Sub Main(target, modules, funcs)
  Dim m, fn, tmp, dn, res
  On Error Resume Next
  Set gWord = CreateObject("Word.Application")
  If Err.Number <> 0 Then Fail "cannot start Word": Exit Sub
  gWord.Visible = False
  gWord.DisplayAlerts = 0
  Set gScratch = gWord.Documents.Add()
  For Each m In Split(modules, ";")
    gScratch.VBProject.VBComponents.Import Trim(m)
    If Err.Number <> 0 Then Fail "import failed: " & m: Exit Sub
  Next
  tmp = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%") & "\scratch-run-and-save.docm"
  If gFso.FileExists(tmp) Then gFso.DeleteFile tmp
  gScratch.SaveAs2 tmp, FORMAT_DOCM
  gWord.AutomationSecurity = 3
  Set gDoc = gWord.Documents.Open(target, False, False)
  If Err.Number <> 0 Then Fail "cannot open " & target: Exit Sub
  gScratch.Activate
  dn = gDoc.Name
  gOut.WriteLine "document " & dn & ", text length " & Len(gDoc.Content.Text)
  gAllOk = True
  For Each fn In Split(funcs, ";")
    res = gWord.Run(Trim(fn), dn)
    If Err.Number <> 0 Then Fail "run failed: " & fn: gAllOk = False: Exit Sub
    gOut.WriteLine Trim(fn) & " = " & res
    If Not IsNumeric(res) Then gAllOk = False: gOut.WriteLine "STOP: not a number": Exit Sub
    If CDbl(res) < 0 Then gAllOk = False: gOut.WriteLine "STOP: below 0": Exit Sub
  Next
  gOut.WriteLine "text length after " & Len(gDoc.Content.Text)
  Err.Clear
  gDoc.Save
  If Err.Number <> 0 Then Fail "save failed": gAllOk = False: Exit Sub
  gOut.WriteLine "SAVED " & target
End Sub

If WScript.Arguments.Count < 4 Then
  WScript.Echo "usage: cscript //nologo run-and-save.vbs <copy.docm> <modules.bas;more.cls> <Module.Function;...> <result.txt>"
  WScript.Quit 1
End If
' Forward slashes are accepted (C:/adaept/aeTest/...): the guard compares the path with / turned into \ (2026-12-06).
If LCase(Left(Replace(WScript.Arguments(0), "/", "\"), Len(SAFE_ROOT))) <> SAFE_ROOT Then
  WScript.Echo "refused: the copy must be under C:\adaept\aeTest\ (" & WScript.Arguments(0) & ")"
  WScript.Quit 1
End If
RefuseIfWordRunning
Set gFso = CreateObject("Scripting.FileSystemObject")
Set gOut = gFso.CreateTextFile(WScript.Arguments(3), True, False)
Main WScript.Arguments(0), WScript.Arguments(1), WScript.Arguments(2)
If gErrText <> "" Then gOut.WriteLine "FAILED: " & gErrText
If Not gAllOk Then gOut.WriteLine "NOT SAVED"
gOut.Close
On Error Resume Next
If Not gDoc Is Nothing Then gDoc.Close False
If Not gScratch Is Nothing Then gScratch.Close False
If Not gWord Is Nothing Then gWord.Quit
On Error GoTo 0
If gErrText <> "" Or Not gAllOk Then
  WScript.Echo "NOT SAVED: see " & WScript.Arguments(3)
  WScript.Quit 1
End If
WScript.Echo "done: " & WScript.Arguments(3)
