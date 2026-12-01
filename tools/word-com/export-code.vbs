' export-code.vbs - export the VBA modules of the docm to its src folder, then run the casing normalizer, with Word starting NO program.
'
'   cscript //nologo export-code.vbs [<docm>]          (or double-click export-code.bat beside the docm)
'
' RT-159 (owner 2026-12-01): EXPORT_THE_CODE started normalize_vba.bat (then in py/) through cmd.exe from Word. Malwarebytes (rule
' Exploit.OfficeSpawningBatchCommands) kills a Word that starts cmd.exe, so the export finished but Word closed and the normalizer
' never ran (38 files of casing drift). This script does both from outside Word:
'   1. Word: attaches to the Word that is already running and finds the docm in it (default: Blank Bible Copy.docm in the
'      aeBibleClass folder, the folder above this script's tools folder), activates it and runs
'      basTEST_aeWordGitClass.aeWordGitClassTest there: the module export of EXPORT_THE_CODE, without its Shell call. Word stays
'      open and nothing is saved. The export first asks (Yes/No) before it deletes the old module files of src: answer it in Word.
'      With no Word running, it opens the docm read-only in a visible Word of its own and quits that Word after.
'   2. Outside Word: wsl.exe --exec python3 -I <folder>/py/normalize_vba.py <folder>/src, the same step as normalize_vba.bat beside the docm.
' Exit 0 = exported and normalized; 1 = a step failed (the reason is printed).
Option Explicit

Dim gFso, gWord, gDoc, gOwnWord
Set gFso = CreateObject("Scripting.FileSystemObject")

Function Bs()
  Bs = Chr(92)
End Function

Function DefaultDocm()
  Dim toolsFolder
  toolsFolder = gFso.GetParentFolderName(WScript.ScriptFullName)            ' .../aeBibleClass/tools/word-com
  DefaultDocm = gFso.BuildPath(gFso.GetParentFolderName(gFso.GetParentFolderName(toolsFolder)), "Blank Bible Copy.docm")
End Function

Function WslPath(winPath)
  Dim p
  p = Replace(winPath, Bs(), "/")
  If Mid(p, 2, 1) = ":" Then p = "/mnt/" & LCase(Left(p, 1)) & Mid(p, 3)
  WslPath = p
End Function

Sub Quit(code, text)
  WScript.Echo text
  If gOwnWord And Not IsEmpty(gWord) Then
    On Error Resume Next
    If Not IsEmpty(gDoc) Then gDoc.Close False
    gWord.Quit
  End If
  WScript.Quit code
End Sub

' The docm in the running Word (or a hidden Word of our own when none runs).
Sub FindDocument(docm)
  Dim d
  gOwnWord = False
  On Error Resume Next
  Set gWord = GetObject(, "Word.Application")
  If Err.Number <> 0 Then
    Err.Clear
    Set gWord = CreateObject("Word.Application")
    If Err.Number <> 0 Then Quit 1, "FAILED: cannot start Word (" & Err.Description & ")"
    gOwnWord = True
    gWord.Visible = True   ' the export asks before it deletes the old src files: the question must be answerable
    gWord.DisplayAlerts = 0
    Set gDoc = gWord.Documents.Open(docm, False, True, False)
    If Err.Number <> 0 Then Quit 1, "FAILED: cannot open " & docm & " (" & Err.Description & ")"
    WScript.Echo "no Word was running: opened " & docm & " read-only in a Word of its own (visible: answer the export question there)"
    Exit Sub
  End If
  On Error GoTo 0
  For Each d In gWord.Documents
    If LCase(d.FullName) = LCase(docm) Then Set gDoc = d
  Next
  If IsEmpty(gDoc) Then Quit 1, "FAILED: " & docm & " is not open in the running Word: open it there (or close every Word) and run this again"
  WScript.Echo "attached to the running Word: " & docm
End Sub

Sub ExportModules()
  Dim t0
  gDoc.Activate
  ' The export asks Yes/No in Word before it deletes the old module files. Bring Word to the front first: from a console the
  ' question otherwise opens behind this window and the run seems to do nothing (owner, 2026-12-01). This process is in the
  ' foreground when it starts, so Windows lets it hand the foreground to Word.
  On Error Resume Next
  gWord.Activate
  CreateObject("WScript.Shell").AppActivate gDoc.Windows(1).Caption
  On Error GoTo 0
  WScript.Echo "answer the question in Word now (Yes = replace the module files in src); if you do not see it, click Word on the taskbar"
  t0 = Timer
  On Error Resume Next
  gWord.Run "basTEST_aeWordGitClass.aeWordGitClassTest"
  If Err.Number <> 0 Then Quit 1, "FAILED: the module export raised error " & Err.Number & ": " & Err.Description
  On Error GoTo 0
  WScript.Echo "1. modules exported in " & FormatNumber(Timer - t0, 1) & " s (Word starts no program; nothing saved)"
End Sub

Function Normalize(folder)
  Dim exec, outText, script
  script = gFso.BuildPath(gFso.BuildPath(folder, "py"), "normalize_vba.py")
  If Not gFso.FileExists(script) Then Quit 1, "FAILED: no normalizer at " & script
  Set exec = CreateObject("WScript.Shell").Exec("wsl.exe --exec python3 -I " & Chr(34) & WslPath(script) & Chr(34) & " " & _
    Chr(34) & WslPath(gFso.BuildPath(folder, "src")) & Chr(34))
  ' Read the output while it runs: waiting on Status first deadlocks once the output pipe is full (found 2026-12-01).
  Do While Not exec.StdOut.AtEndOfStream
    WScript.Echo exec.StdOut.ReadLine
  Loop
  outText = exec.StdErr.ReadAll
  If Len(outText) > 0 Then WScript.Echo outText
  Do While exec.Status = 0
    WScript.Sleep 100
  Loop
  Normalize = exec.ExitCode
End Function

Dim docm, rc
If WScript.Arguments.Count > 0 Then docm = gFso.GetAbsolutePathName(WScript.Arguments(0)) Else docm = DefaultDocm()
If Not gFso.FileExists(docm) Then Quit 1, "FAILED: no docm at " & docm
FindDocument docm
ExportModules
If gOwnWord Then
  gDoc.Close False
  gWord.Quit
  gOwnWord = False
End If
rc = Normalize(gFso.GetParentFolderName(docm))
If rc <> 0 Then Quit 1, "FAILED: the normalizer ended with exit code " & rc
WScript.Echo "2. normalized: src is safe to commit (check git status)"
WScript.Quit 0
