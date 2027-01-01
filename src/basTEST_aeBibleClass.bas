Attribute VB_Name = "basTEST_aeBibleClass"
Option Explicit
Option Compare Text
Option Private Module

Public Const MODULE_NOT_EMPTY_DUMMY As String = vbNullString

' Default Usage:
' Run all tests in immediate window:
'   RUN_THE_TESTS
' Run a specific test in immediate window:
'   RUN_THE_TESTS(1)
' Show debug output in immediate window:
'   RUN_THE_TESTS("varDebug")
' Run without the start question (an unattended run, FU-188), all tests or one:
'   RUN_THE_TESTS autoYes:=True
'   RUN_THE_TESTS 1, True
' Version is set in BibleClassVERSION As String
'   BibleClassVERSION is found in Class Modules BibleClass

Public Function RUN_THE_TESTS(Optional ByVal varDebug As Variant, Optional ByVal autoYes As Boolean = False) As Boolean
    On Error GoTo PROC_ERR
    If IsMissing(varDebug) Then
        aeBibleClassTest autoYes:=autoYes
    ElseIf varDebug = "varDebug" Then
        Debug.Print "Running in varDebug Mode!"
        aeBibleClassTest varDebug:="varDebug", autoYes:=autoYes
    ElseIf VarType(varDebug) = vbInteger Then
        'Debug.Print "@@@ varDebug = " & varDebug
        aeBibleClassTest varDebug:=varDebug, autoYes:=autoYes
    End If
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure RUN_THE_TESTS of Module basTEST_aeBibleClass"
    Resume PROC_EXIT
End Function

Public Function aeBibleClassTest(Optional ByVal varDebug As Variant, Optional ByVal autoYes As Boolean = False) As Boolean

    On Error GoTo PROC_ERR

    Dim oWordBibleObjects As aeBibleClass
    Set oWordBibleObjects = New aeBibleClass
    oWordBibleObjects.AutoConfirm = autoYes   ' FU-188: True skips the start question
    Dim bln1 As Boolean

    Debug.Print
    Debug.Print "vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv"
    Debug.Print "1. aeBibleClassTest => TheBibleClassTests"
    Debug.Print "aeBibleClassTest"
    If IsMissing(varDebug) Then
        Debug.Print , "varDebug IS missing so no parameter is passed to TheBibleClassTests"
        Debug.Print , "DEBUGGING IS OFF"
        bln1 = oWordBibleObjects.TheBibleClassTests()
    ElseIf varDebug = "varDebug" Then
        Debug.Print , "varDebug IS NOT missing so blnDebug is set to True"
        bln1 = oWordBibleObjects.TheBibleClassTests("WithDebugging")
    ElseIf VarType(varDebug) = vbInteger Then
        Debug.Print "### Running Test " & varDebug  ', "varDebug = " & varDebug
        bln1 = oWordBibleObjects.TheBibleClassTests(varDebug)
    Else
        Debug.Print "Unexpected Parameter !!!"
    End If
    Debug.Print "^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^"
    Debug.Print

PROC_EXIT:
    Exit Function
PROC_ERR:
    If Err = 6068 Then ' VBA Project Not Trusted - "Programmatic access to the Visual Basic Project is not trusted..."
        Debug.Print "VBA Project Not Trusted"; " ["; "aeBibleClassTest"; "]"
    Else
        Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                    ") in procedure aeBibleClassTest of Module basTEST_aeBibleClass"
    End If
    Resume PROC_EXIT
End Function

'=======================================================================================
' Procedure : GitAutoTagRelease
' Purpose   : Automatically tag a release and push it to GitHub from within Word.
' Notes     :
'   - Requires Git installed and configured on the system.
'   - Adjust sRepoPath, sTag, sBranch as needed for your project.
'   - Uses WScript.Shell to execute Git CLI commands in audit-safe batch.
'   - Tag is created with annotation (-a) and pushed to remote.
'   - Output is logged to Immediate Window for audit traceability.
'   - Extendable with error handling, tag existence checks, or version bump logic.
' Audit     :
'   - Logs both [TAG] and [PUSH] output to aid changelog verification.
'   - Safe to wrap inside session-aware macro runners or audit triggers.
'=======================================================================================
Public Sub GitAutoTagRelease()
    On Error GoTo PROC_ERR
    Const sTag As String = "v0.1.1"
    Const sMessage As String = "Release version 0.1.1"
    Const sBranch As String = "main" ' adjust if needed
    Dim sRepoPath As String: sRepoPath = RepoFolder() ' local repo folder (R1217-13)
    Dim shellCmd As String, cmdOutput As String, errOutput As String
    Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
    Dim oExec As Object

    If GitTagExists(sRepoPath, sTag) Then
        Debug.Print "Tag " & sTag & " already exists. Aborting push."
        GoTo PROC_EXIT
    End If

    ' Navigate to repo and tag release
    shellCmd = "cmd.exe /c cd /d """ & sRepoPath & """ && git tag -a " & sTag & " -m """ & sMessage & """"
    Set oExec = wsh.Exec(shellCmd)
    cmdOutput = oExec.StdOut.ReadAll
    errOutput = oExec.StdErr.ReadAll
    If Len(errOutput) > 0 Then
        Debug.Print "[TAG ERROR] " & errOutput
        Debug.Print "Git tag failed:" & vbCrLf & errOutput; " ["; "Git Tag"; "]"
        GoTo PROC_EXIT
    End If
    Debug.Print "[TAG] " & cmdOutput

    ' Push the tag to GitHub
    shellCmd = "cmd.exe /c cd /d """ & sRepoPath & """ && git push origin " & sTag
    Set oExec = wsh.Exec(shellCmd)
    cmdOutput = oExec.StdOut.ReadAll
    errOutput = oExec.StdErr.ReadAll
    If Len(errOutput) > 0 Then
        Debug.Print "[PUSH ERROR] " & errOutput
        Debug.Print "Git push failed:" & vbCrLf & errOutput; " ["; "Git Push"; "]"
        GoTo PROC_EXIT
    End If
    Debug.Print "[PUSH] " & cmdOutput

    Debug.Print "Git tag " & sTag & " created and pushed successfully."
PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure GitAutoTagRelease of Module basTEST_aeBibleClass"
    Resume PROC_EXIT
End Sub

'=======================================================================================
' Function  : GitTagExists
' Purpose   : Check whether a Git tag (e.g., "v0.1.1") already exists in the local repo.
' Notes     :
'   - Uses WScript.Shell to run `git tag` and check for a match.
'   - Returns True if the tag exists; False otherwise.
'   - Call before creating or pushing a new release tag to avoid conflicts.
'   - Logs Result to Immediate Window for audit traceability.
' Audit     :
'   - Ensures tagging is idempotent and reversible.
'   - Extendable to check remote tags via `git ls-remote --tags`.
'=======================================================================================
Private Function GitTagExists(sRepoPath As String, sTag As String) As Boolean
    On Error GoTo PROC_ERR
    Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
    Dim cmd As String, execObj As Object, Result As String

    cmd = "cmd.exe /c cd /d """ & sRepoPath & """ && git tag"
    Set execObj = wsh.Exec(cmd)
    Result = execObj.StdOut.ReadAll

    If InStr(Result, sTag) > 0 Then
        Debug.Print "[TAG CHECK] Tag '" & sTag & "' already exists."
        GitTagExists = True
    Else
        Debug.Print "[TAG CHECK] Tag '" & sTag & "' does not exist."
        GitTagExists = False
    End If
PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure GitTagExists of Module basTEST_aeBibleClass"
    Resume PROC_EXIT
End Function

