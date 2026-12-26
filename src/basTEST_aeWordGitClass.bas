Attribute VB_Name = "basTEST_aeWordGitClass"
Option Explicit
Option Compare Text
Option Private Module

Public Const MODULE_NOT_EMPTY_DUMMY As String = vbNullString

' Default Usage:
' The following folders are used if no custom configuration is provided:
'   aeWordGitType.SourceFolder = "C:\adaept\aeWordGit\src\"
' OR
'   aeWordGitType.UserSourceFolder = ActiveDocument.Path & "\src\"
' Run in immediate window:
'   EXPORT_THE_CODE
' Show debug output in immediate window:
'   EXPORT_THE_CODE("varDebug")
' Version is set in aeWordGitVERSION As String
'   aeWordGitVERSION is found in Class Module aeWordGitClass
'
' Custom Usage:
' Public Const FOLDER_FOR_VBA_PROJECT_FILES = "Z:\The\Source\Folder\srx.MYPROJECT\"
' For custom configuration of the output source folder in aeWordGitClassTest use:
' oDbObjects.SourceFolder = FOLDER_FOR_VBA_PROJECT_FILES
'

Public Function EXPORT_THE_CODE(Optional ByVal varDebug As Variant) As Boolean
    On Error GoTo PROC_ERR

    If IsMissing(varDebug) Then
        aeWordGitClassTest
    Else
        aeWordGitClassTest varDebug:="varDebug"
    End If

    ' The casing normalizer runs OUTSIDE Word (RT-159, owner 2026-12-01): Word must start no program. The Shell call of
    ' normalize_vba.bat that stood here made Malwarebytes (Exploit.OfficeSpawningBatchCommands) kill Word right after the export.
    ' One action for both steps: double-click export-code.bat beside the docm (Word stays open). After this export by hand:
    Debug.Print "EXPORT_THE_CODE: modules exported. Now run the normalizer OUTSIDE Word: double-click " & ThisDocument.Path & _
        Chr(92) & "normalize_vba.bat (next time export-code.bat beside the docm does both)."

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure EXPORT_THE_CODE of Module basTEST_aeWordGitClass"
    Resume PROC_EXIT
End Function

Public Function aeWordGitClassTest(Optional ByVal varDebug As Variant, _
    Optional ByVal varSrcFldr As Variant, _
    Optional ByVal varXmlFldr As Variant, _
    Optional ByVal varXmlData As Variant) As Boolean

    On Error GoTo PROC_ERR

    Dim oWordObjects As aeWordGitClass
    Set oWordObjects = New aeWordGitClass

    Dim bln1 As Boolean

    If CStr(varDebug) = "Error 448" Then
        Debug.Print , "varDebug is Not Used"
    End If

    If Not IsMissing(varSrcFldr) Then oWordObjects.SourceFolder = varSrcFldr      ' THE_SOURCE_FOLDER
    '''If Not IsMissing(varXmlFldr) Then oWordObjects.XMLFolder = varXmlFldr      ' THE_XML_FOLDER

Test1:
    '=============
    ' TEST 1
    '=============
    Debug.Print
    Debug.Print "vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv"
    Debug.Print "1. aeWordGitClassTest => DocumentTheWordCode"
    Debug.Print "aeWordGitClassTest"
    If IsMissing(varDebug) Then
        Debug.Print , "varDebug IS missing so no parameter is passed to DocumentTheWordCode"
        Debug.Print , "DEBUGGING IS OFF"
        bln1 = oWordObjects.DocumentTheWordCode()
    Else
        Debug.Print , "varDebug IS NOT missing so blnDebug is set to True"
        bln1 = oWordObjects.DocumentTheWordCode("WithDebugging")
    End If
    Debug.Print "^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^"
    Debug.Print

PROC_EXIT:
    Exit Function
PROC_ERR:
    If Err = 6068 Then ' VBA Project Not Trusted - "Programmatic access to the Visual Basic Project is not trusted..."
        Debug.Print "VBA Project Not Trusted"; " ["; "aeWordGitClassTest"; "]"
    Else
        Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                    ") in procedure aeWordGitClassTest of Module basTEST_aeWordGitClass"
    End If
    Resume PROC_EXIT
End Function

