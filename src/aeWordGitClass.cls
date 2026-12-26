VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "aeWordGitClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

'Copyright (c) 2018-2026 Peter F. Ennis
'SPDX-License-Identifier: LGPL-3.0-or-later OR LicenseRef-adaept-Commercial
'DUAL-LICENSED. You may use this file under EITHER of:
'  (1) the GNU Lesser General Public License, version 3.0 or (at your option)
'      any later version  -  https://www.gnu.org/licenses/lgpl-3.0.txt ; OR
'  (2) a commercial / proprietary license available from adaept (Peter Ennis),
'      permitting use in closed-source / proprietary works WITHOUT the LGPL
'      copyleft obligations. Contact the copyright holder for commercial terms.
'As the sole copyright holder, adaept may license this file under either option.
'This library is distributed WITHOUT ANY WARRANTY; without even the implied
'warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.

'================================================================================
' Author:   Peter F. Ennis
' Date:     September 17, 2026
' Comment:  Create class for Revision Control of Word VBA
' History:  See comment details, basChangeLog_aeWordGit, commit messages on GitHub
' GitHub:   https://github.com/adaept/aeWordGit
'================================================================================

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal lngMilliSeconds As Long)

Private Const aeWordGitVERSION As String = "0.1.0"
Private Const aeWordGitVERSION_DATE As String = "September 17, 2026"

Private Type mySetupType
    SourceFolder As String
    UserSourceFolder As String
    ImportFolder As String
End Type

' Ref: http://www.pcreview.co.uk/forums/macro-save-macros-t1918984p2.html
Private Const vbext_ct_StdModule As Long = 1
Private Const vbext_ct_ClassModule As Long = 2
Private Const vbext_ct_MSForm As Long = 3
Private Const vbext_ct_Document As Long = 100
Private Const E_FAIL As Long = -2147467259    ' Unspecified Error(E_FAIL)

Private aeWordGitType As mySetupType
Private aeWordGitSourceFolder As String
Private aeWordGitUserSourceFolder As String

Private Sub Class_Initialize()
    On Error GoTo PROC_ERR
    ' Ref: http://www.cadalyst.com/cad/autocad/programming-with-class-part-1-5050
    ' Ref: http://www.bigresource.com/Tracker/Track-vb-cyJ1aJEyKj/
    ' Ref: http://stackoverflow.com/questions/1731052/is-there-a-way-to-overload-the-constructor-initialize-procedure-for-a-class-in
    'MsgBox Application.VBE.ActiveVBProject.Name
    'MsgBox Application.Caption
    If Application.VBE.ActiveVBProject.Name = "aeWordGit" Then
        Application.Caption = Application.VBE.ActiveVBProject.Name & " " & aeWordGitVERSION
    End If
    ' Provide a default value for the SourceFolder and ImportFolder properties
    aeWordGitSourceFolder = "default"
    aeWordGitType.SourceFolder = SiblingFolder("aeWordGit") & "\src\"
    aeWordGitType.UserSourceFolder = ActiveDocument.Path & "\src\"

    Debug.Print "Class_Initialize"
    Debug.Print , "Default for aeWordGitSourceFolder = " & aeWordGitSourceFolder
    Debug.Print , "Default for aeWordGitType.SourceFolder = " & aeWordGitType.SourceFolder
    Debug.Print , "Default for aeWordGitType.UserSourceFolder = " & aeWordGitType.UserSourceFolder
PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure Class_Initialize of Class aeWordGitClass"
    Resume PROC_EXIT
End Sub

Private Sub Class_Terminate()
    On Error GoTo PROC_ERR
    Debug.Print
    Debug.Print "Class_Terminate"
    Debug.Print , "aeWordGit VERSION: " & aeWordGitVERSION
    Debug.Print , "aeWordGit VERSION_DATE: " & aeWordGitVERSION_DATE
PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure Class_Terminate of Class aeWordGitClass"
    Resume PROC_EXIT
End Sub

Public Property Get SourceFolder() As String
    On Error GoTo PROC_ERR
    SourceFolder = aeWordGitSourceFolder
PROC_EXIT:
    Exit Property
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure SourceFolder of Class aeWordGitClass"
    Resume PROC_EXIT
End Property

Public Property Let SourceFolder(ByVal strSourceFolder As String)
    On Error GoTo PROC_ERR
    ' Ref: http://www.techrepublic.com/article/build-your-skills-using-class-modules-in-an-access-database-solution/5031814
    ' Ref: http://www.utteraccess.com/wiki/index.php/Classes
    aeWordGitSourceFolder = strSourceFolder
PROC_EXIT:
    Exit Property
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure SourceFolder of Class aeWordGitClass"
    Resume PROC_EXIT
End Property

Public Property Get DocumentTheWordCode(Optional ByVal varDebug As Variant) As Boolean
    On Error GoTo PROC_ERR
    'MsgBox "DocumentTheWordCode"
    If IsMissing(varDebug) Then
        Debug.Print "Get DocumentTheWordCode"
        Debug.Print , "varDebug IS missing so no parameter is passed to aeDocumentTheWordCode"
        Debug.Print , "DEBUGGING IS OFF"
        DocumentTheWordCode = aeDocumentTheWordCode
    Else
        Debug.Print "Get DocumentTheWordCode"
        Debug.Print , "varDebug IS NOT missing so a variant parameter is passed to aeDocumentTheWordCode"
        Debug.Print , "DEBUGGING TURNED ON"
        DocumentTheWordCode = aeDocumentTheWordCode(varDebug)
    End If

PROC_EXIT:
    Exit Property
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure DocumentTheWordCode of Class aeWordGitClass"
    Resume PROC_EXIT
End Property

Private Function aeDocumentTheWordCode(Optional ByVal varDebug As Variant) As Boolean

    Dim strExportPath As String
    Dim strFileName As String

    'MsgBox "aeDocumentTheWordCode"
    On Error GoTo PROC_ERR

    Dim objComponent As Object
    Set objComponent = ThisDocument.VBProject.VBComponents

    Debug.Print "aeDocumentTheWordCode"
    If IsMissing(varDebug) Then
        Debug.Print , "varDebug IS missing so blnDebug of aeDocumentTheWordCode is set to False"
        Debug.Print , "DEBUGGING IS OFF"
    Else
        Debug.Print , "varDebug IS NOT missing so blnDebug of aeDocumentTheWordCode is set to True"
        Debug.Print , "NOW DEBUGGING..."
    End If
    
    Dim response As VbMsgBoxResult
    
    ' Display the message box with "Yes" and "No" buttons
    response = MsgBox("VBA files (.bas .cls .frm .frx) will be deleted from" & vbCrLf & _
        FolderWithVBAProjectFiles, vbYesNo + vbQuestion, "aeDocumentTheWordCode")
    ' Handle the user's response
    Select Case response
        Case vbYes
            'MsgBox "You chose Yes.", vbInformation, "Response"
            ' Add your code here for when the user selects Yes
            ' RT-146c (S-4): only the VBA export files, only in a safe folder, each deletion reported
            Dim strClearError As String
            strClearError = basSafeFolder.ClearVbaExportFiles(FolderWithVBAProjectFiles)
            Debug.Print "Deleted before the export:" & vbLf & basSafeFolder.ClearLog()
            If Len(strClearError) > 0 Then
                Debug.Print "Could not clear folder: " & strClearError & vbCrLf & _
                       FolderWithVBAProjectFiles; " ["; "aeDocumentTheWordCode"; "]"
                Exit Function
            End If
        Case vbNo
            'MsgBox "You chose No.", vbInformation, "Response"
            ' Add your code here for when the user selects No
            Exit Function
    End Select

    RunExportCode FolderWithVBAProjectFiles

    aeDocumentTheWordCode = True

PROC_EXIT:
    Exit Function
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                ") in procedure aeDocumentTheWordCode of Class aeWordGitClass"
    Resume PROC_EXIT
End Function

Private Sub RunExportCode(ByVal strExportPath As String)
    Const vbext_pp_locked = 1
    
    Dim strFileName As String
    Dim strDocName As String
    Dim docSource As Object
    Set docSource = ThisDocument

    On Error GoTo PROC_ERR

    ' Note: The document must be open in Word
    strDocName = ActiveDocument.Name
    Debug.Print , "strDocName = " & strDocName
    'Stop

    Dim objComponent As Object
    Set objComponent = ThisDocument.VBProject.VBComponents

    If docSource.VBProject.Protection = vbext_pp_locked Then
        Debug.Print "The VBA in this workbook is protected!" & vbCrLf & _
            "It is not possible to export the code."
        Exit Sub
    End If

    For Each objComponent In docSource.VBProject.VBComponents

        strFileName = objComponent.Name
        Debug.Print , "strFileName = " & strFileName

        ' Concatenate the correct filename for export.
        Select Case objComponent.Type
            Case vbext_ct_ClassModule
                strFileName = strFileName & ".cls"
            Case vbext_ct_MSForm
                strFileName = strFileName & ".frm"
            Case vbext_ct_StdModule
                strFileName = strFileName & ".bas"
            Case vbext_ct_Document
                strFileName = strFileName & ".cls"
            Case Else
                Debug.Print "Type not known: " & objComponent.Type
        End Select

        ' Export the component to a text file.
        If LCase$(Left$(strFileName, 3)) <> "zzz" Then
            objComponent.Export strExportPath & strFileName
        End If

        ' remove it from the project if you want
        'wkbSource.VBProject.VBComponents.Remove objComponent

    Next objComponent

PROC_EXIT:
    Exit Sub
PROC_ERR:
    Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & ") in procedure RunExportCode of Class aeWordGitClass"
    Resume PROC_EXIT
End Sub

Private Function FolderWithVBAProjectFiles() As String
    On Error GoTo PROC_ERR
    
    Dim fso As Object
    Dim fullPath As String
    Dim directoryName As String

    Set fso = CreateObject("Scripting.FileSystemObject")

    'Debug.Print "A. FolderWithVBAProjectFiles", "aeWordGitSourceFolder = " & aeWordGitSourceFolder

    ' Get the full path of the active document
    fullPath = ActiveDocument.Path
    ' Extract the directory name from the full path
    directoryName = Mid$(fullPath, InStrRev(fullPath, "\") + 1)

    If aeWordGitSourceFolder = "default" And directoryName = "aeWordGit" Then
        FolderWithVBAProjectFiles = aeWordGitType.SourceFolder
        'Debug.Print "B. FolderWithVBAProjectFiles", "FolderWithVBAProjectFiles = " & aeWordGitType.SourceFolder
    ElseIf aeWordGitSourceFolder = "default" And directoryName <> "aeWordGit" Then
        FolderWithVBAProjectFiles = aeWordGitType.UserSourceFolder
        'Debug.Print "C. FolderWithVBAProjectFiles", "FolderWithVBAProjectFiles = " & FolderWithVBAProjectFiles
    Else
        FolderWithVBAProjectFiles = aeWordGitSourceFolder
    End If
    
    'MsgBox "FolderWithVBAProjectFiles=" & FolderWithVBAProjectFiles
    If Not fso.FolderExists(FolderWithVBAProjectFiles) Then
        Debug.Print "FolderWithVBAProjectFiles Error" & vbCrLf & _
            "FolderWithVBAProjectFiles = " & FolderWithVBAProjectFiles & vbCrLf & _
            "Does NOT exist!"; " ["; "FolderWithVBAProjectFiles"; "]"
        FolderWithVBAProjectFiles = "Error"
    End If
    
    'Debug.Print "D. FolderWithVBAProjectFiles", "FolderWithVBAProjectFiles = " & FolderWithVBAProjectFiles
    'Stop

PROC_EXIT:
    Exit Function
PROC_ERR:
    If Err = E_FAIL Then     ' Method 'Value' of object ... failed
        Debug.Print "FolderWithVBAProjectFiles E_FAIL at Erl=" & Erl & " - " & Err.Description
        Resume Next
    Else
        Debug.Print "Erl=" & Erl & " Error " & Err.Number & " (" & Err.Description & _
                    ") in function FolderWithVBAProjectFiles of Class aeWordGitClass"
        Resume PROC_EXIT
    End If
End Function

