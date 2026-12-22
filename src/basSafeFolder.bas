Attribute VB_Name = "basSafeFolder"
Option Explicit

' RT-146c, security finding S-4 of rvw/RWB Security and DRY Review RT-50 RT-51 2026-11-16.md:
' aeWordGitClass used `Kill <folder>*.*` under `On Error Resume Next`, so a mis-set export folder deleted every file in it.
' This module decides whether a folder may be cleared and deletes only the files the VBA export itself writes
' (.bas .cls .frm .frx), one by one, and says what it deleted.

Private Const MIN_PATH_DEPTH As Long = 3          ' C:\adaept\src has 3 parts; C:\ and C:\adaept are refused
Private Const VBA_EXTENSIONS As String = "|bas|cls|frm|frx|"
Private m_log As String

' True only for an existing, deep enough folder that is not a system or profile root and holds no wildcard.
Public Function IsSafeClearFolder(ByVal folderPath As String) As Boolean
    Dim parts() As String
    Dim clean As String
    Dim depth As Long
    Dim leaf As String
    Dim fso As Object

    clean = Trim$(folderPath)
    Do While Right$(clean, 1) = "\"
        clean = Left$(clean, Len(clean) - 1)
    Loop
    If Len(clean) = 0 Then Exit Function
    If InStr(clean, "*") > 0 Or InStr(clean, "?") > 0 Then Exit Function
    If Left$(clean, 2) = "\\" Then Exit Function                  ' network shares are never cleared
    If Mid$(clean, 2, 1) <> ":" Then Exit Function                ' a full drive path is required

    parts = Split(clean, "\")
    depth = UBound(parts) + 1
    If depth < MIN_PATH_DEPTH Then Exit Function

    leaf = LCase$(parts(UBound(parts)))
    Select Case leaf
        Case "windows", "system32", "program files", "program files (x86)", "users", "documents", "desktop", "downloads"
            Exit Function
    End Select
    If LCase$(clean) = LCase$(Environ$("USERPROFILE")) Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    IsSafeClearFolder = fso.FolderExists(clean)
End Function

' Deletes the VBA export files of the folder, one file at a time. Returns "" when all went well, else the reason.
' ClearLog() returns the names that were deleted.
Public Function ClearVbaExportFiles(ByVal folderPath As String) As String
    Dim fso As Object
    Dim fileItem As Object
    Dim ext As String
    Dim names As Collection
    Dim nameItem As Variant

    m_log = ""
    If Not IsSafeClearFolder(folderPath) Then
        ClearVbaExportFiles = "refused: not a safe folder to clear: " & folderPath
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set names = New Collection
    For Each fileItem In fso.GetFolder(folderPath).Files
        ext = LCase$(fso.GetExtensionName(fileItem.Name))
        If InStr(VBA_EXTENSIONS, "|" & ext & "|") > 0 Then names.Add fileItem.Path
    Next fileItem

    On Error GoTo FILE_ERR
    For Each nameItem In names
        Kill CStr(nameItem)
        m_log = m_log & fso.GetFileName(CStr(nameItem)) & vbLf
    Next nameItem
    Exit Function

FILE_ERR:
    ClearVbaExportFiles = "could not delete " & CStr(nameItem) & ": " & Err.Description
End Function

Public Function ClearLog() As String
    ClearLog = m_log
End Function

' R1217-13 (D-5, S-2 of rvw/Code_review 2026-12-17.md): the repository folder and the folders beside it, so no procedure
' hard-codes a drive path. The docm sits in the repository root (ImportAllVBAFiles reads the same ThisDocument.Path),
' so today this is C:\adaept\aeBibleClass.
Public Function RepoFolder() As String
    RepoFolder = ThisDocument.Path
End Function

' A folder beside the repository: SiblingFolder("aeRWB") is C:\adaept\aeRWB today.
Public Function SiblingFolder(ByVal siblingName As String) As String
    Dim repo As String
    repo = RepoFolder()
    SiblingFolder = Left$(repo, InStrRev(repo, "\")) & siblingName
End Function
