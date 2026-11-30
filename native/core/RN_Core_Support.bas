Attribute VB_Name = "RN_Core_Support"
Option Explicit

Public Type RN_HostConfig
    LoaderPath As String
    ContentFolder As String
    UserDataFolder As String
    BrowserFolder As String
    LogPath As String
    AppId As String
    AppName As String
    EntryFile As String
    HostName As String
    Origin As String
    SourceKind As String
    SettingsFile As String
    AllowRead As Boolean
    AllowWrite As Boolean
    FilesRead As Boolean
    FilesWrite As Boolean
    VbaRead As Boolean
    VbaWrite As Boolean
    ChatAccess As Boolean
End Type

Private Declare PtrSafe Function HS_GetFullPathNameW Lib "kernel32" Alias "GetFullPathNameW" (ByVal source As LongPtr, ByVal capacity As Long, ByVal target As LongPtr, ByVal filePart As LongPtr) As Long
Private Declare PtrSafe Function HS_ExpandEnvironmentStringsW Lib "kernel32" Alias "ExpandEnvironmentStringsW" (ByVal source As LongPtr, ByVal target As LongPtr, ByVal capacity As Long) As Long
Private Declare PtrSafe Function HS_GetFileAttributesW Lib "kernel32" Alias "GetFileAttributesW" (ByVal path As LongPtr) As Long
Private Declare PtrSafe Function HS_CreateDirectoryW Lib "kernel32" Alias "CreateDirectoryW" (ByVal path As LongPtr, ByVal security As LongPtr) As Long
Private Declare PtrSafe Function HS_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

Private Declare PtrSafe Function HS_CoCreateGuid Lib "ole32.dll" Alias "CoCreateGuid" (ByRef guid As NV_GUID) As Long
Private Declare PtrSafe Function HS_StringFromGUID2 Lib "ole32.dll" Alias "StringFromGUID2" (ByRef guid As NV_GUID, ByVal output As LongPtr, ByVal capacity As Long) As Long
Private Declare PtrSafe Function HS_MultiByteToWideChar Lib "kernel32.dll" Alias "MultiByteToWideChar" (ByVal page As Long, ByVal flags As Long, ByRef bytes As Byte, ByVal byteCount As Long, ByVal output As LongPtr, ByVal capacity As Long) As Long

Private mLogPath As String

Public Sub RN_SetLogPath(ByVal path As String)
    mLogPath = path
End Sub

Public Function RN_ExpandPath(ByVal value As String, ByVal baseDirectory As String) As String
    Dim buffer As String, n As Long, expanded As String
    If Len(value) = 0 Or InStr(value, vbNullChar) > 0 Then Err.Raise 5, "RN_ExpandPath", "Empty path or embedded NUL."
    buffer = String$(32768, vbNullChar)
    n = HS_ExpandEnvironmentStringsW(StrPtr(value), StrPtr(buffer), Len(buffer))
    If n = 0 Or n > Len(buffer) Then Err.Raise 5, "RN_ExpandPath", "Cannot expand path: " & value
    expanded = Left$(buffer, n - 1)
    If InStr(expanded, "://") > 0 Then Err.Raise 5, "RN_ExpandPath", "Choose a local/synced folder, not an Office cloud URL."
    If InStr(expanded, "%") > 0 Then Err.Raise 5, "RN_ExpandPath", "Unresolved environment variable in path: " & expanded
    If Len(expanded) >= 2 Then
        If Mid$(expanded, 2, 1) = ":" And Mid$(expanded, 3, 1) <> "\" Then Err.Raise 5, "RN_ExpandPath", "Drive-relative paths are not supported."
    End If
    If Not (Left$(expanded, 2) = "\\" Or (Len(expanded) >= 3 And Mid$(expanded, 2, 2) = ":\")) Then
        If Len(baseDirectory) = 0 Then Err.Raise 5, "RN_ExpandPath", "Save the xlsm/xlam first or use an absolute content path."
        expanded = RN_JoinPath(baseDirectory, expanded)
    End If
    buffer = String$(32768, vbNullChar)
    n = HS_GetFullPathNameW(StrPtr(expanded), Len(buffer), StrPtr(buffer), 0)
    If n = 0 Or n >= Len(buffer) Then Err.Raise 5, "RN_ExpandPath", "Cannot normalize path: " & expanded
    RN_ExpandPath = Left$(buffer, n)
    If Len(RN_ExpandPath) > 3 And Right$(RN_ExpandPath, 1) = "\" Then RN_ExpandPath = Left$(RN_ExpandPath, Len(RN_ExpandPath) - 1)
End Function

Public Function RN_JoinPath(ByVal directory As String, ByVal leaf As String) As String
    If Right$(directory, 1) = "\" Then RN_JoinPath = directory & leaf Else RN_JoinPath = directory & "\" & leaf
End Function

Public Function RN_ParentPath(ByVal path As String) As String
    Dim n As Long
    n = InStrRev(path, "\")
    If n > 0 Then RN_ParentPath = Left$(path, n - 1)
    If Len(RN_ParentPath) = 2 And Right$(RN_ParentPath, 1) = ":" Then RN_ParentPath = RN_ParentPath & "\"
End Function

Public Function RN_FileExists(ByVal path As String) As Boolean
    Dim attributes As Long
    attributes = HS_GetFileAttributesW(StrPtr(path))
    If attributes <> -1 Then RN_FileExists = ((attributes And 16) = 0)
End Function

Public Function RN_FolderExists(ByVal path As String) As Boolean
    Dim attributes As Long
    attributes = HS_GetFileAttributesW(StrPtr(path))
    If attributes <> -1 Then RN_FolderExists = ((attributes And 16) <> 0)
End Function

Public Sub RN_EnsureFolder(ByVal path As String)
    Dim parent As String
    If RN_FolderExists(path) Then Exit Sub
    parent = RN_ParentPath(path)
    If Len(parent) = 0 Or parent = path Then Err.Raise 76, "RN_EnsureFolder", "Cannot create folder: " & path
    RN_EnsureFolder parent
    If HS_CreateDirectoryW(StrPtr(path), 0) = 0 Then
        If Not RN_FolderExists(path) Then Err.Raise 75, "RN_EnsureFolder", "Cannot create folder: " & path
    End If
End Sub

Public Function RN_Ticks() As Double
    Dim tick As Long
    tick = HS_GetTickCount()
    If tick < 0 Then RN_Ticks = CDbl(tick) + 4294967296# Else RN_Ticks = CDbl(tick)
End Function

Public Function RN_ElapsedMs(ByVal started As Double) As Double
    RN_ElapsedMs = RN_Ticks() - started
    If RN_ElapsedMs < 0 Then RN_ElapsedMs = RN_ElapsedMs + 4294967296#
End Function

Public Sub RN_Log(ByVal message As String)
    Dim f As Integer, line As String
    On Error Resume Next
    line = Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & message
    Debug.Print line
    If Len(mLogPath) = 0 Then Exit Sub
    f = FreeFile
    If RN_FileExists(mLogPath) Then
        If FileLen(mLogPath) > 1048576 Then
            Open mLogPath For Output As #f
            Print #f, "Previous log exceeded 1 MiB; starting a new log."
            Close #f
        End If
    End If
    Open mLogPath For Append As #f
    Print #f, line
    Close #f
End Sub

Public Function RN_NewIdentity() As String
    Dim guid As NV_GUID, text As String, count As Long
    NV_CheckHR HS_CoCreateGuid(guid), "CoCreateGuid"
    text = String$(39, vbNullChar)
    count = HS_StringFromGUID2(guid, StrPtr(text), Len(text))
    If count <> 39 Then Err.Raise 5, "RN_NewIdentity", "Cannot format session identity."
    RN_NewIdentity = LCase$(Mid$(text, 2, 36))
End Function

Public Function RN_ReadUtf8File(ByVal path As String, ByVal maxBytes As Long) As String
    Dim f As Integer, opened As Boolean, size As Long, bytes() As Byte
    Dim count As Long, result As String, code As Long, description As String
    On Error GoTo Failed
    f = FreeFile
    Open path For Binary Access Read As #f
    opened = True
    size = LOF(f)
    If size < 1 Or size > maxBytes Then Err.Raise 5, , "Invalid file size: " & path
    ReDim bytes(0 To size - 1)
    Get #f, , bytes
    Close #f: opened = False
    count = HS_MultiByteToWideChar(65001, 8, bytes(0), size, 0, 0)
    If count = 0 Then Err.Raise 5, , "The file must contain valid UTF-8: " & path
    result = String$(count, vbNullChar)
    If HS_MultiByteToWideChar(65001, 8, bytes(0), size, StrPtr(result), count) <> count Then Err.Raise 5, , "Cannot decode UTF-8."
    If Left$(result, 1) = ChrW$(&HFEFF) Then result = Mid$(result, 2)
    RN_ReadUtf8File = result
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    If opened Then Close #f
    Err.Raise code, "RN_ReadUtf8File", description
End Function
