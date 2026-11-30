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
    AllowRead As Boolean
    AllowWrite As Boolean
End Type

Private Declare PtrSafe Function HS_GetFullPathNameW Lib "kernel32" Alias "GetFullPathNameW" (ByVal source As LongPtr, ByVal capacity As Long, ByVal target As LongPtr, ByVal filePart As LongPtr) As Long
Private Declare PtrSafe Function HS_ExpandEnvironmentStringsW Lib "kernel32" Alias "ExpandEnvironmentStringsW" (ByVal source As LongPtr, ByVal target As LongPtr, ByVal capacity As Long) As Long
Private Declare PtrSafe Function HS_GetFileAttributesW Lib "kernel32" Alias "GetFileAttributesW" (ByVal path As LongPtr) As Long
Private Declare PtrSafe Function HS_CreateDirectoryW Lib "kernel32" Alias "CreateDirectoryW" (ByVal path As LongPtr, ByVal security As LongPtr) As Long
Private Declare PtrSafe Function HS_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long

Private mLogPath As String

Public Sub RN_LoadConfig(ByRef config As RN_HostConfig, _
                         Optional ByVal appFolder As String = "", _
                         Optional ByVal sourceKind As String = "default", _
                         Optional ByVal grantWrite As Boolean = True)
    Dim localApp As String, profileRoot As String
    NV_RequireVba7
    config.LoaderPath = RN_ExpandPath(RN_ConfiguredLoaderPath(), ThisWorkbook.Path)
    If Len(appFolder) = 0 Then
        localApp = RN_JoinPath(RN_ExpandPath(RN_LOCAL_APPS_DIRECTORY, ThisWorkbook.Path), RN_DEFAULT_LOCAL_APP)
        If RN_FolderExists(localApp) Then
            config.ContentFolder = localApp
            sourceKind = "local"
        Else
            config.ContentFolder = RN_ExpandPath(RN_CONTENT_DIRECTORY, ThisWorkbook.Path)
            sourceKind = "bundled"
        End If
    Else
        config.ContentFolder = RN_ExpandPath(appFolder, ThisWorkbook.Path)
    End If
    config.SourceKind = sourceKind
    RN_DescribeApp config, grantWrite
    profileRoot = RN_ExpandPath(RN_USER_DATA_DIRECTORY, ThisWorkbook.Path)
    If Left$(profileRoot, 2) = "\\" Then Err.Raise 5, "RN_LoadConfig", "Use a local, writable WebView2 profile directory."
    config.UserDataFolder = RN_JoinPath(profileRoot, RN_RootKey(config.ContentFolder))
    If Len(RN_BROWSER_EXECUTABLE_FOLDER) > 0 Then
        config.BrowserFolder = RN_ExpandPath(RN_BROWSER_EXECUTABLE_FOLDER, ThisWorkbook.Path)
        If Not RN_FolderExists(config.BrowserFolder) Then Err.Raise 76, "RN_LoadConfig", "Runtime directory not found: " & config.BrowserFolder
    Else
        config.BrowserFolder = vbNullString
    End If
    config.LogPath = vbNullString
    If Len(RN_LOG_PATH) > 0 Then
        config.LogPath = RN_ExpandPath(RN_LOG_PATH, ThisWorkbook.Path)
        RN_EnsureFolder RN_ParentPath(config.LogPath)
    End If
    mLogPath = config.LogPath
    If Not RN_FileExists(config.LoaderPath) Then Err.Raise 53, "RN_LoadConfig", "Set webview2.loaderX86/loaderX64 in host.json. File not found: " & config.LoaderPath
    If RN_WINDOW_WIDTH < 320 Or RN_WINDOW_HEIGHT < 240 Then Err.Raise 5, "RN_LoadConfig", "Invalid window size."
    If RN_MAX_MESSAGE_CHARS < 1024 Or RN_MAX_MESSAGE_CHARS > 16777216 Then Err.Raise 5, "RN_LoadConfig", "Invalid message size limit."
    If RN_MAX_RANGE_CELLS < 1 Then Err.Raise 5, "RN_LoadConfig", "Invalid cell limit."
    If RN_MAX_PENDING_MESSAGES < 1 Or RN_MAX_QUEUED_CHARS < RN_MAX_MESSAGE_CHARS Then Err.Raise 5, "RN_LoadConfig", "Invalid queue limits."
    If RN_MAX_REQUESTS_PER_PAGE < RN_MAX_PENDING_MESSAGES Then Err.Raise 5, "RN_LoadConfig", "Invalid per-page request limit."
    If RN_INITIALIZATION_TIMEOUT_SECONDS < 1 Then Err.Raise 5, "RN_LoadConfig", "Invalid initialization timeout."
    RN_EnsureFolder config.UserDataFolder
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
