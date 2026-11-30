Attribute VB_Name = "RN_App_Launch"
Option Explicit

Private Declare PtrSafe Function RN_ProcessId Lib "kernel32" Alias "GetCurrentProcessId" () As Long

Public Sub RN_LoadConfig(ByRef config As RN_HostConfig, ByVal adapterId As String, _
                         Optional ByVal appFolder As String = "", _
                         Optional ByVal sourceKind As String = "default", _
                         Optional ByVal grantWrite As Boolean = True)
    Dim localApp As String, profileRoot As String
    NV_RequireVba7
    config.LoaderPath = RN_ExpandPath(RN_ConfiguredLoaderPath(), RN_SettingsBase())
    If Len(appFolder) = 0 Then
        localApp = RN_JoinPath(RN_ExpandPath(RN_LOCAL_APPS_DIRECTORY, RN_SettingsBase()), RN_DEFAULT_LOCAL_APP)
        If RN_FolderExists(localApp) Then
            config.ContentFolder = localApp
            sourceKind = "local"
        Else
            config.ContentFolder = RN_ExpandPath(RN_CONTENT_DIRECTORY, RN_SettingsBase())
            sourceKind = "bundled"
        End If
    Else
        config.ContentFolder = RN_ExpandPath(appFolder, RN_SettingsBase())
    End If
    config.SettingsFile = RN_SettingsSource()
    config.SourceKind = sourceKind
    RN_DescribeApp config, adapterId, grantWrite
    profileRoot = RN_ExpandPath(RN_USER_DATA_DIRECTORY, RN_SettingsBase())
    If Left$(profileRoot, 2) = "\\" Then Err.Raise 5, "RN_LoadConfig", "Use a local, writable WebView2 profile directory."
    config.UserDataFolder = RN_JoinPath(profileRoot, RN_RootKey(config.ContentFolder))
    If Len(RN_BROWSER_EXECUTABLE_FOLDER) > 0 Then
        config.BrowserFolder = RN_ExpandPath(RN_BROWSER_EXECUTABLE_FOLDER, RN_SettingsBase())
        If Not RN_FolderExists(config.BrowserFolder) Then Err.Raise 76, "RN_LoadConfig", "Runtime directory not found: " & config.BrowserFolder
    Else
        config.BrowserFolder = vbNullString
    End If
    config.LogPath = vbNullString
    If Len(RN_LOG_PATH) > 0 Then
        config.LogPath = RN_ExpandPath(RN_LOG_PATH, RN_SettingsBase()) & "." & CStr(RN_ProcessId())
        RN_EnsureFolder RN_ParentPath(config.LogPath)
    End If
    RN_SetLogPath config.LogPath
    If Not RN_FileExists(config.LoaderPath) Then Err.Raise 53, "RN_LoadConfig", "Set webview2.loaderX86/loaderX64 in host.json. File not found: " & config.LoaderPath
    If RN_WINDOW_WIDTH < 320 Or RN_WINDOW_HEIGHT < 240 Then Err.Raise 5, "RN_LoadConfig", "Invalid window size."
    If RN_MAX_MESSAGE_CHARS < 1024 Or RN_MAX_MESSAGE_CHARS > 16777216 Then Err.Raise 5, "RN_LoadConfig", "Invalid message size limit."
    If RN_MAX_RANGE_CELLS < 1 Then Err.Raise 5, "RN_LoadConfig", "Invalid cell limit."
    If RN_MAX_PENDING_MESSAGES < 1 Or RN_MAX_QUEUED_CHARS < RN_MAX_MESSAGE_CHARS Then Err.Raise 5, "RN_LoadConfig", "Invalid queue limits."
    If RN_MAX_REQUESTS_PER_PAGE < RN_MAX_PENDING_MESSAGES Then Err.Raise 5, "RN_LoadConfig", "Invalid per-page request limit."
    If RN_INITIALIZATION_TIMEOUT_SECONDS < 1 Then Err.Raise 5, "RN_LoadConfig", "Invalid initialization timeout."
    RN_EnsureFolder config.UserDataFolder
End Sub
