Attribute VB_Name = "RN_Test_Config"
Option Explicit

Private mPhase As String
Private mFailure As String

' Real VBA/JSON integration checks. No WebView2 DLL is loaded by this macro.
' Test settings are always reset; the next launcher must reload its real host.json.
Public Sub RN_ConfigSelfCheck()
    MsgBox RN_CheckConfig(), vbInformation, "RNow " & RN_VERSION & " / " & NV_Architecture()
End Sub

Public Function RN_CheckConfig() As String
    Dim passed As Long, failed As Long, temporaryDirectory As String, configurationFile As String
    Dim userDir As String, activeFile As String, resolved As String
    Dim baseline As String, root As Object, section As Object, cleanupAllowed As Boolean
    On Error GoTo Failed
    mPhase = "host closed": mFailure = vbNullString
    If HostIsRunning() Then failed = 1: mFailure = "Close the native app before running this check.": GoTo Report
    cleanupAllowed = True
    mPhase = "temporary directory"
    temporaryDirectory = RN_ExpandPath("%TEMP%\RNowConfig-" & RN_NewIdentity(), vbNullString)
    RN_EnsureFolder temporaryDirectory
    configurationFile = RN_JoinPath(temporaryDirectory, "host.json")
    mPhase = "valid configuration"
    baseline = TestConfiguration()
    WriteTestConfiguration configurationFile, baseline
    RN_SettingsLoad temporaryDirectory
    CheckResult RN_WINDOW_TITLE() = "Config snapshot A" And RN_WINDOW_WIDTH() = 1240 And _
        RN_WINDOW_HEIGHT() = 820 And RN_ALLOW_WRITE() And Not RN_ALLOW_PROJECT_WRITE() And _
        Not RN_ENABLE_DEVTOOLS() And RN_INITIALIZATION_TIMEOUT_SECONDS() = 45, passed, failed

    mPhase = "first-run migration"
    userDir = RN_JoinPath(temporaryDirectory, "user")
    activeFile = RN_JoinPath(userDir, "host.json")
    resolved = RN_CONTENT_DIRECTORY()
    RN_BootstrapSettings temporaryDirectory, userDir
    CheckResult RN_SettingsSource() = activeFile And RN_CONTENT_DIRECTORY() = resolved, passed, failed
    WriteTestConfiguration configurationFile, "{}"
    RN_BootstrapSettings temporaryDirectory, userDir
    CheckResult RN_WINDOW_TITLE() = "Config snapshot A", passed, failed
    WriteTestConfiguration activeFile, "{}"
    On Error Resume Next
    RN_BootstrapSettings temporaryDirectory, userDir
    Dim rejected As Boolean
    rejected = (Err.Number <> 0): Err.Clear
    On Error GoTo Failed
    CheckResult rejected And RN_ReadUtf8File(activeFile, 65536) = ("{}" & vbCrLf), passed, failed
    Kill activeFile: RmDir userDir
    WriteTestConfiguration configurationFile, baseline: RN_SettingsLoad temporaryDirectory

    mPhase = "reject unsupported schema"
    Set root = JsonParseRequest(baseline)
    root.Item("schemaVersion") = 99
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, JsonEncode(root)), passed, failed

    mPhase = "reject missing profiles key"
    Set root = JsonParseRequest(baseline)
    Set section = root.Item("paths")
    section.Remove "profiles"
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, JsonEncode(root)), passed, failed

    mPhase = "reject string instead of Boolean"
    Set root = JsonParseRequest(baseline)
    Set section = root.Item("permissions")
    section.Item("allowWrite") = "false"
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, JsonEncode(root)), passed, failed

    mPhase = "reject window width outside range"
    Set root = JsonParseRequest(baseline)
    Set section = root.Item("window")
    section.Item("width") = 319
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, JsonEncode(root)), passed, failed

    mPhase = "reject unknown key"
    Set root = JsonParseRequest(baseline)
    root.Add "unexpected", True
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, JsonEncode(root)), passed, failed

    mPhase = "reject fractional timeout"
    Set root = JsonParseRequest(baseline)
    root.Item("initializationTimeoutSeconds") = 1.5
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, JsonEncode(root)), passed, failed

    mPhase = "reject malformed JSON"
    CheckResult RejectsCandidate(temporaryDirectory, configurationFile, "{""schemaVersion"":1,"), passed, failed

    ' Editing the disk file alone does not mutate the in-memory snapshot.
    mPhase = "snapshot survives disk edit"
    Set root = JsonParseRequest(baseline)
    Set section = root.Item("window")
    section.Item("title") = "Config snapshot B"
    WriteTestConfiguration configurationFile, JsonEncode(root)
    CheckResult RN_WINDOW_TITLE() = "Config snapshot A", passed, failed
    mPhase = "explicit valid reload"
    RN_SettingsLoad temporaryDirectory
    CheckResult RN_WINDOW_TITLE() = "Config snapshot B", passed, failed
    mPhase = "schema 1 migration"
    Set root = JsonParseRequest(baseline)
    root.Item("schemaVersion") = 1
    root.Item("permissions").Remove "allowRead"
    WriteTestConfiguration configurationFile, JsonEncode(root)
    RN_SettingsLoad temporaryDirectory
    CheckResult RN_ALLOW_READ() And RN_ALLOW_WRITE(), passed, failed

    GoTo Cleanup

Failed:
    failed = failed + 1
    RememberFailure mPhase & ": " & CStr(Err.Number) & " - " & Err.Description
    Resume Cleanup

Cleanup:
    On Error Resume Next
    If cleanupAllowed Then
        Err.Clear
        RN_SettingsReset
        If Err.Number <> 0 Then
            failed = failed + 1
            RememberFailure "settings reset: " & Err.Description
        End If
    End If
    Err.Clear
    If Len(configurationFile) > 0 Then
        If RN_FileExists(configurationFile) Then Kill configurationFile
        If Err.Number <> 0 Then
            failed = failed + 1
            RememberFailure "temporary file cleanup: " & Err.Description
        End If
    End If
    Err.Clear
    If Len(activeFile) > 0 Then
        If RN_FileExists(activeFile) Then Kill activeFile
    End If
    If Len(userDir) > 0 Then
        If RN_FolderExists(userDir) Then RmDir userDir
    End If
    If Len(temporaryDirectory) > 0 Then
        If RN_FolderExists(temporaryDirectory) Then RmDir temporaryDirectory
        If Err.Number <> 0 Then
            failed = failed + 1
            RememberFailure "temporary folder cleanup: " & Err.Description
        End If
    End If
    On Error GoTo 0
Report:
    If failed = 0 Then
        RN_CheckConfig = "PASS config (" & CStr(passed) & ")"
    Else
        RN_CheckConfig = "FAIL config (" & CStr(failed) & "): " & Left$(mFailure, 180)
    End If
End Function

Private Sub CheckResult(ByVal success As Boolean, ByRef passed As Long, ByRef failed As Long)
    If success Then
        passed = passed + 1
    Else
        failed = failed + 1
        RememberFailure mPhase & ": the expected condition was not satisfied."
    End If
End Sub

Private Sub RememberFailure(ByVal detail As String)
    If Len(mFailure) = 0 Then mFailure = detail
End Sub

Private Function RejectsCandidate(ByVal temporaryDirectory As String, ByVal configurationFile As String, ByVal content As String) As Boolean
    Dim rejected As Boolean
    WriteTestConfiguration configurationFile, content
    On Error Resume Next
    RN_SettingsLoad temporaryDirectory
    rejected = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
    If Not rejected Then Exit Function
    RejectsCandidate = (RN_WINDOW_TITLE() = "Config snapshot A" And RN_WINDOW_WIDTH() = 1240 And RN_ALLOW_WRITE())
End Function

Private Sub WriteTestConfiguration(ByVal path As String, ByVal content As String)
    Dim handle As Integer, opened As Boolean, code As Long, description As String
    On Error GoTo Failed
    handle = FreeFile
    Open path For Output As #handle
    opened = True
    ' Fixtures contain ASCII only, which is also valid UTF-8.
    Print #handle, content
    Close #handle
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    If opened Then Close #handle
    On Error GoTo 0
    Err.Raise code, "WriteTestConfiguration", description
End Sub

Private Function TestConfiguration() As String
    Dim root As Object, browser As Object, paths As Object, window As Object, policy As Object
    Set root = JsonObject(): Set browser = JsonObject(): Set paths = JsonObject()
    Set window = JsonObject(): Set policy = JsonObject()
    root.Add "schemaVersion", 2
    browser.Add "loaderX86", "C:\RNConfigTest\x86\WebView2Loader.dll"
    browser.Add "loaderX64", "C:\RNConfigTest\x64\WebView2Loader.dll"
    browser.Add "runtimeFolder", ""
    paths.Add "localApps", "C:\RNConfigTest\apps"
    paths.Add "defaultApp", "workbench"
    paths.Add "bundledApp", "app"
    paths.Add "documentApp", "webapp"
    paths.Add "profiles", "C:\RNConfigTest\profiles"
    paths.Add "log", ""
    window.Add "title", "Config snapshot A"
    window.Add "width", 1240
    window.Add "height", 820
    window.Add "devTools", False
    policy.Add "allowRead", True
    policy.Add "allowWrite", True
    policy.Add "allowProjectWrite", False
    root.Add "webview2", browser
    root.Add "paths", paths
    root.Add "window", window
    root.Add "permissions", policy
    root.Add "initializationTimeoutSeconds", 45
    TestConfiguration = JsonEncode(root)
End Function
