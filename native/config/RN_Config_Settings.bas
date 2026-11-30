Attribute VB_Name = "RN_Config_Settings"
Option Explicit

' Native invariants are code constants, never supplied by a package or JSON.
Public Const RN_MAX_MESSAGE_CHARS As Long = 1048576
Public Const RN_MAX_RANGE_CELLS As Long = 10000
Public Const RN_MAX_PENDING_MESSAGES As Long = 32
Public Const RN_MAX_QUEUED_CHARS As Long = 4194304
Public Const RN_MAX_REQUESTS_PER_PAGE As Long = 4096

Private mSettings As Object

Public Sub RN_SettingsLoad(ByVal baseDirectory As String, Optional ByRef validatedDocument As Variant)
    Dim root As Object, browser As Object, paths As Object, window As Object, policy As Object
    Dim candidate As Object, configBase As String, source As String, schema As Long
    Dim code As Long, description As String
    On Error GoTo Failed
    If HostIsRunning() Then ConfigFail "Close the native host before reloading host.json."
    If Len(baseDirectory) = 0 Then ConfigFail "An explicit configuration base directory is required."
    configBase = RN_ExpandPath(baseDirectory, vbNullString)
    source = RN_JoinPath(configBase, "host.json")
    Set root = JsonParseRequest(RN_ReadUtf8File(source, 65536))
    RequireKeys root, Array("schemaVersion", "webview2", "paths", "window", "permissions", "initializationTimeoutSeconds"), "root"
    schema = ConfigInteger(root, "schemaVersion", 1, 2, "schemaVersion")
    Set browser = ConfigObject(root, "webview2")
    Set paths = ConfigObject(root, "paths")
    Set window = ConfigObject(root, "window")
    Set policy = ConfigObject(root, "permissions")
    RequireKeys browser, Array("loaderX86", "loaderX64", "runtimeFolder"), "webview2"
    RequireKeys paths, Array("localApps", "defaultApp", "bundledApp", "documentApp", "profiles", "log"), "paths"
    RequireKeys window, Array("title", "width", "height", "devTools"), "window"
    If schema = 1 Then
        RequireKeys policy, Array("allowWrite", "allowProjectWrite"), "permissions"
    Else
        RequireKeys policy, Array("allowRead", "allowWrite", "allowProjectWrite"), "permissions"
    End If

    Set candidate = JsonObject()
    candidate.Add "source", source
    candidate.Add "base", configBase
    If schema = 1 Then
        candidate.Add "allowRead", True
    Else
        candidate.Add "allowRead", ConfigBoolean(policy, "allowRead", "permissions.allowRead")
    End If
    candidate.Add "loaderX86", ConfigPath(browser, "loaderX86", configBase, False)
    candidate.Add "loaderX64", ConfigPath(browser, "loaderX64", configBase, False)
    If LCase$(Right$(CStr(candidate.Item("loaderX86")), 4)) <> ".dll" Then ConfigFail "webview2.loaderX86 must name a DLL file."
    If LCase$(Right$(CStr(candidate.Item("loaderX64")), 4)) <> ".dll" Then ConfigFail "webview2.loaderX64 must name a DLL file."
    candidate.Add "runtimeFolder", ConfigPath(browser, "runtimeFolder", configBase, True)
    candidate.Add "localApps", ConfigPath(paths, "localApps", configBase, False)
    candidate.Add "defaultApp", ConfigRelativeDirectory(ConfigText(paths, "defaultApp", 64, False), "paths.defaultApp", True)
    candidate.Add "bundledApp", ConfigPath(paths, "bundledApp", configBase, False)
    candidate.Add "documentApp", ConfigRelativeDirectory(ConfigText(paths, "documentApp", 240, False), "paths.documentApp", False)
    candidate.Add "profiles", ConfigPath(paths, "profiles", configBase, False)
    If Left$(CStr(candidate.Item("profiles")), 2) = "\\" Then ConfigFail "paths.profiles must be a local directory."
    candidate.Add "log", ConfigPath(paths, "log", configBase, True)
    candidate.Add "title", ConfigText(window, "title", 120, False)
    candidate.Add "width", ConfigInteger(window, "width", 320, 8192, "window.width")
    candidate.Add "height", ConfigInteger(window, "height", 240, 8192, "window.height")
    candidate.Add "devTools", ConfigBoolean(window, "devTools", "window.devTools")
    candidate.Add "allowWrite", ConfigBoolean(policy, "allowWrite", "permissions.allowWrite")
    candidate.Add "allowProjectWrite", ConfigBoolean(policy, "allowProjectWrite", "permissions.allowProjectWrite")
    candidate.Add "initializationTimeoutSeconds", ConfigInteger(root, "initializationTimeoutSeconds", 1, 300, "initializationTimeoutSeconds")

    ' Only this final object assignment publishes the fully validated snapshot.
    ' Existing callers never receive the mutable Dictionary itself.
    If Not IsMissing(validatedDocument) Then Set validatedDocument = root
    Set mSettings = candidate
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    If Len(source) > 0 Then description = description & vbCrLf & "Config: " & source
    Err.Raise code, "RN_Config_Settings.RN_SettingsLoad", description
End Sub

Public Sub RN_SettingsReset()
    If HostIsRunning() Then ConfigFail "Close the native host before resetting its settings."
    Set mSettings = Nothing
End Sub

Public Function RN_SettingsSource() As String
    RN_SettingsSource = CStr(Setting("source"))
End Function

Public Function RN_SettingsBase() As String
    RN_SettingsBase = CStr(Setting("base"))
End Function

Public Function RN_ALLOW_READ() As Boolean
    RN_ALLOW_READ = CBool(Setting("allowRead"))
End Function

Public Function RN_LOADER_PATH_X86() As String
    RN_LOADER_PATH_X86 = CStr(Setting("loaderX86"))
End Function
Public Function RN_LOADER_PATH_X64() As String
    RN_LOADER_PATH_X64 = CStr(Setting("loaderX64"))
End Function
Public Function RN_BROWSER_EXECUTABLE_FOLDER() As String
    RN_BROWSER_EXECUTABLE_FOLDER = CStr(Setting("runtimeFolder"))
End Function
Public Function RN_LOCAL_APPS_DIRECTORY() As String
    RN_LOCAL_APPS_DIRECTORY = CStr(Setting("localApps"))
End Function
Public Function RN_DEFAULT_LOCAL_APP() As String
    RN_DEFAULT_LOCAL_APP = CStr(Setting("defaultApp"))
End Function
Public Function RN_CONTENT_DIRECTORY() As String
    RN_CONTENT_DIRECTORY = CStr(Setting("bundledApp"))
End Function
Public Function RN_WORKBOOK_APP_DIRECTORY() As String
    RN_WORKBOOK_APP_DIRECTORY = CStr(Setting("documentApp"))
End Function
Public Function RN_USER_DATA_DIRECTORY() As String
    RN_USER_DATA_DIRECTORY = CStr(Setting("profiles"))
End Function
Public Function RN_LOG_PATH() As String
    RN_LOG_PATH = CStr(Setting("log"))
End Function
Public Function RN_WINDOW_TITLE() As String
    RN_WINDOW_TITLE = CStr(Setting("title"))
End Function
Public Function RN_WINDOW_WIDTH() As Long
    RN_WINDOW_WIDTH = CLng(Setting("width"))
End Function
Public Function RN_WINDOW_HEIGHT() As Long
    RN_WINDOW_HEIGHT = CLng(Setting("height"))
End Function
Public Function RN_ENABLE_DEVTOOLS() As Boolean
    RN_ENABLE_DEVTOOLS = CBool(Setting("devTools"))
End Function
Public Function RN_ALLOW_WRITE() As Boolean
    RN_ALLOW_WRITE = CBool(Setting("allowWrite"))
End Function
Public Function RN_ALLOW_PROJECT_WRITE() As Boolean
    RN_ALLOW_PROJECT_WRITE = CBool(Setting("allowProjectWrite"))
End Function
Public Function RN_INITIALIZATION_TIMEOUT_SECONDS() As Long
    RN_INITIALIZATION_TIMEOUT_SECONDS = CLng(Setting("initializationTimeoutSeconds"))
End Function

Public Function RN_ConfiguredLoaderPath() As String
#If Win64 Then
    RN_ConfiguredLoaderPath = RN_LOADER_PATH_X64()
#Else
    RN_ConfiguredLoaderPath = RN_LOADER_PATH_X86()
#End If
End Function

Private Function Setting(ByVal key As String) As Variant
    If mSettings Is Nothing Then ConfigFail "Settings are not loaded. Run RN_SettingsLoad with the add-in directory before launching."
    Setting = mSettings.Item(key)
End Function

Private Sub RequireKeys(ByVal source As Object, ByVal allowed As Variant, ByVal section As String)
    Dim actual As Variant, expected As Variant, matched As Boolean
    For Each actual In source.Keys
        matched = False
        For Each expected In allowed
            If StrComp(CStr(actual), CStr(expected), vbBinaryCompare) = 0 Then matched = True: Exit For
        Next expected
        If Not matched Then ConfigFail "Unknown host.json key: " & section & "." & CStr(actual)
    Next actual
    For Each expected In allowed
        If Not source.Exists(CStr(expected)) Then ConfigFail "Missing host.json key: " & section & "." & CStr(expected)
    Next expected
End Sub

Private Function ConfigObject(ByVal source As Object, ByVal key As String) As Object
    Dim result As Object
    If Not IsObject(source.Item(key)) Then ConfigFail key & " must be a JSON object."
    Set result = source.Item(key)
    If result Is Nothing Then ConfigFail key & " cannot be null."
    If TypeName(result) <> "Dictionary" Then ConfigFail key & " must be a JSON object."
    Set ConfigObject = result
End Function

Private Function ConfigText(ByVal source As Object, ByVal key As String, ByVal maximum As Long, ByVal allowEmpty As Boolean) As String
    Dim value As String, i As Long, unit As Long
    If IsObject(source.Item(key)) Or IsArray(source.Item(key)) Then ConfigFail key & " must be a string."
    If VarType(source.Item(key)) <> vbString Then ConfigFail key & " must be a string."
    value = CStr(source.Item(key))
    If Len(value) > maximum Then ConfigFail key & " is too long."
    If Not allowEmpty And Len(Trim$(value)) = 0 Then ConfigFail key & " cannot be empty."
    If Len(value) > 0 And Len(Trim$(value)) = 0 Then ConfigFail key & " cannot contain only spaces."
    For i = 1 To Len(value)
        unit = AscW(Mid$(value, i, 1)) And &HFFFF&
        If unit < 32 Or unit = 127 Then ConfigFail key & " contains a control character."
    Next i
    ConfigText = value
End Function

Private Function ConfigBoolean(ByVal source As Object, ByVal key As String, ByVal label As String) As Boolean
    If IsObject(source.Item(key)) Or IsArray(source.Item(key)) Then ConfigFail label & " must be true or false."
    If VarType(source.Item(key)) <> vbBoolean Then ConfigFail label & " must be true or false, without quotes."
    ConfigBoolean = CBool(source.Item(key))
End Function

Private Function ConfigInteger(ByVal source As Object, ByVal key As String, ByVal minimum As Long, ByVal maximum As Long, ByVal label As String) As Long
    Dim value As Double
    If IsObject(source.Item(key)) Or IsArray(source.Item(key)) Then ConfigFail label & " must be an integer."
    Select Case VarType(source.Item(key))
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            value = CDbl(source.Item(key))
        Case Else
            ConfigFail label & " must be a JSON number."
    End Select
    If value <> value Then ConfigFail label & " must be finite."
    If value < minimum Or value > maximum Then ConfigFail label & " must be between " & CStr(minimum) & " and " & CStr(maximum) & "."
    If value <> Fix(value) Then ConfigFail label & " must be an integer."
    ConfigInteger = CLng(value)
End Function

Private Function ConfigPath(ByVal source As Object, ByVal key As String, ByVal configBase As String, ByVal allowEmpty As Boolean) As String
    Dim value As String, i As Long, ch As String
    value = ConfigText(source, key, 32760, allowEmpty)
    If Len(value) = 0 Then ConfigPath = vbNullString: Exit Function
    value = RN_ExpandPath(value, configBase)
    If Left$(value, 4) = "\\?\" Or Left$(value, 4) = "\\.\" Then ConfigFail key & " must use a normal Windows path."
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If InStr(1, "<>""|?*", ch, vbBinaryCompare) > 0 Then ConfigFail key & " contains an invalid path character."
        If ch = ":" And i <> 2 Then ConfigFail key & " contains an invalid colon."
    Next i
    ConfigPath = value
End Function

Private Function ConfigRelativeDirectory(ByVal value As String, ByVal label As String, ByVal singleSegment As Boolean) As String
    Dim part As Variant, parts As Variant, i As Long, ch As String
    value = Replace(value, "/", "\")
    If Left$(value, 1) = "\" Then ConfigFail label & " must be relative."
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If InStr(1, "<>:""|?*%", ch, vbBinaryCompare) > 0 Then ConfigFail label & " contains an invalid character."
    Next i
    parts = Split(value, "\")
    If singleSegment And UBound(parts) <> 0 Then ConfigFail label & " must be one folder name."
    For Each part In parts
        If Len(CStr(part)) = 0 Or part = "." Or part = ".." Then ConfigFail label & " contains an invalid path segment."
        If Right$(CStr(part), 1) = "." Or Right$(CStr(part), 1) = " " Then ConfigFail label & " has a trailing dot or space."
    Next part
    ConfigRelativeDirectory = value
End Function

Private Sub ConfigFail(ByVal description As String)
    Err.Raise vbObjectError + 2400, "RN_Config_Settings", description
End Sub
