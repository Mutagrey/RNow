Attribute VB_Name = "RN_Config_User"
Option Explicit

' A fully validated, rebased seed is published once. Concurrent processes load the winner.
Public Sub RN_LoadUserSettings(ByVal installDir As String)
    RN_BootstrapSettings installDir, RN_ExpandPath("%LOCALAPPDATA%\RNow", "")
End Sub

Public Sub RN_BootstrapSettings(ByVal installDir As String, ByVal userDir As String)
    Dim target As String, seed As String, stage As String
    Dim sourceDocument As Variant, root As Object, paths As Object, browser As Object, key As Variant, published As Long
    Dim code As Long, message As String
    On Error GoTo Failed
    target = RN_JoinPath(userDir, "host.json")
    If Not RN_FileExists(target) Then
        seed = installDir
        If Not RN_FileExists(RN_JoinPath(seed, "host.json")) Then seed = RN_JoinPath(seed, "config")
        RN_SettingsLoad seed, sourceDocument
        Set root = sourceDocument
        Set paths = root.Item("paths"): Set browser = root.Item("webview2")
        For Each key In Array("loaderX86", "loaderX64", "runtimeFolder")
            Rebase browser, CStr(key), seed
        Next key
        For Each key In Array("localApps", "bundledApp", "profiles", "log")
            Rebase paths, CStr(key), seed
        Next key
        RN_EnsureFolder userDir
        stage = RN_JoinPath(userDir, ".rnow-" & RN_NewIdentity())
        RN_WriteUtf8New stage, JsonEncode(root)
        published = RN_MoveFile(StrPtr(stage), StrPtr(target), 8)
        If published = 0 And Not RN_FileExists(target) Then Err.Raise 75, , "Cannot install " & target
        If published = 0 Then Kill stage
        stage = ""
    End If
    RN_SettingsLoad userDir
    Exit Sub
Failed:
    code = Err.Number: message = Err.Description
    On Error Resume Next
    If Len(stage) > 0 Then Kill stage
    RN_SettingsReset
    On Error GoTo 0
    Err.Raise code, "RN_Config_User", message
End Sub

Private Sub Rebase(ByVal fields As Object, ByVal key As String, ByVal base As String)
    Dim value As String
    value = fields.Item(key)
    If Len(value) > 0 Then fields.Item(key) = RN_ExpandPath(value, base)
End Sub
