Attribute VB_Name = "RN_App_Registry"
Option Explicit

' Local app descriptions are data, not authority. The launcher grants access.
' Each normalized root receives its own origin AND profile. The root hash is
' an identity key, not a signature or authenticity check of editable source.

Public Function RN_RootKey(ByVal root As String) As String
    RN_RootKey = Left$(RN_TextHash(UCase$(RN_ExpandPath(root, vbNullString))), 40)
End Function


Public Sub RN_DescribeApp(ByRef config As RN_HostConfig, ByVal adapterId As String, ByVal grantWrite As Boolean)
    Dim manifest As Object, permissions As Object, permission As Variant, seen As Object
    Dim manifestFile As String, candidate As String, wantsWrite As Boolean
    If Not RN_FolderExists(config.ContentFolder) Then Err.Raise 76, "RN_DescribeApp", "App directory not found: " & config.ContentFolder
    config.AppId = "local-app"
    config.AppName = "Local application"
    config.EntryFile = "index.html"
    config.AllowRead = False
    config.AllowWrite = False
    config.VbaRead = False: config.VbaWrite = False
    config.FilesRead = False: config.FilesWrite = False: config.ChatAccess = False
    manifestFile = RN_JoinPath(config.ContentFolder, "app.json")
    If RN_FileExists(manifestFile) Then
        Set manifest = JsonParseRequest(RN_ReadUtf8File(manifestFile, 65536))
        If manifest.Exists("schemaVersion") Then
            If Not AR_VersionIs(manifest.Item("schemaVersion"), 1) Then Err.Raise 5, , "Unsupported app schemaVersion."
            CheckManifestV1 manifest
        End If
        config.AppId = AR_Text(manifest, "id", 64, config.AppId)
        config.AppName = AR_Text(manifest, "name", 120, config.AppName)
        config.EntryFile = AR_Text(manifest, "entry", 240, config.EntryFile)
        If manifest.Exists("hostApi") Then
            If IsObject(manifest.Item("hostApi")) Or IsArray(manifest.Item("hostApi")) Then Err.Raise 5, , "hostApi must be a number."
            If VarType(manifest.Item("hostApi")) = vbBoolean Or VarType(manifest.Item("hostApi")) = vbString Or Not IsNumeric(manifest.Item("hostApi")) Then Err.Raise 5, , "hostApi must be a number."
            If CDbl(manifest.Item("hostApi")) <> RN_PROTOCOL_VERSION Then Err.Raise 5, , "Unsupported app hostApi version."
        End If
        If manifest.Exists("permissions") Then
            config.AllowRead = False
            If Not IsObject(manifest.Item("permissions")) Then Err.Raise 5, , "permissions must be a JSON array."
            Set permissions = manifest.Item("permissions")
            If Not TypeOf permissions Is Collection Then Err.Raise 5, , "permissions must be a JSON array."
            Set seen = JsonObject()
            For Each permission In permissions
                If VarType(permission) <> vbString Then Err.Raise 5, , "Permission names must be strings."
                If seen.Exists(permission) Then Err.Raise 5, , "Duplicate app permission."
                seen.Add permission, True
                Select Case CStr(permission)
                    Case adapterId & ".read": config.AllowRead = RN_ALLOW_READ()
                    Case adapterId & ".write": wantsWrite = True
                    Case "files.read": config.FilesRead = RN_ALLOW_READ()
                    Case "files.write": config.FilesWrite = grantWrite And RN_ALLOW_WRITE()
                    Case "vba.read": config.VbaRead = (config.SourceKind = "bundled") And RN_ALLOW_READ()
                    Case "vba.write": config.VbaWrite = (config.SourceKind = "bundled") And grantWrite And RN_ALLOW_WRITE()
                    Case "chat.ui": config.ChatAccess = (config.SourceKind = "bundled" Or config.SourceKind = "local")
                    Case Else: Err.Raise 5, , "Unsupported app permission: " & CStr(permission)
                End Select
            Next permission
        End If
    End If
    config.FilesWrite = config.FilesRead And config.FilesWrite
    config.EntryFile = RN_ValidateEntry(config.EntryFile)
    candidate = RN_ExpandPath(Replace(config.EntryFile, "/", "\"), config.ContentFolder)
    If Not RN_PathInside(candidate, config.ContentFolder) Then Err.Raise 5, , "Entry must stay inside app root."
    If Not RN_FileExists(candidate) Then Err.Raise 53, "RN_DescribeApp", "App entry not found: " & candidate
    config.AllowWrite = (grantWrite And RN_ALLOW_WRITE And wantsWrite And config.AllowRead)
    config.HostName = "app-" & RN_RootKey(config.ContentFolder) & ".rnow.example"
    config.Origin = "https://" & config.HostName
End Sub

Private Sub CheckManifestV1(ByVal manifest As Object)
    Dim key As Variant, version As String, assets As Collection
    For Each key In Array("id", "name", "version", "hostApi", "entry", "permissions")
        If Not manifest.Exists(key) Then Err.Raise 5, "app.json", "Missing key: " & key
    Next key
    For Each key In manifest.Keys
        Select Case CStr(key)
            Case "id", "name", "version", "hostApi", "entry", "permissions", "schemaVersion", "assets"
            Case Else: Err.Raise 5, "app.json", "Unknown key: " & key
        End Select
    Next key
    version = AR_Text(manifest, "version", 96, "")
    If manifest.Exists("assets") Then Set assets = BundleAssets(manifest)
End Sub

Private Function AR_VersionIs(ByVal value As Variant, ByVal expected As Long) As Boolean
    Select Case VarType(value)
        Case vbInteger, vbLong, vbDouble: AR_VersionIs = (CDbl(value) = expected)
    End Select
End Function

Private Function AR_Text(ByVal source As Object, ByVal key As String, ByVal limit As Long, ByVal fallback As String) As String
    Dim value As String, i As Long
    If Not source.Exists(key) Then AR_Text = fallback: Exit Function
    If VarType(source.Item(key)) <> vbString Then Err.Raise 5, "app.json", key & " must be a string."
    value = CStr(source.Item(key))
    If Len(value) = 0 Or Len(value) > limit Then Err.Raise 5, "app.json", "Invalid " & key & " length."
    For i = 1 To Len(value)
        If (AscW(Mid$(value, i, 1)) And &HFFFF&) < 32 Then Err.Raise 5, "app.json", "Control character in " & key
    Next i
    AR_Text = value
End Function

Private Sub ValidateRelativeAsset(ByVal entry As String)
    Dim i As Long, ch As String, parts As Variant, part As Variant
    If Len(entry) = 0 Or Len(entry) > 240 Then Err.Raise 5, "app.json", "Invalid entry path."
    For i = 1 To Len(entry)
        ch = Mid$(entry, i, 1)
        If InStr(1, "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-/.", ch, vbBinaryCompare) = 0 Then
            Err.Raise 5, "app.json", "Use an ASCII relative HTML entry path, for example index.html."
        End If
    Next i
    parts = Split(entry, "/")
    For Each part In parts
        If Len(CStr(part)) = 0 Or part = "." Or part = ".." Then Err.Raise 5, "app.json", "Invalid entry path segment."
        If Right$(CStr(part), 1) = "." Then Err.Raise 5, "app.json", "Trailing dot in entry path."
    Next part
End Sub

Public Function RN_ValidateEntry(ByVal entry As String) As String
    ValidateRelativeAsset entry
    If LCase$(Right$(entry, 5)) <> ".html" And LCase$(Right$(entry, 4)) <> ".htm" Then Err.Raise 5, "app.json", "Entry must be an HTML file."
    RN_ValidateEntry = entry
End Function

Public Function RN_PathInside(ByVal path As String, ByVal root As String) As Boolean
    Dim prefix As String
    prefix = root
    If Right$(prefix, 1) <> "\" Then prefix = prefix & "\"
    RN_PathInside = (Len(path) > Len(prefix) And StrComp(Left$(path, Len(prefix)), prefix, vbTextCompare) = 0)
End Function


Private Function BundleAssets(ByVal manifest As Object) As Collection
    Dim assets As Collection, file As Variant, seen As Object
    Set seen = JsonObject()
    seen.CompareMode = vbTextCompare
    If manifest.Exists("assets") Then
        Set assets = manifest.Item("assets")
    Else
        ' Migration for Foundation's original flat workbench.
        Set assets = New Collection
        For Each file In Array("index.html", "app.css", "app.js", "shell.js", "bridge.js", "app.json")
            assets.Add file
        Next file
    End If
    If assets.Count < 1 Or assets.Count > 128 Then Err.Raise 5, , "Invalid bundled asset count."
    For Each file In assets
        If VarType(file) <> vbString Then Err.Raise 5, , "Expected a relative asset name."
        ValidateRelativeAsset CStr(file)
        If seen.Exists(file) Then Err.Raise 5, , "Duplicate bundled asset."
        seen.Add file, True
    Next file
    If Not seen.Exists("app.json") Or Not seen.Exists(AR_Text(manifest, "entry", 240, "index.html")) Then
        Err.Raise 5, "app.json", "The bundle must include its manifest and entry."
    End If
    Set BundleAssets = assets
End Function

Public Sub RN_InstallBundledApp()
    Dim source As String, destination As String, stage As String, file As Variant, files As Collection
    Dim stageOwned As Boolean, description As String
    On Error GoTo Failed
    If HostIsRunning() Then Err.Raise 5, , "Close the app before installing its files."
    source = RN_ExpandPath(RN_CONTENT_DIRECTORY, RN_SettingsBase())
    destination = RN_JoinPath(RN_ExpandPath(RN_LOCAL_APPS_DIRECTORY, RN_SettingsBase()), RN_DEFAULT_LOCAL_APP)
    If RN_FolderExists(destination) Then Err.Raise 5, , "Destination already exists; your edits were preserved: " & destination
    Set files = BundleAssets(JsonParseRequest(RN_ReadUtf8File(RN_JoinPath(source, "app.json"), 65536)))
    For Each file In files
        If Not RN_FileExists(RN_JoinPath(source, Replace(CStr(file), "/", "\"))) Then Err.Raise 53, , "Missing bundled asset: " & CStr(file)
    Next file
    stage = destination & ".install-" & RN_NewIdentity()
    If RN_FolderExists(stage) Then Err.Raise 5, , "Unexpected staging directory collision."
    RN_EnsureFolder RN_ParentPath(destination)
    MkDir stage
    stageOwned = True
    For Each file In files
        RN_EnsureFolder RN_ParentPath(RN_JoinPath(stage, Replace(CStr(file), "/", "\")))
        FileCopy RN_JoinPath(source, Replace(CStr(file), "/", "\")), RN_JoinPath(stage, Replace(CStr(file), "/", "\"))
    Next file
    Name stage As destination
    stageOwned = False
    MsgBox "Editable app installed:" & vbCrLf & destination & vbCrLf & "RN_ShowApp will now use this folder.", vbInformation, "RNow"
    Exit Sub
Failed:
    description = Err.Description
    On Error Resume Next
    If stageOwned Then
        CreateObject("Scripting.FileSystemObject").DeleteFolder stage, True
    End If
    MsgBox description, vbExclamation, "Install local app"
End Sub
