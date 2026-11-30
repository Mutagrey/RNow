Attribute VB_Name = "RN_App_Registry"
Option Explicit

' Local app descriptions are data, not authority. The launcher grants access.
' Each normalized root receives its own origin AND profile. The root hash is
' an identity key, not a signature or authenticity check of editable source.
Private Declare PtrSafe Function AR_CryptAcquireContextW Lib "advapi32.dll" Alias "CryptAcquireContextW" (ByRef provider As LongPtr, ByVal container As LongPtr, ByVal providerName As LongPtr, ByVal providerType As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CryptCreateHash Lib "advapi32.dll" Alias "CryptCreateHash" (ByVal provider As LongPtr, ByVal algorithm As Long, ByVal key As LongPtr, ByVal flags As Long, ByRef hash As LongPtr) As Long
Private Declare PtrSafe Function AR_CryptHashData Lib "advapi32.dll" Alias "CryptHashData" (ByVal hash As LongPtr, ByVal bytes As LongPtr, ByVal count As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CryptGetHashParam Lib "advapi32.dll" Alias "CryptGetHashParam" (ByVal hash As LongPtr, ByVal parameter As Long, ByRef bytes As Byte, ByRef count As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CryptDestroyHash Lib "advapi32.dll" Alias "CryptDestroyHash" (ByVal hash As LongPtr) As Long
Private Declare PtrSafe Function AR_CryptReleaseContext Lib "advapi32.dll" Alias "CryptReleaseContext" (ByVal provider As LongPtr, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CoCreateGuid Lib "ole32.dll" Alias "CoCreateGuid" (ByRef guid As NV_GUID) As Long
Private Declare PtrSafe Function AR_StringFromGUID2 Lib "ole32.dll" Alias "StringFromGUID2" (ByRef guid As NV_GUID, ByVal output As LongPtr, ByVal capacity As Long) As Long
Private Declare PtrSafe Function AR_MultiByteToWideChar Lib "kernel32.dll" Alias "MultiByteToWideChar" (ByVal page As Long, ByVal flags As Long, ByRef bytes As Byte, ByVal byteCount As Long, ByVal output As LongPtr, ByVal capacity As Long) As Long

Public Function RN_RootKey(ByVal root As String) As String
    Dim provider As LongPtr, hash As LongPtr, bytes(0 To 31) As Byte
    Dim count As Long, i As Long, result As String, code As Long, description As String
    On Error GoTo Failed
    root = UCase$(RN_ExpandPath(root, ThisWorkbook.Path))
    If AR_CryptAcquireContextW(provider, 0, 0, 24, &HF0000000) = 0 Then Err.Raise 5, , "Cannot acquire the Windows SHA-256 provider."
    If AR_CryptCreateHash(provider, &H800C, 0, 0, hash) = 0 Then Err.Raise 5, , "Cannot create SHA-256 hash."
    If AR_CryptHashData(hash, StrPtr(root), LenB(root), 0) = 0 Then Err.Raise 5, , "Cannot hash app root."
    count = 32
    If AR_CryptGetHashParam(hash, 2, bytes(0), count, 0) = 0 Then Err.Raise 5, , "Cannot read app root hash."
    If count <> 32 Then Err.Raise 5, , "Unexpected SHA-256 size."
    For i = 0 To 31
        result = result & LCase$(Right$("0" & Hex$(bytes(i)), 2))
    Next i
    AR_CryptDestroyHash hash: hash = 0
    AR_CryptReleaseContext provider, 0: provider = 0
    RN_RootKey = Left$(result, 40)
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    If hash <> 0 Then AR_CryptDestroyHash hash
    If provider <> 0 Then AR_CryptReleaseContext provider, 0
    Err.Raise code, "RN_RootKey", description
End Function

Public Function RN_NewIdentity() As String
    Dim guid As NV_GUID, text As String, count As Long
    NV_CheckHR AR_CoCreateGuid(guid), "CoCreateGuid"
    text = String$(39, vbNullChar)
    count = AR_StringFromGUID2(guid, StrPtr(text), Len(text))
    If count <> 39 Then Err.Raise 5, "RN_NewIdentity", "Cannot format session identity."
    RN_NewIdentity = LCase$(Mid$(text, 2, 36))
End Function

Public Sub RN_DescribeApp(ByRef config As RN_HostConfig, ByVal grantWrite As Boolean)
    Dim manifest As Object, permissions As Object, permission As Variant
    Dim manifestFile As String, candidate As String, wantsWrite As Boolean
    If Not RN_FolderExists(config.ContentFolder) Then Err.Raise 76, "RN_DescribeApp", "App directory not found: " & config.ContentFolder
    config.AppId = "local-app"
    config.AppName = "Local application"
    config.EntryFile = "index.html"
    config.AllowRead = True
    config.AllowWrite = False
    manifestFile = RN_JoinPath(config.ContentFolder, "app.json")
    If RN_FileExists(manifestFile) Then
        Set manifest = JsonParseRequest(RN_ReadUtf8File(manifestFile, 65536))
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
            For Each permission In permissions
                If VarType(permission) <> vbString Then Err.Raise 5, , "Permission names must be strings."
                Select Case CStr(permission)
                    Case "excel.read": config.AllowRead = True
                    Case "excel.write": wantsWrite = True
                    Case Else: Err.Raise 5, , "Unsupported app permission: " & CStr(permission)
                End Select
            Next permission
        End If
    End If
    config.EntryFile = RN_ValidateEntry(config.EntryFile)
    candidate = RN_ExpandPath(Replace(config.EntryFile, "/", "\"), config.ContentFolder)
    If Not RN_PathInside(candidate, config.ContentFolder) Then Err.Raise 5, , "Entry must stay inside app root."
    If Not RN_FileExists(candidate) Then Err.Raise 53, "RN_DescribeApp", "App entry not found: " & candidate
    config.AllowWrite = (grantWrite And RN_ALLOW_WRITE And wantsWrite And config.AllowRead)
    config.HostName = "app-" & RN_RootKey(config.ContentFolder) & ".rnwebshell.example"
    config.Origin = "https://" & config.HostName
End Sub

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

Public Function RN_ValidateEntry(ByVal entry As String) As String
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
    If LCase$(Right$(entry, 5)) <> ".html" And LCase$(Right$(entry, 4)) <> ".htm" Then Err.Raise 5, "app.json", "Entry must be an HTML file."
    RN_ValidateEntry = entry
End Function

Public Function RN_PathInside(ByVal path As String, ByVal root As String) As Boolean
    Dim prefix As String
    prefix = root
    If Right$(prefix, 1) <> "\" Then prefix = prefix & "\"
    RN_PathInside = (Len(path) > Len(prefix) And StrComp(Left$(path, Len(prefix)), prefix, vbTextCompare) = 0)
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
    count = AR_MultiByteToWideChar(65001, 8, bytes(0), size, 0, 0)
    If count = 0 Then Err.Raise 5, , "The file must contain valid UTF-8: " & path
    result = String$(count, vbNullChar)
    If AR_MultiByteToWideChar(65001, 8, bytes(0), size, StrPtr(result), count) <> count Then Err.Raise 5, , "Cannot decode UTF-8."
    If Left$(result, 1) = ChrW$(&HFEFF) Then result = Mid$(result, 2)
    RN_ReadUtf8File = result
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    If opened Then Close #f
    Err.Raise code, "RN_ReadUtf8File", description
End Function

Public Sub RN_InstallLocalApp()
    Dim source As String, destination As String, stage As String, file As Variant, files As Variant
    Dim stageOwned As Boolean, description As String
    On Error GoTo Failed
    If HostIsRunning() Then Err.Raise 5, , "Close the app before installing its files."
    RN_SettingsLoad ThisWorkbook.Path
    source = RN_ExpandPath(RN_CONTENT_DIRECTORY, ThisWorkbook.Path)
    destination = RN_JoinPath(RN_ExpandPath(RN_LOCAL_APPS_DIRECTORY, ThisWorkbook.Path), RN_DEFAULT_LOCAL_APP)
    If RN_FolderExists(destination) Then Err.Raise 5, , "Destination already exists; your edits were preserved: " & destination
    files = Array("index.html", "app.css", "app.js", "shell.js", "bridge.js", "app.json")
    For Each file In files
        If Not RN_FileExists(RN_JoinPath(source, CStr(file))) Then Err.Raise 53, , "Missing bundled asset: " & CStr(file)
    Next file
    stage = destination & ".install-" & RN_NewIdentity()
    If RN_FolderExists(stage) Then Err.Raise 5, , "Unexpected staging directory collision."
    RN_EnsureFolder stage
    stageOwned = True
    For Each file In files
        FileCopy RN_JoinPath(source, CStr(file)), RN_JoinPath(stage, CStr(file))
    Next file
    Name stage As destination
    stageOwned = False
    MsgBox "Editable app installed:" & vbCrLf & destination & vbCrLf & "RN_ShowApp will now use this folder.", vbInformation, "RN WebShell"
    Exit Sub
Failed:
    description = Err.Description
    On Error Resume Next
    If stageOwned Then
        For Each file In files
            If RN_FileExists(RN_JoinPath(stage, CStr(file))) Then Kill RN_JoinPath(stage, CStr(file))
        Next file
        RmDir stage
    End If
    MsgBox description, vbExclamation, "Install local app"
End Sub
