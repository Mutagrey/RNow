Attribute VB_Name = "RN_Core_Files"
Option Explicit

Private Type RN_FileInfo
    attributes As Long
    createdLow As Long
    createdHigh As Long
    accessLow As Long
    accessHigh As Long
    writeLow As Long
    writeHigh As Long
    volume As Long
    sizeHigh As Long
    sizeLow As Long
    links As Long
    indexHigh As Long
    indexLow As Long
End Type

Public Declare PtrSafe Function RN_MoveFile Lib "kernel32" Alias "MoveFileExW" (ByVal oldPath As LongPtr, ByVal newPath As LongPtr, ByVal flags As Long) As Long
Public Declare PtrSafe Function RN_Attributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal path As LongPtr) As Long
Private Declare PtrSafe Function DriveType Lib "kernel32" Alias "GetDriveTypeW" (ByVal root As LongPtr) As Long
Private Declare PtrSafe Function FinalPath Lib "kernel32" Alias "GetFinalPathNameByHandleW" (ByVal handle As LongPtr, ByVal buffer As LongPtr, ByVal size As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function CreateDir Lib "kernel32" Alias "CreateDirectoryW" (ByVal path As LongPtr, ByVal security As LongPtr) As Long
Private Declare PtrSafe Function OpenHandle Lib "kernel32" Alias "CreateFileW" (ByVal path As LongPtr, ByVal desiredAccess As Long, ByVal share As Long, ByVal security As LongPtr, ByVal creation As Long, ByVal flags As Long, ByVal template As LongPtr) As LongPtr
Private Declare PtrSafe Function SetHandleInfo Lib "kernel32" Alias "SetFileInformationByHandle" (ByVal handle As LongPtr, ByVal infoClass As Long, ByRef disposition As Byte, ByVal size As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function HandleInfo Lib "kernel32" Alias "GetFileInformationByHandle" (ByVal handle As LongPtr, ByRef info As RN_FileInfo) As Long
Private Declare PtrSafe Function WriteBytes Lib "kernel32" Alias "WriteFile" (ByVal handle As LongPtr, ByVal data As LongPtr, ByVal size As Long, ByRef written As Long, ByVal overlapped As LongPtr) As Long
Private Declare PtrSafe Function ReadBytes Lib "kernel32" Alias "ReadFile" (ByVal handle As LongPtr, ByVal data As LongPtr, ByVal size As Long, ByRef received As Long, ByVal overlapped As LongPtr) As Long
Private Declare PtrSafe Function FlushFileBuffers Lib "kernel32" (ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function ToUtf8 Lib "kernel32" Alias "WideCharToMultiByte" (ByVal page As Long, ByVal flags As Long, ByVal inputPtr As LongPtr, ByVal size As Long, ByVal outputPtr As LongPtr, ByVal capacity As Long, ByVal defaultChar As LongPtr, ByVal used As LongPtr) As Long

Public Const RN_CHUNK_BYTES As Long = 262144
Public Const RN_FILE_LIMIT As Long = 134217728

Public Sub RN_ResourceError(ByVal code As String, ByVal message As String)
    Err.Raise vbObjectError + 2480, "RN_BRIDGE:" & code, message
End Sub

Public Sub RN_CloseFileHandle(ByRef handle As LongPtr)
    If handle <> 0 And handle <> -1 Then CloseHandle handle
    handle = 0
End Sub

Public Function RN_CreateFileNew(ByVal path As String, Optional ByVal transient As Boolean = False) As LongPtr
    Dim flags As Long, rights As Long, handle As LongPtr
    flags = &H80: rights = &H40000000
    If transient Then flags = &H4000100: rights = rights Or &H10000
    handle = OpenHandle(StrPtr(path), rights, 0, 0, 1, flags, 0)
    If handle = -1 Then RN_ResourceError "BUSY", "Cannot acquire exclusive file."
    RN_CreateFileNew = handle
End Function

Public Function RN_CreateStage(ByVal path As String) As LongPtr
    Dim handle As LongPtr, remove As Byte
    handle = OpenHandle(StrPtr(path), &H40010000, 0, 0, 1, &H80, 0)
    If handle = -1 Then RN_ResourceError "BUSY", "Cannot create staging file."
    remove = 1
    If SetHandleInfo(handle, 4, remove, 1) = 0 Then
        RN_CloseFileHandle handle
        Kill path
        RN_ResourceError "IO_ERROR", "Staging requires file disposition support."
    End If
    RN_CreateStage = handle
End Function

Public Sub RN_KeepStage(ByVal handle As LongPtr)
    Dim keep As Byte
    If SetHandleInfo(handle, 4, keep, 1) = 0 Then RN_ResourceError "IO_ERROR", "Cannot prepare the file for publication."
End Sub

Public Sub RN_FilePut(ByVal handle As LongPtr, ByVal data As LongPtr, ByVal count As Long)
    Dim written As Long
    If WriteBytes(handle, data, count, written, 0) = 0 Or written <> count Then RN_ResourceError "IO_ERROR", "Incomplete write."
End Sub

Public Sub RN_FileGet(ByVal handle As LongPtr, ByVal data As LongPtr, ByVal count As Long)
    Dim received As Long
    If ReadBytes(handle, data, count, received, 0) = 0 Or received <> count Then RN_ResourceError "IO_ERROR", "Incomplete read."
End Sub

Public Sub RN_FlushFile(ByVal handle As LongPtr)
    If FlushFileBuffers(handle) = 0 Then RN_ResourceError "IO_ERROR", "Cannot flush the staged file."
End Sub

Public Sub RN_WriteUtf8New(ByVal path As String, ByVal value As String)
    Dim handle As LongPtr, bytes() As Byte, count As Long, code As Long, message As String
    On Error GoTo Failed
    handle = RN_CreateFileNew(path)
    If Len(value) > 0 Then
        count = ToUtf8(65001, &H80, StrPtr(value), Len(value), 0, 0, 0, 0)
        If count < 1 Then Err.Raise 5, , "Invalid UTF-16."
        ReDim bytes(0 To count - 1)
        If ToUtf8(65001, &H80, StrPtr(value), Len(value), VarPtr(bytes(0)), count, 0, 0) <> count Then Err.Raise 5
        RN_FilePut handle, VarPtr(bytes(0)), count
    End If
    RN_FlushFile handle
    RN_CloseFileHandle handle
    Exit Sub
Failed:
    code = Err.Number: message = Err.Description
    RN_CloseFileHandle handle
    Err.Raise code, "RN_WriteUtf8New", message
End Sub

Public Function RN_ResourcePath(ByVal root As String, ByVal relative As String) As String
    Dim part As Variant, ch As String, stem As String, i As Long
    If Len(relative) > 220 Or InStr(relative, "\") > 0 Then GoTo BadPath
    If Len(relative) = 0 Then RN_ResourcePath = root: Exit Function
    For Each part In Split(relative, "/")
        If Len(part) = 0 Or Len(part) > 120 Or Right$(part, 1) = "." Or Right$(part, 1) = " " Then GoTo BadPath
        If LCase$(Left$(part, 6)) = ".rnow-" Then GoTo BadPath
        For i = 1 To Len(part)
            ch = Mid$(part, i, 1)
            If (AscW(ch) And &HFFFF&) < 32 Or InStr("<>:""|?*%", ch) > 0 Then GoTo BadPath
        Next i
        stem = UCase$(RTrim$(Split(CStr(part), ".")(0)))
        Select Case stem
            Case "CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$", "CLOCK$": GoTo BadPath
        End Select
        If Len(stem) = 4 And (Left$(stem, 3) = "COM" Or Left$(stem, 3) = "LPT") Then
            If InStr("0123456789" & ChrW$(185) & ChrW$(178) & ChrW$(179), Right$(stem, 1)) > 0 Then GoTo BadPath
        End If
    Next part
    RN_ResourcePath = RN_JoinPath(root, Replace(relative, "/", "\"))
    Exit Function
BadPath:
    RN_ResourceError "INVALID_PATH", "Use a relative file name inside the selected root."
End Function

' Hold each directory open without delete sharing until the operation finishes.
Public Function RN_PinDirectory(ByVal path As String) As Collection
    Dim pins As New Collection, parent As String, handle As LongPtr, info As RN_FileInfo
    Dim code As Long, message As String
    On Error GoTo Failed
    If Len(path) < 3 Or Mid$(path, 2, 2) <> ":\" Then RN_ResourceError "INVALID_PATH", "Choose a local drive."
    If Len(path) = 3 Then
        Select Case DriveType(StrPtr(path))
            Case 2, 3
            Case Else: RN_ResourceError "INVALID_PATH", "Choose a local fixed or removable drive."
        End Select
    End If
    If Len(path) > 3 Then
        parent = RN_ParentPath(path)
        Set pins = RN_PinDirectory(parent)
    End If
    handle = OpenHandle(StrPtr(path), &H80, 3, 0, 3, &H2200000, 0)
    If handle = -1 Then RN_ResourceError "IO_ERROR", "Directory is unavailable."
    If HandleInfo(handle, info) = 0 Or (info.attributes And &H410) <> &H10 Then RN_ResourceError "INVALID_PATH", "Reparse points are excluded."
    pins.Add handle: handle = 0
    Set RN_PinDirectory = pins
    Exit Function
Failed:
    code = Err.Number: message = Err.Description
    RN_CloseFileHandle handle
    RN_Unpin pins
    Err.Raise code, "RN_BRIDGE:INVALID_PATH", message
End Function

Public Function RN_PhysicalDirectory(ByVal path As String) As String
    Dim pins As Collection, buffer As String, count As Long, code As Long, message As String
    On Error GoTo Failed
    Set pins = RN_PinDirectory(path)
    buffer = String$(32768, vbNullChar)
    count = FinalPath(CLngPtr(pins(pins.Count)), StrPtr(buffer), Len(buffer), 0)
    If count < 5 Or count >= Len(buffer) Then Err.Raise 5, , "Cannot resolve physical directory."
    If Left$(buffer, 4) <> "\\?\" Then Err.Raise 5, , "Unexpected physical directory."
    RN_PhysicalDirectory = Mid$(buffer, 5, count - 4)
    RN_Unpin pins
    Exit Function
Failed:
    code = Err.Number: message = Err.Description: RN_Unpin pins
    Err.Raise code, "RN_BRIDGE:INVALID_PATH", message
End Function

Public Sub RN_MakeDirectory(ByVal path As String)
    Dim pins As Collection, made As Long
    Set pins = RN_PinDirectory(RN_ParentPath(path))
    made = CreateDir(StrPtr(path), 0)
    RN_Unpin pins
    If made = 0 Then RN_ResourceError "CONFLICT", "Cannot create folder. Check if the name already exists."
End Sub

Public Sub RN_Unpin(ByRef pins As Collection)
    Dim item As Variant, handle As LongPtr
    If pins Is Nothing Then Exit Sub
    For Each item In pins
        handle = item: RN_CloseFileHandle handle
    Next item
    Set pins = Nothing
End Sub

Public Function RN_OpenFileRead(ByVal path As String, ByRef revision As String, ByRef size As Long, Optional ByVal allowMissing As Boolean = False) As LongPtr
    Dim handle As LongPtr, info As RN_FileInfo, lastError As Long
    handle = OpenHandle(StrPtr(path), &H80000000, 1, 0, 3, &H200000, 0)
    If handle = -1 Then
        lastError = Err.LastDllError
        If lastError = 2 And allowMissing Then revision = "missing": Exit Function
        If lastError = 2 Then RN_ResourceError "NOT_FOUND", "File does not exist."
        RN_ResourceError "BUSY", "File unavailable."
    End If
    If HandleInfo(handle, info) = 0 Or (info.attributes And &H410) <> 0 Then
        RN_CloseFileHandle handle
        RN_ResourceError "INVALID_PATH", "Expected an ordinary file."
    End If
    If info.sizeHigh <> 0 Or info.sizeLow < 0 Or info.sizeLow > RN_FILE_LIMIT Then
        RN_CloseFileHandle handle
        RN_ResourceError "LIMIT_EXCEEDED", "File exceeds 128 MiB."
    End If
    size = info.sizeLow
    revision = Hex$(info.volume) & "-" & Hex$(info.indexHigh) & "-" & Hex$(info.indexLow) & "-" & Hex$(info.writeHigh) & "-" & Hex$(info.writeLow) & "-" & Hex$(size)
    RN_OpenFileRead = handle
End Function

Public Function RN_FileRevision(ByVal path As String) As String
    Dim handle As LongPtr, revision As String, size As Long
    handle = RN_OpenFileRead(path, revision, size, True)
    RN_CloseFileHandle handle
    RN_FileRevision = revision
End Function
