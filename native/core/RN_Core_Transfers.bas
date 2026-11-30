Attribute VB_Name = "RN_Core_Transfers"
Option Explicit

Public Declare PtrSafe Function RN_MemoryStream Lib "shlwapi" Alias "SHCreateMemStream" (ByVal data As LongPtr, ByVal count As Long) As LongPtr
Private mLeases As Object
Private mPage As String

Public Sub RN_DataReset(ByVal page As String)
    Set mLeases = Nothing
    mPage = page
    If Len(page) > 0 Then Set mLeases = JsonObject()
End Sub

Public Sub RN_ExpireLeases()
    Dim key As Variant, lease As RN_Core_FileLease
    If mLeases Is Nothing Then Exit Sub
    For Each key In mLeases.Keys
        Set lease = mLeases.Item(key)
        If lease.Expired Then mLeases.Remove key
    Next key
End Sub

Public Sub RN_RevokeBinding(ByVal binding As String)
    Dim key As Variant, lease As RN_Core_FileLease
    If mLeases Is Nothing Then Exit Sub
    For Each key In mLeases.Keys
        Set lease = mLeases.Item(key)
        If lease.Binding = binding Then mLeases.Remove key
    Next key
End Sub

Public Function RN_OpenLease(ByVal binding As String, ByVal path As String, ByVal writing As Boolean, ByVal revision As String, ByVal size As Long) As Object
    Dim lease As New RN_Core_FileLease, result As Object, id As String
    If mLeases Is Nothing Then RN_ResourceError "CLOSED", "Page closed."
    RN_ExpireLeases
    If mLeases.Count >= 8 Then RN_ResourceError "BUSY", "Too many open transfers."
    id = RN_NewIdentity()
    Set result = lease.Start(binding, path, writing, revision, size)
    result.Add "lease", id
    result.Add "url", "/.rnow-data/" & mPage & "/" & id & "/"
    mLeases.Add id, lease
    Set RN_OpenLease = result
End Function

Public Function RN_FinishLease(ByVal id As String, ByVal publish As Boolean) As Object
    Dim lease As RN_Core_FileLease
    Set RN_FinishLease = JsonObject()
    If mLeases Is Nothing Then RN_ResourceError "CLOSED", "Page closed."
    If Not mLeases.Exists(id) Then
        If publish Then RN_ResourceError "STALE_CURSOR", "Lease expired."
        Exit Function
    End If
    Set lease = mLeases.Item(id)
    mLeases.Remove id
    If publish Then Set RN_FinishLease = lease.Publish()
    lease.Dispose
End Function

Public Function RN_ComString(ByVal instance As LongPtr, ByVal slot As Long, ByVal limit As Long) As String
    Dim pointer As LongPtr, code As Long, description As String
    On Error GoTo Failed
    NV_CheckHR NV_Call(instance, slot, CLngPtr(VarPtr(pointer))), "Read string"
    RN_ComString = NV_ReadUtf16(pointer, limit)
    NV_FreeCoTaskMem pointer
    Exit Function
Failed:
    code = Err.Number: description = Err.Description: NV_FreeCoTaskMem pointer
    Err.Raise code, "RN_ComString", description
End Function

' JSON, Office objects, path resolution, opening files and commits stay on the control plane.
Public Sub RN_DataRequest(ByVal env As LongPtr, ByVal args As LongPtr, ByVal origin As String, ByVal allowed As Boolean)
    Dim outgoing As LongPtr, response As LongPtr, status As Long, reason As String, headers As String
    On Error GoTo Failed
    status = 409: reason = "Transfer rejected"
    If allowed And Not mLeases Is Nothing Then
        If TryChunk(args, origin, outgoing) Then status = 200: reason = "OK"
    End If
    headers = "Cache-Control: no-store" & vbCrLf & "Content-Type: application/octet-stream" & vbCrLf & "X-Content-Type-Options: nosniff"
    NV_CheckHR NV_Call(env, WV_ENV_CREATE_RESPONSE, CLngPtr(outgoing), CLng(status), CLngPtr(StrPtr(reason)), CLngPtr(StrPtr(headers)), CLngPtr(VarPtr(response))), "Build chunk response"
    NV_CheckHR NV_Call(args, WV_RESOURCE_PUT_RESPONSE, CLngPtr(response)), "Return chunk"
Done:
    NV_Release response: NV_Release outgoing
    Exit Sub
Failed:
    HostCallbackFailure "Data response", Err.Number, "Cannot deliver chunk."
    Resume Done
End Sub

Private Function TryChunk(ByVal args As LongPtr, ByVal origin As String, ByRef outgoing As LongPtr) As Boolean
    Dim request As LongPtr, incoming As LongPtr, uri As String, verb As String, prefix As String
    Dim parts As Variant, id As String, offset As Long, lease As RN_Core_FileLease
    On Error GoTo Failed
    NV_CheckHR NV_Call(args, WV_RESOURCE_GET_REQUEST, CLngPtr(VarPtr(request))), "Resource request"
    uri = RN_ComString(request, WV_REQUEST_GET_URI, 1024)
    prefix = origin & "/.rnow-data/" & mPage & "/"
    If Left$(uri, Len(prefix)) <> prefix Then GoTo Done
    parts = Split(Mid$(uri, Len(prefix) + 1), "/")
    If UBound(parts) <> 1 Then GoTo Done
    id = parts(0)
    If Not mLeases.Exists(id) Then GoTo Done
    If Len(parts(1)) < 1 Or Len(parts(1)) > 9 Or parts(1) Like "*[!0-9]*" Then GoTo Done
    offset = CLng(parts(1))
    Set lease = mLeases.Item(id)
    verb = RN_ComString(request, WV_REQUEST_GET_METHOD, 16)
    If verb = "PUT" Then NV_CheckHR NV_Call(request, WV_REQUEST_GET_CONTENT, CLngPtr(VarPtr(incoming))), "Chunk content"
    outgoing = lease.Transfer(verb, offset, incoming)
    TryChunk = True
Done:
    NV_Release incoming: NV_Release request
    Exit Function
Failed:
    If Not lease Is Nothing Then mLeases.Remove id
    Resume Done
End Function
