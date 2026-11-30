Attribute VB_Name = "RN_Test_Resources"
Option Explicit

Public Function RN_CheckResources() As String
    Dim folder As String, path As String, phase As String, report As String
    Dim writer As RN_Core_FileLease, stale As RN_Core_FileLease, reader As RN_Core_FileLease
    Dim reply As Object, stream As LongPtr, outgoing As LongPtr, position As Long, got As Long
    Dim block() As Byte, received() As Byte, errorSource As String
    Dim books As RN_Excel_Resources, a As Excel.Workbook, b As Excel.Workbook, previous As Excel.Workbook
    Dim bound As Excel.Workbook, idA As String, idB As String, cfg As RN_HostConfig
    Const total As Long = 33554432
    On Error GoTo Failed
    If HostIsRunning() Then Err.Raise 5, , "Close RNow before testing."
    phase = "two books"
    Set previous = Application.ActiveWorkbook
    Set a = Application.Workbooks.Add(xlWBATWorksheet): Set b = Application.Workbooks.Add(xlWBATWorksheet)
    cfg.AllowRead = True: cfg.AllowWrite = True
    Set books = New RN_Excel_Resources: books.Initialize a, cfg
    idA = books.DefaultId: idB = books.BindWorkbook(b, False)
    Set bound = books.BookFor(idA, True)
    If Not bound Is a Then Err.Raise 5, , "Focus redirected the binding."
    a.Close False: Set a = Nothing
    On Error Resume Next
    Set bound = books.BookFor(idA, False): errorSource = Err.Source: Err.Clear
    On Error GoTo Failed
    If errorSource <> "RN_BRIDGE:CLOSED" Then Err.Raise 5, , "Closed workbook survived."
    Set bound = books.BookFor(idB, False)
    If Not bound Is b Then Err.Raise 5, , "Second binding changed."
    phase = "32 MiB / write"
    folder = RN_JoinPath(Environ$("TEMP"), "rnow-check-" & RN_NewIdentity()): RN_EnsureFolder folder
    path = RN_JoinPath(folder, "test.bin")
    Set writer = New RN_Core_FileLease: Set stale = New RN_Core_FileLease
    Set reply = writer.Start("a", path, True, "missing", total)
    Set reply = stale.Start("b", path, True, "missing", 0)
    ReDim block(0 To RN_CHUNK_BYTES - 1): ReDim received(0 To RN_CHUNK_BYTES - 1)
    For position = 0 To total - 1 Step RN_CHUNK_BYTES
        block(0) = CByte(position \ RN_CHUNK_BYTES): block(RN_CHUNK_BYTES - 1) = 251
        stream = RN_MemoryStream(VarPtr(block(0)), RN_CHUNK_BYTES)
        If stream = 0 Then Err.Raise 7
        outgoing = writer.Transfer("PUT", position, stream): NV_Release stream
    Next position
    Set reply = writer.Publish(): writer.Dispose
    phase = "CAS"
    On Error Resume Next
    Set reply = stale.Publish(): errorSource = Err.Source: Err.Clear
    On Error GoTo Failed
    If errorSource <> "RN_BRIDGE:CONFLICT" Then Err.Raise 5, , "Expected a revision conflict."
    stale.Dispose
    phase = "32 MiB / read"
    Set reader = New RN_Core_FileLease
    Set reply = reader.Start("a", path, False, "", 0)
    If reply.Item("size") <> total Then Err.Raise 5, , "Length mismatch."
    For position = 0 To total - 1 Step RN_CHUNK_BYTES
        outgoing = reader.Transfer("GET", position, 0): got = 0
        NV_CheckHR NV_Call(outgoing, 3, CLngPtr(VarPtr(received(0))), CLng(RN_CHUNK_BYTES), CLngPtr(VarPtr(got))), "Read test block"
        NV_Release outgoing
        If got <> RN_CHUNK_BYTES Or received(0) <> position \ RN_CHUNK_BYTES Or received(got - 1) <> 251 Then Err.Raise 5, , "Data mismatch."
    Next position
    report = "PASS two books / 32 MiB / CAS"
    GoTo Cleanup
Failed:
    report = "FAIL " & phase & ": " & Err.Description
Cleanup:
    On Error Resume Next
    NV_Release stream: NV_Release outgoing
    Set reader = Nothing: Set writer = Nothing: Set stale = Nothing: Set books = Nothing
    If Len(path) > 0 Then Kill path
    If Len(folder) > 0 Then RmDir folder
    If Not a Is Nothing Then a.Close False
    If Not b Is Nothing Then b.Close False
    If Not previous Is Nothing Then previous.Activate
    RN_CheckResources = report
End Function
