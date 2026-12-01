Attribute VB_Name = "RN_Test_Bridge"
Option Explicit

' Explicit user-run integration test. Creates and closes ONLY its own unsaved
' workbook; uses the real RN_Excel_Bridge/JsonConverter without WebView2 or DLL paths.
' Read-only test covers app capability policy, not a disk file opened read-only.
Public Sub RN_BridgeSelfCheck()
    MsgBox RN_CheckBridge(), vbInformation, "RNow " & RN_VERSION & " / " & NV_Architecture()
End Sub

Public Function RN_CheckBridge() As String
    Dim previousBook As Excel.Workbook, temporaryBook As Excel.Workbook
    Dim sheet As Excel.Worksheet, bridge As RN_Excel_Bridge
    Dim config As RN_HostConfig, response As Object, result As Object
    Dim request As Object, parameters As Object, capabilities As Object
    Dim table As Excel.ListObject, chartBox As Excel.ChartObject, item As Object
    Dim sessionId As String, pageId As String, oldPageId As String
    Dim matrix(1 To 2, 1 To 4) As Variant, replacement(1 To 1, 1 To 1) As Variant
    Dim actual As Variant, rows As Object, unicodeText As String
    Dim oldEvents As Boolean, eventsCaptured As Boolean
    Dim oldAlerts As Boolean, alertsCaptured As Boolean
    Dim e As Long, description As String, cleanupError As String
    On Error GoTo Failed
    If HostIsRunning() Then Err.Raise 5, "RN_BridgeSelfCheck", "Close the native app before testing the bridge."
    Set previousBook = Application.ActiveWorkbook
    oldEvents = Application.EnableEvents: eventsCaptured = True
    oldAlerts = Application.DisplayAlerts: alertsCaptured = True
    ' Do not trigger Workbook_Open/Activate hooks in unrelated add-ins.
    Application.EnableEvents = False
    Set temporaryBook = Application.Workbooks.Add(xlWBATWorksheet)
    Set sheet = temporaryBook.Worksheets(1)
    sheet.Name = "BridgeTest"
    config.AppId = "bridge-self-check": config.AppName = "Bridge self-check"
    config.ContentFolder = "(in-memory self-check)": config.SourceKind = "self-check"
    config.AllowRead = True: config.AllowWrite = True
    Set bridge = New RN_Excel_Bridge
    bridge.Initialize temporaryBook, config
    If Not previousBook Is Nothing Then previousBook.Activate

    Set request = BS_Request("hello", "app.info", "", "", JsonObject())
    Set response = BS_Call(bridge, request)
    Set result = BS_Result(response, "handshake")
    sessionId = CStr(result.Item("sessionId")): pageId = CStr(result.Item("pageId"))
    BS_Assert Len(sessionId) > 0 And Len(pageId) > 0, "Handshake did not provide session/page identities."
    BS_Assert CStr(result.Item("workbook")) = temporaryBook.Name, "Bridge bound to the wrong workbook."

    ' Create objects only in this self-check's temporary workbook.
    sheet.Range("K1").Value2 = "Amount": sheet.Range("K2").Value2 = 1
    Set table = sheet.ListObjects.Add(xlSrcRange, sheet.Range("K1:K2"), , xlYes)
    Set chartBox = sheet.ChartObjects.Add(4, 4, 180, 80)
    chartBox.Chart.ChartType = xlColumnClustered
    Set parameters = JsonObject(): parameters.Add "binding", result.Item("binding"): parameters.Add "sheet", sheet.Name
    Set result = BS_Result(BS_Call(bridge, BS_Request("objects", "excel.objects", sessionId, pageId, parameters)), "sheet objects")
    Set rows = result.Item("items"): BS_Assert rows.Count = 2, "Expected a table and a chart."
    Set item = rows.Item(1): BS_Assert CStr(item.Item("address")) = "K1:K2", "Wrong table address."
    Set item = rows.Item(2): BS_Assert CStr(item.Item("name")) = chartBox.Name, "Wrong chart identity."

    unicodeText = ChrW$(&H4E2D) & vbLf & "line 2"
    matrix(1, 1) = "=1+1": matrix(1, 2) = "0012345678901234567890"
    matrix(1, 3) = True: matrix(1, 4) = Null
    matrix(2, 1) = "'literal": matrix(2, 2) = unicodeText
    matrix(2, 3) = False: matrix(2, 4) = 42.25
    Set parameters = BS_RangeParameters("A1:D2")
    parameters.Add "values", matrix
    Set request = BS_Request("write-once", "excel.writeRange", sessionId, pageId, parameters)
    Set response = BS_Call(bridge, request)
    Set result = BS_Result(response, "write")
    BS_Assert CBool(result.Item("verified")), "Bridge did not verify the write."
    BS_Assert Application.EnableEvents = False, "Bridge changed the caller's EnableEvents setting."
    actual = sheet.Range("A1:D2").Value2
    BS_Assert CStr(actual(1, 1)) = "=1+1", "Formula-like string was altered."
    BS_Assert CStr(actual(1, 2)) = "0012345678901234567890", "Long string identifier was altered."
    BS_Assert VarType(actual(1, 3)) = vbBoolean And CBool(actual(1, 3)), "True was altered."
    BS_Assert IsEmpty(actual(1, 4)), "JSON null did not clear the cell."
    BS_Assert CStr(actual(2, 1)) = "'literal", "Leading quote was altered."
    BS_Assert StrComp(CStr(actual(2, 2)), unicodeText, vbBinaryCompare) = 0, "Unicode or LF changed."
    BS_Assert VarType(actual(2, 3)) = vbBoolean And Not CBool(actual(2, 3)), "False was altered."
    BS_Assert CDbl(actual(2, 4)) = 42.25, "Number changed."
    BS_Assert Not CBool(sheet.Range("A1:D2").HasFormula), "Write created a formula."

    Set request = BS_Request("read-back", "excel.readRange", sessionId, pageId, BS_RangeParameters("A1:D2"))
    Set response = BS_Call(bridge, request)
    Set result = BS_Result(response, "read-back")
    Set rows = result.Item("values")
    actual = JsonMatrixValues(rows)
    BS_Assert UBound(actual, 1) = 2 And UBound(actual, 2) = 4, "Read-back matrix shape changed."
    BS_Assert CStr(actual(1, 2)) = "0012345678901234567890", "JSON response converted a string identifier."
    BS_Assert IsEmpty(actual(1, 4)), "Read-back null/Empty conversion failed."

    ' A different formula with the same result must also invalidate a snapshot.
    sheet.Range("E1").Formula = "=1+1"
    Set response = BS_Call(bridge, BS_Request("revision", "excel.readRange", sessionId, pageId, BS_RangeParameters("E1")))
    Set result = BS_Result(response, "read revision")
    Set parameters = BS_RangeParameters("E1")
    replacement(1, 1) = "must-not-be-written"
    parameters.Add "values", replacement
    parameters.Add "expectedRevision", CStr(result.Item("revision"))
    sheet.Range("E1").Formula = "=2+0"
    Set response = BS_Call(bridge, BS_Request("conflict", "excel.writeRange", sessionId, pageId, parameters))
    BS_ExpectError response, "CONFLICT"
    BS_Assert sheet.Range("E1").Formula = "=2+0", "Conflict changed the target."
    Set response = BS_Call(bridge, BS_Request("fresh", "excel.readRange", sessionId, pageId, BS_RangeParameters("E1")))
    Set result = BS_Result(response, "fresh revision")
    parameters.Item("expectedRevision") = CStr(result.Item("revision"))
    Set response = BS_Call(bridge, BS_Request("commit", "excel.writeRange", sessionId, pageId, parameters))
    Set result = BS_Result(response, "conditional write")
    BS_Assert CBool(result.Item("verified")), "Conditional write did not commit."

    ' Replay a used write ID with DIFFERENT data. Target must remain untouched.
    replacement(1, 1) = "must-not-be-written"
    Set parameters = BS_RangeParameters("A1")
    parameters.Add "values", replacement
    Set request = BS_Request("write-once", "excel.writeRange", sessionId, pageId, parameters)
    Set response = BS_Call(bridge, request)
    BS_ExpectError response, "DUPLICATE_REQUEST"
    BS_Assert CStr(sheet.Range("A1").Value2) = "=1+1", "Duplicate request mutated Excel."

    oldPageId = pageId
    bridge.BeginDocument
    Set request = BS_Request("stale-write", "excel.writeRange", sessionId, oldPageId, parameters)
    Set response = BS_Call(bridge, request)
    BS_ExpectError response, "STALE_SESSION"
    BS_Assert CStr(sheet.Range("A1").Value2) = "=1+1", "Stale page mutated Excel."
    Set response = BS_Call(bridge, BS_Request("new-hello", "app.info", "", "", JsonObject()))
    Set result = BS_Result(response, "new-page handshake")
    BS_Assert CStr(result.Item("sessionId")) = sessionId, "Page navigation unexpectedly replaced session."
    BS_Assert CStr(result.Item("pageId")) <> oldPageId, "Page identity did not rotate."

    bridge.Detach
    config.AllowWrite = False
    bridge.Initialize temporaryBook, config
    Set response = BS_Call(bridge, BS_Request("readonly-hello", "app.info", "", "", JsonObject()))
    Set result = BS_Result(response, "read-only handshake")
    sessionId = CStr(result.Item("sessionId")): pageId = CStr(result.Item("pageId"))
    Set capabilities = result.Item("capabilities")
    BS_Assert Not CBool(capabilities.Item("write")), "Read-only capability was not reported."
    Set response = BS_Call(bridge, BS_Request("denied-write", "excel.writeRange", sessionId, pageId, parameters))
    BS_ExpectError response, "WRITE_DISABLED"
    BS_Assert CStr(sheet.Range("A1").Value2) = "=1+1", "Read-only bridge mutated Excel."
    GoTo Cleanup
Failed:
    e = Err.Number: description = Err.Description
Cleanup:
    On Error Resume Next
    If Not bridge Is Nothing Then bridge.Detach
    Set bridge = Nothing
    If eventsCaptured Then Application.EnableEvents = False
    If alertsCaptured Then Application.DisplayAlerts = False
    Err.Clear
    If Not temporaryBook Is Nothing Then temporaryBook.Close SaveChanges:=False
    If Err.Number <> 0 Then cleanupError = " Temporary workbook could not be closed: " & Err.Description
    Set temporaryBook = Nothing
    If Not previousBook Is Nothing Then previousBook.Activate
    If alertsCaptured Then Application.DisplayAlerts = oldAlerts
    If eventsCaptured Then Application.EnableEvents = oldEvents
    On Error GoTo 0
    If e <> 0 Or Len(cleanupError) > 0 Then
        Debug.Print "FAIL: bridge self-check " & CStr(e) & ": " & description & cleanupError
        RN_CheckBridge = "FAIL bridge: " & description & cleanupError
    Else
        Debug.Print "PASS: bridge handshake, exact values/JSON read-back, duplicate ID, stale page, read-only capability."
        RN_CheckBridge = "PASS workbook / objects / access / revision / stale page"
    End If
End Function

Private Function BS_Request(ByVal id As String, ByVal method As String, _
                            ByVal sessionId As String, ByVal pageId As String, _
                            ByVal parameters As Object) As Object
    Dim request As Object
    Set request = JsonObject()
    request.Add "v", RN_PROTOCOL_VERSION
    request.Add "id", id: request.Add "method", method
    request.Add "params", parameters
    If Len(sessionId) > 0 Then request.Add "sessionId", sessionId
    If Len(pageId) > 0 Then request.Add "pageId", pageId
    Set BS_Request = request
End Function

Private Function BS_RangeParameters(ByVal address As String) As Object
    Dim result As Object
    Set result = JsonObject()
    result.Add "sheet", "BridgeTest": result.Add "address", address
    Set BS_RangeParameters = result
End Function

Private Function BS_Call(ByVal bridge As RN_Excel_Bridge, ByVal request As Object) As Object
    Set BS_Call = JsonParseRequest(bridge.Handle(JsonEncode(request)))
End Function

Private Function BS_Result(ByVal response As Object, ByVal operation As String) As Object
    Dim detail As Object
    If Not CBool(response.Item("ok")) Then
        Set detail = response.Item("error")
        Err.Raise vbObjectError + 3400, "RN_BridgeSelfCheck", operation & ": " & _
            CStr(detail.Item("code")) & ": " & CStr(detail.Item("message"))
    End If
    Set BS_Result = response.Item("result")
End Function

Private Sub BS_ExpectError(ByVal response As Object, ByVal code As String)
    Dim detail As Object
    BS_Assert Not CBool(response.Item("ok")), "Expected rejection: " & code
    Set detail = response.Item("error")
    BS_Assert CStr(detail.Item("code")) = code, "Unexpected rejection: " & CStr(detail.Item("code"))
End Sub

Private Sub BS_Assert(ByVal condition As Boolean, ByVal description As String)
    If Not condition Then Err.Raise vbObjectError + 3400, "RN_BridgeSelfCheck", description
End Sub
