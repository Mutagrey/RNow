VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RN_Excel_Bridge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements RN_Core_BridgePort

' Executed by the deferred host queue on Excel's UI thread, never COM Invoke.
' Every request is bound to one workbook, host session and page generation.
Private mBook As Excel.Workbook, mAnchor As Excel.Workbook
Private mBindings As RN_Excel_Resources
Private mLaunch As RN_HostConfig
Private mFilesRead As Boolean, mFilesWrite As Boolean, mChat As Boolean
Private mBusy As Boolean
Private mSessionId As String, mPageId As String
Private mAppId As String, mAppName As String, mAppRoot As String, mSourceKind As String
Private mProfileRoot As String
Private mAllowRead As Boolean, mAllowWrite As Boolean
Private mSeen As Object, mVbaGrants As Object

Friend Sub Initialize(ByVal book As Excel.Workbook, ByRef config As RN_HostConfig)
    If book Is Nothing Then Err.Raise 5, "RN_Excel_Bridge", "A workbook is required."
    Set mBook = book: Set mAnchor = book
    mLaunch = config
    mFilesRead = config.FilesRead: mFilesWrite = config.FilesWrite: mChat = config.ChatAccess
    mBusy = False
    mSessionId = RN_NewIdentity()
    mAppId = config.AppId: mAppName = config.AppName
    mAppRoot = config.ContentFolder: mSourceKind = config.SourceKind
    mProfileRoot = config.UserDataFolder
    mAllowRead = config.AllowRead: mAllowWrite = config.AllowWrite And config.AllowRead
    BeginDocument
End Sub

Public Sub BeginDocument()
    If mBusy Then Err.Raise 5, "RN_Excel_Bridge", "Cannot rotate the page during a request."
    mPageId = RN_NewIdentity()
    Set mSeen = JsonObject(): Set mVbaGrants = JsonObject()
    Set mBindings = New RN_Excel_Resources
    mBindings.Initialize mAnchor, mLaunch
    RN_DataReset mPageId
    RN_ChatClose
End Sub

Public Sub Detach()
    RN_DataReset ""
    RN_ChatClose
    Set mBindings = Nothing: Set mAnchor = Nothing
    Set mBook = Nothing
    Set mSeen = Nothing
    mSessionId = vbNullString: mPageId = vbNullString
End Sub

Public Function Handle(ByVal requestJson As String) As String
    Dim request As Object, parameters As Object, result As Object, command As Object
    Dim id As String, method As String, code As String, description As String, source As String
    Dim ownsBusy As Boolean, mutationDone As Boolean
    On Error GoTo Failed
    If mBusy Then BridgeFail "BUSY", "An Excel request is already running."
    mBusy = True: ownsBusy = True
    Set request = JsonParseRequest(requestJson)
    id = RequireString(request, "id", 128)
    method = RequireString(request, "method", 80)
    Set parameters = RequireObject(request, "params")
    If Not request.Exists("v") Then BridgeFail "PROTOCOL_MISMATCH", "Send protocol version v=1."
    If IsObject(request.Item("v")) Or IsArray(request.Item("v")) Then BridgeFail "PROTOCOL_MISMATCH", "Protocol version must be numeric."
    If VarType(request.Item("v")) = vbString Or VarType(request.Item("v")) = vbBoolean Or IsNull(request.Item("v")) Then BridgeFail "PROTOCOL_MISMATCH", "Protocol version must be numeric."
    If Not IsNumeric(request.Item("v")) Then BridgeFail "PROTOCOL_MISMATCH", "Protocol version must be numeric."
    If CDbl(request.Item("v")) <> RN_PROTOCOL_VERSION Then BridgeFail "PROTOCOL_MISMATCH", "Unsupported protocol version."
    If method <> "app.info" Then
        If RequireString(request, "sessionId", 64) <> mSessionId Or RequireString(request, "pageId", 64) <> mPageId Then
            BridgeFail "STALE_SESSION", "Reconnect after navigation; this request belongs to a different session/page."
        End If
    End If
    Set command = RN_FindCommand(method)
    If command Is Nothing Then BridgeFail "METHOD_NOT_FOUND", "Unknown method: " & method
    If mBindings Is Nothing Then BridgeFail "CLOSED", "Bridge closed."
    Set mBook = mAnchor
    ' Native authority is attached to each implementation. Descriptors are discovery metadata.
    Select Case CLng(command.Item("handler"))
        Case RN_CMD_SHEETS, RN_CMD_SELECTION, RN_CMD_READ, RN_CMD_SHEET_OBJECTS
            If Not mAllowRead Then BridgeFail "READ_DISABLED", "Excel read access was not granted."
            Set mBook = mBindings.BookFor(TargetBook(parameters), False)
        Case RN_CMD_WRITE, RN_CMD_CHECK_RANGE
            If Not mAllowWrite Then BridgeFail "WRITE_DISABLED", "Excel write access was not granted."
            Set mBook = mBindings.BookFor(TargetBook(parameters), True)
        Case RN_CMD_CHAT_STORE
            If Not mChat Or mSourceKind <> "bundled" Or mLaunch.EntryFile <> "plugins/studio/index.html" Then BridgeFail "ACCESS_DENIED", "Private chat store denied."
        Case RN_CMD_VBA_MODULES, RN_CMD_VBA_READ, RN_CMD_VBA_WRITE, RN_CMD_CHECK_VBA
            If Not mLaunch.VbaRead Or Not mAllowRead Or mLaunch.EntryFile <> "plugins/studio/index.html" Then BridgeFail "ACCESS_DENIED", "VBA access denied."
            If (method = "vba.write" Or method = "vba.checkWrite") And Not (mLaunch.VbaWrite And mAllowWrite) Then BridgeFail "WRITE_DISABLED", "VBA write denied."
            Set mBook = mBindings.BookFor(RequireString(parameters, "binding", 64), method = "vba.write" Or method = "vba.checkWrite")
            If mBook Is ThisWorkbook Or mBook.IsAddin Then BridgeFail "ACCESS_DENIED", "Choose a data workbook."
            If method <> "vba.modules" And Not mVbaGrants.Exists(parameters.Item("binding")) Then BridgeFail "ACCESS_DENIED", "Attach the VBA project first."
        Case RN_CMD_FILES, RN_CMD_OPEN_READ, RN_CMD_CLOSE_FILE
            If Not mFilesRead Then BridgeFail "READ_DISABLED", "File read denied."
        Case RN_CMD_OPEN_WRITE, RN_CMD_COMMIT, RN_CMD_MKDIR
            If Not mFilesWrite Then BridgeFail "WRITE_DISABLED", "File write denied."
        Case RN_CMD_CHAT_OPEN, RN_CMD_CHAT_ACTION, RN_CMD_CHAT_RESULT, RN_CMD_CHAT_CLOSE
            If Not mChat Then BridgeFail "ACCESS_DENIED", "Web chat access denied."
            If method <> "chat.open" Then RN_CheckChat RequireString(parameters, "chatId", 64)
        Case RN_CMD_ATTACH, RN_CMD_LIST, RN_CMD_DESCRIBE, RN_CMD_DETACH
            ' The binding checks its resource type and grant.
        Case RN_CMD_INFO, RN_CMD_COMMANDS
            ' Available for all local apps. AppInfo redacts the document without a read grant.
        Case Else
            BridgeFail "METHOD_NOT_FOUND", "Command handler is not implemented."
    End Select
    If mSeen.Exists(id) Then BridgeFail "DUPLICATE_REQUEST", "Request ID already processed. A mutation will not be replayed; read the range first."
    If mSeen.Count >= RN_MAX_REQUESTS_PER_PAGE Then BridgeFail "PAGE_LIMIT", "Per-page request limit reached. Save edits and reload the application."
    ' Mark BEFORE dispatch: a failure after an Excel write cannot be retried
    ' with the same ID. Keep IDs until page rotation; never evict just writes.
    mSeen.Add id, True
    Select Case CLng(command.Item("handler"))
        Case RN_CMD_ATTACH
            Set result = mBindings.Attach(RequireString(parameters, "kind", 16), RequireString(parameters, "access", 8), OptionalText(parameters, "name", 255))
        Case RN_CMD_DETACH
            mBindings.RemoveBinding RequireString(parameters, "binding", 64)
            Set result = JsonObject()
        Case RN_CMD_LIST: Set result = mBindings.Listing()
        Case RN_CMD_DESCRIBE: Set result = mBindings.Describe(RequireString(parameters, "binding", 64))
        Case RN_CMD_FILES: Set result = mBindings.ListFiles(RequireString(parameters, "binding", 64), OptionalText(parameters, "path", 220))
        Case RN_CMD_MKDIR
            RN_MakeDirectory mBindings.FilePath(RequireString(parameters, "binding", 64), RequireString(parameters, "path", 220), True, True)
            Set result = JsonObject()
        Case RN_CMD_OPEN_READ: Set result = RN_OpenLease(RequireString(parameters, "binding", 64), RequestPath(parameters, False), False, "", 0)
        Case RN_CMD_OPEN_WRITE
            Set result = RN_OpenLease(RequireString(parameters, "binding", 64), RequestPath(parameters, True), True, RequireString(parameters, "expectedRevision", 128), ByteSize(parameters))
        Case RN_CMD_COMMIT
            Set result = RN_FinishLease(RequireString(parameters, "lease", 64), True)
            mutationDone = True
        Case RN_CMD_CLOSE_FILE: Set result = RN_FinishLease(RequireString(parameters, "lease", 64), False)
        Case RN_CMD_CHAT_STORE: Set result = mBindings.HistoryBinding()
        Case RN_CMD_VBA_MODULES
            If Not mVbaGrants.Exists(parameters.Item("binding")) Then
                If MsgBox("Read VBA source in " & mBook.Name & "?", vbYesNo Or vbDefaultButton2, "RNow") <> vbYes Then BridgeFail "CANCELLED", "VBA access cancelled."
            End If
            Set result = RN_VbaModules(mBook)
            mVbaGrants.Item(parameters.Item("binding")) = True
        Case RN_CMD_VBA_READ
            Set result = RN_VbaRead(mBook, RequireString(parameters, "module", 31), SourceOffset(parameters, "offset"), OptionalText(parameters, "expectedRevision", 64))
        Case RN_CMD_CHECK_VBA, RN_CMD_VBA_WRITE
            If Not parameters.Exists("text") Then BridgeFail "INVALID_PARAMS", "Expected VBA source text."
            Set result = RN_VbaWrite(mBook, RequireString(parameters, "module", 31), OptionalText(parameters, "text", 131072), _
                RequireString(parameters, "expectedRevision", 64), SourceOffset(parameters, "start"), SourceOffset(parameters, "count"), method = "vba.checkWrite")
            mutationDone = (method = "vba.write")
        Case RN_CMD_CHAT_OPEN
            If parameters.Exists("url") Then
                Set result = RN_OpenChat(RequireString(parameters, "url", 2048))
            Else
                Set result = RN_OpenChat(RequireString(parameters, "origin", 240), 1)
            End If
        Case RN_CMD_CHAT_ACTION: Set result = RN_ChatAction(parameters)
        Case RN_CMD_CHAT_RESULT: Set result = RN_ChatResult(RequireString(parameters, "ticket", 64))
        Case RN_CMD_CHAT_CLOSE: RN_ChatClose: Set result = JsonObject()
        Case RN_CMD_INFO: Set result = AppInfo()
        Case RN_CMD_COMMANDS
            Set result = JsonObject()
            result.Add "commands", RN_PublicCommands()
        Case RN_CMD_SHEETS: Set result = SheetsInfo()
        Case RN_CMD_SHEET_OBJECTS: Set result = SheetObjects(RequireString(parameters, "sheet", 31))
        Case RN_CMD_SELECTION: Set result = SelectionInfo()
        Case RN_CMD_READ
            Set result = JsonRangeResult(ResolveRange(RequireString(parameters, "sheet", 31), _
                RequireString(parameters, "address", 40)))
        Case RN_CMD_CHECK_RANGE: Set result = WriteRange(parameters, True)
        Case RN_CMD_WRITE
            Set result = WriteRange(parameters)
            mutationDone = True
        Case Else: BridgeFail "METHOD_NOT_FOUND", "Command handler is not implemented."
    End Select
    Handle = JsonSuccess(id, result)
    RN_Log "RPC " & method & " OK"
    mBusy = False
    Exit Function
Failed:
    description = Err.Description: source = Err.Source
    If ownsBusy Then mBusy = False
    If Left$(source, 10) = "RN_BRIDGE:" Then
        code = Mid$(source, 11)
    ElseIf source = "RN_Core_Json.JsonParseRequest" Then
        code = "INVALID_JSON"
    ElseIf Left$(source, 12) = "RN_Core_Json" Then
        code = "INVALID_DATA"
    Else
        code = "EXCEL_ERROR"
    End If
    ' Never let response/receipt serialization turn a dispatched write into a
    ' supposedly harmless error. The caller must read back after uncertainty.
    If mutationDone Then
        If code = "INVALID_DATA" Or code = "EXCEL_ERROR" Then code = "WRITE_UNCERTAIN"
    End If
    On Error Resume Next
    RN_Log "RPC " & method & " " & code
    Handle = JsonFailure(id, code, description)
    If Len(Handle) = 0 Then
        Handle = "{""v"":1,""id"":"""",""ok"":false,""error"":{""code"":""JSON_ERROR"",""message"":""Cannot serialize response. If writing, read back before retrying.""}}"
    End If
End Function

Private Function OptionalText(ByVal fields As Object, ByVal key As String, ByVal limit As Long) As String
    If Not fields.Exists(key) Then Exit Function
    If VarType(fields.Item(key)) = vbString Then
        If Len(fields.Item(key)) = 0 Then Exit Function
    End If
    OptionalText = RequireString(fields, key, limit)
End Function

Private Function TargetBook(ByVal fields As Object) As String
    If fields.Exists("binding") Then TargetBook = RequireString(fields, "binding", 64) Else TargetBook = mBindings.DefaultId
End Function

Private Function RequestPath(ByVal fields As Object, ByVal writing As Boolean) As String
    RequestPath = mBindings.FilePath(RequireString(fields, "binding", 64), OptionalText(fields, "path", 220), writing)
End Function

Private Function SourceOffset(ByVal fields As Object, ByVal key As String) As Long
    Dim n As Double
    If Not fields.Exists(key) Then BridgeFail "INVALID_PARAMS", "Missing source offset: " & key
    Select Case VarType(fields.Item(key))
        Case vbByte, vbInteger, vbLong, vbDouble: n = fields.Item(key)
        Case Else: BridgeFail "INVALID_PARAMS", "Expected a numeric source offset."
    End Select
    If n < 0 Or n > 4194304 Or n <> Fix(n) Then BridgeFail "INVALID_PARAMS", "Invalid source offset."
    SourceOffset = CLng(n)
End Function

Private Function ByteSize(ByVal fields As Object) As Long
    Dim n As Double
    If Not fields.Exists("size") Then BridgeFail "INVALID_PARAMS", "Missing byte size."
    Select Case VarType(fields.Item("size"))
        Case vbByte, vbInteger, vbLong, vbDouble: n = fields.Item("size")
        Case Else: BridgeFail "INVALID_PARAMS", "Expected numeric byte size."
    End Select
    If n < 0 Or n > RN_FILE_LIMIT Or n <> Fix(n) Then BridgeFail "LIMIT_EXCEEDED", "Invalid byte size."
    ByteSize = CLng(n)
End Function

Private Function AppInfo() As Object
    Dim result As Object, limits As Object, capabilities As Object
    Set result = JsonObject(): Set limits = JsonObject(): Set capabilities = JsonObject()
    limits.Add "maxCells", RN_MAX_RANGE_CELLS
    limits.Add "maxMessageChars", RN_MAX_MESSAGE_CHARS
    limits.Add "maxPendingMessages", RN_MAX_PENDING_MESSAGES
    limits.Add "maxRequestsPerPage", RN_MAX_REQUESTS_PER_PAGE
    capabilities.Add "read", mAllowRead
    Dim openBook As Boolean
    openBook = AnchorOpen() And Len(mBindings.DefaultId) > 0
    If openBook And mAllowWrite Then capabilities.Add "write", Not mBook.ReadOnly Else capabilities.Add "write", False
    capabilities.Add "filesRead", mFilesRead: capabilities.Add "filesWrite", mFilesWrite
    capabilities.Add "vbaRead", mLaunch.VbaRead And mAllowRead
    capabilities.Add "vbaWrite", mLaunch.VbaWrite And mAllowWrite
    capabilities.Add "chat", mChat: capabilities.Add "chatDriverVersion", 2
    result.Add "binding", mBindings.DefaultId
    result.Add "configPath", mLaunch.SettingsFile
    capabilities.Add "formulas", False
    capabilities.Add "rangeRevision", True
    result.Add "name", "RNow"
    result.Add "version", RN_VERSION
    result.Add "protocolVersion", RN_PROTOCOL_VERSION
    result.Add "sessionId", mSessionId
    result.Add "pageId", mPageId
    result.Add "architecture", NV_Architecture()
    result.Add "hostMode", "modeless"
    result.Add "appId", mAppId
    result.Add "appName", mAppName
    result.Add "appRoot", mAppRoot
    result.Add "profileRoot", mProfileRoot
    result.Add "sourceKind", mSourceKind
    If mAllowRead And openBook Then
        result.Add "workbook", mBook.Name
        result.Add "activeSheet", ActiveSheetName()
        If mBook.Date1904 Then result.Add "dateSystem", "1904" Else result.Add "dateSystem", "1900"
    Else
        result.Add "workbook", ""
        result.Add "activeSheet", ""
    End If
    result.Add "limits", limits
    result.Add "capabilities", capabilities
    result.Add "commands", RN_PublicCommands()
    Set AppInfo = result
End Function

Private Function SheetsInfo() As Object
    Dim result As Object, item As Object, sheet As Excel.Worksheet, sheets As Collection
    Set result = JsonObject(): Set sheets = New Collection
    For Each sheet In mBook.Worksheets
        Set item = JsonObject()
        item.Add "name", sheet.Name
        item.Add "visible", (sheet.Visible = xlSheetVisible)
        item.Add "protected", sheet.ProtectContents
        sheets.Add item
    Next sheet
    result.Add "sheets", sheets
    Set SheetsInfo = result
End Function

Private Function SheetObjects(ByVal sheetName As String) As Object
    Dim sheet As Excel.Worksheet, table As Excel.ListObject, drawing As Excel.ChartObject
    Dim result As Object, item As Object, items As New Collection
    Set sheet = mBook.Worksheets(sheetName)
    If sheet.ListObjects.Count + sheet.ChartObjects.Count > 512 Then BridgeFail "LIMIT_EXCEEDED", "Too many objects on this sheet."
    For Each table In sheet.ListObjects
        Set item = JsonObject(): item.Add "kind", "table": item.Add "name", table.Name
        item.Add "address", table.Range.Address(False, False, xlA1)
        items.Add item
    Next table
    For Each drawing In sheet.ChartObjects
        Set item = JsonObject(): item.Add "kind", "chart": item.Add "name", drawing.Name
        item.Add "anchor", drawing.TopLeftCell.Address(False, False, xlA1)
        item.Add "chartType", CLng(drawing.Chart.ChartType)
        If drawing.Chart.HasTitle Then item.Add "title", drawing.Chart.ChartTitle.Text
        items.Add item
    Next drawing
    Set result = JsonObject(): result.Add "items", items: Set SheetObjects = result
End Function

Private Function SelectionInfo() As Object
    Dim result As Object, selected As Object, target As Excel.Range, owner As Excel.Workbook
    Set result = JsonObject()
    On Error GoTo Unavailable
    Set selected = Application.Selection
    If Not TypeOf selected Is Excel.Range Then GoTo Unavailable
    Set target = selected
    Set owner = target.Worksheet.Parent
    If Not owner Is mBook Then GoTo Unavailable
    If target.Areas.Count <> 1 Then GoTo Unavailable
    If CDbl(target.Rows.Count) * target.Columns.Count > RN_MAX_RANGE_CELLS Then GoTo Unavailable
    result.Add "available", True
    result.Add "sheet", target.Worksheet.Name
    result.Add "address", target.Address(False, False, xlA1)
    result.Add "rows", target.Rows.Count
    result.Add "columns", target.Columns.Count
    Set SelectionInfo = result
    Exit Function
Unavailable:
    Set result = JsonObject()
    result.Add "available", False
    result.Add "reason", "Select one bounded rectangular range in the bound workbook in Excel."
    Set SelectionInfo = result
End Function

Private Function WriteRange(ByVal parameters As Object, Optional ByVal checkOnly As Boolean = False) As Object
    Dim target As Excel.Range, cell As Excel.Range, rows As Object, result As Object
    Dim values As Variant, expected As Variant, spill As Variant, r As Long, c As Long, spillError As Long
    Dim dispatched As Boolean
    Dim oldEvents As Boolean, changedEvents As Boolean, code As Long, description As String, source As String
    On Error GoTo Failed
    If Not mAllowWrite Then BridgeFail "WRITE_DISABLED", "Writing is not granted for this app."
    Set target = ResolveRange(RequireString(parameters, "sheet", 31), RequireString(parameters, "address", 40))
    If mBook.ReadOnly Then BridgeFail "READ_ONLY", "The bound workbook is read-only."
    If target.Worksheet.ProtectContents Then BridgeFail "PROTECTED_SHEET", "Writing to a protected worksheet is disabled."
    If Not parameters.Exists("values") Then BridgeFail "INVALID_PARAMS", "Missing parameter: values."
    If Not IsObject(parameters.Item("values")) Then BridgeFail "INVALID_PARAMS", "Values must be a two-dimensional array."
    Set rows = parameters.Item("values")
    values = JsonMatrixValues(rows)
    If UBound(values, 1) <> target.Rows.Count Or UBound(values, 2) <> target.Columns.Count Then
        BridgeFail "INVALID_PARAMS", "Matrix dimensions must exactly match the target range."
    End If
    For Each cell In target.Cells
        If CBool(cell.MergeCells) Then BridgeFail "UNSUPPORTED_RANGE", "Merged cells cannot be written."
        If cell.HasArray Then BridgeFail "UNSUPPORTED_RANGE", "Array-formula cells cannot be written."
    Next cell
    ' Dynamic-array properties are absent in older Excel versions.
    On Error Resume Next
    Err.Clear
    spill = CallByName(target, "HasSpill", VbGet)
    spillError = Err.Number
    Err.Clear
    On Error GoTo Failed
    If spillError = 0 Then
        If IsNull(spill) Then BridgeFail "UNSUPPORTED_RANGE", "The target intersects a dynamic array."
        If CBool(spill) Then BridgeFail "UNSUPPORTED_RANGE", "Dynamic-array cells cannot be written."
    ElseIf spillError <> 438 And spillError <> 445 Then
        Err.Raise spillError, "RN_Excel_Bridge.WriteRange", "Cannot check dynamic-array membership."
    End If
    expected = values
    For r = 1 To UBound(values, 1)
        For c = 1 To UBound(values, 2)
            ' Excel consumes this text prefix. Formula-looking strings, leading
            ' zeros, long identifiers and a leading quote stay literal strings.
            If VarType(values(r, c)) = vbString Then values(r, c) = "'" & CStr(values(r, c))
        Next c
    Next r
    If parameters.Exists("expectedRevision") Then
        If StrComp(RequireString(parameters, "expectedRevision", 64), RN_CurrentRevision(target), vbBinaryCompare) <> 0 Then
            BridgeFail "CONFLICT", "The range changed after reading. Reload before writing."
        End If
    End If
    If checkOnly Then Set WriteRange = JsonObject(): Exit Function
    oldEvents = Application.EnableEvents
    Application.EnableEvents = False: changedEvents = True
    dispatched = True
    target.Value2 = values
    VerifyWrittenValues target, expected
    Application.EnableEvents = oldEvents: changedEvents = False
    Set result = JsonObject()
    result.Add "sheet", target.Worksheet.Name
    result.Add "address", target.Address(False, False, xlA1)
    result.Add "revision", RN_CurrentRevision(target)
    result.Add "writtenRows", target.Rows.Count
    result.Add "writtenColumns", target.Columns.Count
    result.Add "verified", True
    Set WriteRange = result
    Exit Function
Failed:
    code = Err.Number: description = Err.Description: source = Err.Source
    On Error Resume Next
    If changedEvents Then Application.EnableEvents = oldEvents
    On Error GoTo 0
    If dispatched Then
        If source <> "RN_BRIDGE:WRITE_VERIFICATION_FAILED" Then source = "RN_BRIDGE:WRITE_UNCERTAIN"
        description = description & " The write may have changed cells. Read the range before retrying."
    End If
    Err.Raise code, source, description
End Function

Private Sub VerifyWrittenValues(ByVal target As Excel.Range, ByRef expected As Variant)
    Dim actual As Variant, singleCell(1 To 1, 1 To 1) As Variant
    Dim r As Long, c As Long, value As Variant, wanted As Variant, same As Boolean, formulas As Variant
    If target.CountLarge = 1 Then
        singleCell(1, 1) = target.Value2
        actual = singleCell
    Else
        actual = target.Value2
    End If
    formulas = target.HasFormula
    If IsNull(formulas) Then BridgeFail "WRITE_VERIFICATION_FAILED", "The written range contains formulas."
    If CBool(formulas) Then BridgeFail "WRITE_VERIFICATION_FAILED", "The written range contains formulas."
    For r = 1 To UBound(expected, 1)
        For c = 1 To UBound(expected, 2)
            wanted = expected(r, c): value = actual(r, c): same = False
            If Not IsError(value) Then
                If IsEmpty(wanted) Or IsNull(wanted) Then
                    same = IsEmpty(value)
                ElseIf VarType(wanted) = vbString Then
                    If Len(CStr(wanted)) = 0 And IsEmpty(value) Then
                        same = True ' Excel normalizes an empty string to an empty cell.
                    ElseIf VarType(value) = vbString Then
                        same = (StrComp(CStr(wanted), CStr(value), vbBinaryCompare) = 0)
                    End If
                ElseIf VarType(wanted) = vbBoolean Then
                    If VarType(value) = vbBoolean Then same = (CBool(wanted) = CBool(value))
                ElseIf IsNumeric(wanted) Then
                    If IsNumeric(value) And VarType(value) <> vbString And VarType(value) <> vbBoolean Then
                        same = (CDbl(wanted) = CDbl(value))
                    End If
                End If
            End If
            If Not same Then BridgeFail "WRITE_VERIFICATION_FAILED", "Read-back differs at " & target.Cells(r, c).Address(False, False, xlA1) & "."
        Next c
    Next r
End Sub

Private Function AnchorOpen() As Boolean
    Dim book As Excel.Workbook
    For Each book In Application.Workbooks
        If book Is mAnchor Then AnchorOpen = True: Exit Function
    Next book
End Function

Private Function ActiveSheetName() As String
    If TypeOf mBook.ActiveSheet Is Excel.Worksheet Then
        ActiveSheetName = mBook.ActiveSheet.Name
    ElseIf mBook.Worksheets.Count > 0 Then
        ActiveSheetName = mBook.Worksheets(1).Name
    Else
        BridgeFail "NO_WORKSHEETS", "The bound workbook has no worksheets."
    End If
End Function

Private Function RequireString(ByVal fields As Object, ByVal key As String, ByVal maxLength As Long) As String
    If Not fields.Exists(key) Then BridgeFail "INVALID_PARAMS", "Missing string parameter: " & key
    If IsObject(fields.Item(key)) Or IsArray(fields.Item(key)) Then BridgeFail "INVALID_PARAMS", "Expected a string: " & key
    If VarType(fields.Item(key)) <> vbString Then BridgeFail "INVALID_PARAMS", "Expected a string: " & key
    RequireString = CStr(fields.Item(key))
    If Len(RequireString) = 0 Or Len(RequireString) > maxLength Then BridgeFail "INVALID_PARAMS", "Invalid string length: " & key
    If InStr(1, RequireString, vbNullChar, vbBinaryCompare) > 0 Then BridgeFail "INVALID_PARAMS", "NUL is not allowed in: " & key
End Function

Private Function RequireObject(ByVal fields As Object, ByVal key As String) As Object
    Dim candidate As Object
    If Not fields.Exists(key) Then BridgeFail "INVALID_PARAMS", "Missing object parameter: " & key
    If Not IsObject(fields.Item(key)) Then BridgeFail "INVALID_PARAMS", "Expected an object: " & key
    Set candidate = fields.Item(key)
    If candidate Is Nothing Then BridgeFail "INVALID_PARAMS", "Expected an object: " & key
    If TypeName(candidate) <> "Dictionary" Then BridgeFail "INVALID_PARAMS", "Expected a JSON object: " & key
    Set RequireObject = candidate
End Function

Private Function ResolveRange(ByVal sheetName As String, ByVal address As String) As Excel.Range
    Dim parts As Variant, r1 As Long, c1 As Long, r2 As Long, c2 As Long, sheet As Excel.Worksheet
    Dim candidate As Excel.Worksheet
    If Len(address) = 0 Or Len(address) > 40 Then BadAddress
    parts = Split(UCase$(address), ":")
    If UBound(parts) > 1 Then BadAddress
    ParseCell CStr(parts(0)), r1, c1
    r2 = r1: c2 = c1
    If UBound(parts) = 1 Then ParseCell CStr(parts(1)), r2, c2
    If r2 < r1 Or c2 < c1 Then BadAddress
    If CDbl(r2 - r1 + 1) * (c2 - c1 + 1) > RN_MAX_RANGE_CELLS Then BridgeFail "LIMIT_EXCEEDED", "The range exceeds the cell limit."
    For Each candidate In mBook.Worksheets
        If StrComp(candidate.Name, sheetName, vbTextCompare) = 0 Then
            Set sheet = candidate
            Exit For
        End If
    Next candidate
    If sheet Is Nothing Then BridgeFail "SHEET_NOT_FOUND", "Worksheet not found in the bound workbook: " & sheetName
    Set ResolveRange = sheet.Range(sheet.Cells(r1, c1), sheet.Cells(r2, c2))
End Function

Private Sub ParseCell(ByVal value As String, ByRef row As Long, ByRef column As Long)
    Dim pos As Long, start As Long, ch As String, digits As String
    pos = 1
    If Mid$(value, pos, 1) = "$" Then pos = pos + 1
    start = pos: column = 0
    Do While pos <= Len(value)
        ch = Mid$(value, pos, 1)
        If ch < "A" Or ch > "Z" Then Exit Do
        column = column * 26 + Asc(ch) - Asc("A") + 1
        pos = pos + 1
        If pos - start > 3 Then BadAddress
    Loop
    If pos = start Or column > 16384 Then BadAddress
    If Mid$(value, pos, 1) = "$" Then pos = pos + 1
    start = pos
    Do While pos <= Len(value)
        ch = Mid$(value, pos, 1)
        If ch < "0" Or ch > "9" Then BadAddress
        pos = pos + 1
    Loop
    digits = Mid$(value, start)
    If Len(digits) = 0 Or Len(digits) > 7 Then BadAddress
    If Left$(digits, 1) = "0" Then BadAddress
    row = CLng(digits)
    If row < 1 Or row > 1048576 Then BadAddress
End Sub

Private Sub BadAddress()
    BridgeFail "INVALID_ADDRESS", "Use one finite A1 rectangle, such as A1:C5. Names, external references, entire columns and unions are not supported."
End Sub

Private Sub BridgeFail(ByVal code As String, ByVal description As String)
    Err.Raise vbObjectError + 2400, "RN_BRIDGE:" & code, description
End Sub

Private Sub RN_Core_BridgePort_BeginDocument()
    BeginDocument
End Sub

Private Function RN_Core_BridgePort_Handle(ByVal requestJson As String) As String
    RN_Core_BridgePort_Handle = Handle(requestJson)
End Function

Private Sub RN_Core_BridgePort_Detach()
    Detach
End Sub
