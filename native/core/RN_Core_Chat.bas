Attribute VB_Name = "RN_Core_Chat"
Option Explicit

' An independent WebView, profile and window. The site has no host objects or message bridge.
Private mChatId As String, mStartUrl As String
Private mEpoch As Long, mState As String, mOrigin As String, mTicket As String, mAnswer As String
Private mHwnd As LongPtr, mEnv As LongPtr, mController As LongPtr, mCore As LongPtr, mCore4 As LongPtr
Private mTokens(NC_CHAT_NAV To NC_CHAT_FRAME) As Currency, mSubscribed(NC_CHAT_NAV To NC_CHAT_FRAME) As Boolean
Private mDriverVersion As Long
Private mDriver As String, mWidth As Long, mHeight As Long, mStarted As Double
Private mScriptPending As Boolean, mFailed As Boolean

Public Function RN_OpenChat(ByVal startUrl As String, Optional ByVal driverVersion As Long = 2) As Object
    Dim handler As LongPtr, result As Object, profile As String, hr As Long, code As Long, message As String
    Dim authority As String, parts As Variant, host As String, port As Long
    Dim origin As String, boundary As Long, symbol As Variant, pos As Long
    If Len(startUrl) > 2048 Or InStr(startUrl, "\") > 0 Then RN_ResourceError "INVALID_PARAMS", "Invalid chat URL."
    For pos = 1 To Len(startUrl)
        If (AscW(Mid$(startUrl, pos, 1)) And &HFFFF&) < 33 Then RN_ResourceError "INVALID_PARAMS", "Invalid URL character."
    Next pos
    boundary = Len(startUrl) + 1
    For Each symbol In Array("/", "?", "#")
        pos = InStr(InStr(startUrl, "://") + 3, startUrl, CStr(symbol))
        If pos > 0 And pos < boundary Then boundary = pos
    Next symbol
    origin = Left$(startUrl, boundary - 1)
    If Len(origin) > 240 Then RN_ResourceError "INVALID_PARAMS", "Chat origin is too long."
    Set result = JsonObject()
    If Left$(origin, 8) = "https://" Then
        authority = Mid$(origin, 9)
    ElseIf Left$(origin, 17) = "http://127.0.0.1:" Then
        authority = Mid$(origin, 8)
    Else
        RN_ResourceError "INVALID_PARAMS", "Use an HTTPS origin or an explicit loopback port."
    End If
    parts = Split(authority, ":"): host = parts(0)
    If Len(host) = 0 Or host Like "*[!a-z0-9.-]*" Or UBound(parts) > 1 Then RN_ResourceError "INVALID_PARAMS", "Invalid chat origin."
    If UBound(parts) = 1 Then
        If Len(parts(1)) = 0 Or Len(parts(1)) > 5 Or parts(1) Like "*[!0-9]*" Then RN_ResourceError "INVALID_PARAMS", "Invalid port."
        port = CLng(parts(1))
        If port < 1 Or port > 65535 Then RN_ResourceError "INVALID_PARAMS", "Invalid port."
    End If
    If Len(mState) > 0 And Not mFailed Then RN_ResourceError "BUSY", "Close the existing chat session first."
    If MsgBox("Allow RNow to operate the chat controls at " & origin & "?", vbYesNo Or vbDefaultButton2, "RNow") <> vbYes Then RN_ResourceError "CANCELLED", "Chat cancelled."
    RN_ChatClose
    On Error GoTo Failed
    mChatId = RN_NewIdentity(): mOrigin = origin: mStartUrl = startUrl: mState = "opening": mStarted = RN_Ticks()
    NextEpoch
    mDriverVersion = driverVersion
    Select Case driverVersion
        Case 2: mDriver = RN_ReadUtf8File(RN_JoinPath(RN_CONTENT_DIRECTORY(), "plugins\web-chat\site-driver.js"), 65536)
        Case 1: mDriver = RN_ReadUtf8File(RN_JoinPath(RN_CONTENT_DIRECTORY(), "plugins\web-chat\legacy-driver.js"), 65536)
        Case Else: RN_ResourceError "PROTOCOL_MISMATCH", "Unsupported chat driver."
    End Select
    profile = RN_JoinPath(RN_USER_DATA_DIRECTORY(), "chat-" & Left$(RN_TextHash(origin), 40))
    RN_EnsureFolder profile
    handler = NC_Create(NC_CHAT_ENV, mEpoch, WV_IID_HANDLER_ENV, True)
    hr = NV_CreateEnvironment(RN_BROWSER_EXECUTABLE_FOLDER(), profile, 0, handler)
    NV_Release handler
    NV_CheckHR hr, "Chat environment"
    result.Add "chatId", mChatId: result.Add "state", mState: Set RN_OpenChat = result
    Exit Function
Failed:
    code = Err.Number: message = Err.Description
    NV_Release handler: RN_ChatClose
    Err.Raise code, "RN_Core_Chat", message
End Function

Public Sub RN_CheckChat(ByVal id As String)
    If Len(mState) = 0 Or id <> mChatId Then RN_ResourceError "STALE_SESSION", "This chat session has closed."
End Sub

Private Sub NextEpoch()
    If mEpoch = 2147483647 Then mEpoch = 0
    mEpoch = mEpoch + 1
End Sub

Private Function ChatUrl(ByVal url As String) As Boolean
    ChatUrl = (url = mOrigin Or Left$(url, Len(mOrigin) + 1) = mOrigin & "/")
End Function

Public Sub RN_ChatCallback(ByVal kind As Long, ByVal generation As Long, ByVal arg1 As LongPtr, ByVal arg2 As LongPtr)
    Dim url As String
    On Error GoTo Failed
    If generation <> mEpoch Or Len(mState) = 0 Then Exit Sub
    Select Case kind
        Case NC_CHAT_ENV, NC_CHAT_CONTROLLER
            NV_CheckHR CLng(arg1), "Chat creation"
            If arg2 = 0 Then Err.Raise 91
            NV_AddRef arg2
            If kind = NC_CHAT_ENV Then mEnv = arg2 Else mController = arg2
        Case NC_CHAT_NAV
            url = RN_ComString(arg2, WV_NAV_START_ARGS_GET_URI, 8192)
            If Not ChatUrl(url) Then NV_CheckHR NV_Call(arg2, WV_NAV_START_ARGS_PUT_CANCEL, CLng(1)), "Chat origin"
        Case NC_CHAT_FRAME
            NV_CheckHR NV_Call(arg2, WV_NAV_START_ARGS_PUT_CANCEL, CLng(1)), "Chat frames"
        Case NC_CHAT_POPUP
            NV_CheckHR NV_Call(arg2, WV_NEW_WINDOW_ARGS_PUT_HANDLED, CLng(1)), "Chat popup"
        Case NC_CHAT_PERMISSION
            NV_CheckHR NV_Call(arg2, WV_PERMISSION_ARGS_PUT_STATE, CLng(WV_PERMISSION_DENY)), "Chat permission"
        Case NC_CHAT_DOWNLOAD
            NV_CheckHR NV_Call(arg2, WV_DOWNLOAD_ARGS_PUT_CANCEL, CLng(1)), "Chat download"
        Case NC_CHAT_SCRIPT
            mScriptPending = False
            If CLng(arg1) < 0 Or arg2 = 0 Then GoTo Failed
            mAnswer = NV_ReadUtf16(arg2, 786432)
    End Select
    Exit Sub
Failed:
    On Error Resume Next
    If kind = NC_CHAT_NAV Or kind = NC_CHAT_FRAME Then NV_Call arg2, WV_NAV_START_ARGS_PUT_CANCEL, CLng(1)
    If kind = NC_CHAT_POPUP Then NV_Call arg2, WV_NEW_WINDOW_ARGS_PUT_HANDLED, CLng(1)
    If kind = NC_CHAT_PERMISSION Then NV_Call arg2, WV_PERMISSION_ARGS_PUT_STATE, CLng(WV_PERMISSION_DENY)
    If kind = NC_CHAT_DOWNLOAD Then NV_Call arg2, WV_DOWNLOAD_ARGS_PUT_CANCEL, CLng(1)
    mFailed = True
End Sub

Public Sub RN_ChatTick(ByVal owner As LongPtr)
    Dim handler As LongPtr, settings As LongPtr, rect As NW_RECT, hr As Long, url As String
    If Len(mState) = 0 Then Exit Sub
    On Error GoTo Failed
    If mFailed Or (mState <> "ready" And RN_ElapsedMs(mStarted) > 45000#) Then GoTo Failed
    If mHwnd <> 0 Then
        If Not NW_ChatIsOpen(mHwnd) Then RN_ChatClose: Exit Sub
    End If
    If mEnv <> 0 And mHwnd = 0 Then
        mHwnd = NW_CreateChat(owner)
        If mHwnd = 0 Then Err.Raise 5
        handler = NC_Create(NC_CHAT_CONTROLLER, mEpoch, WV_IID_HANDLER_CONTROLLER, True)
        hr = NV_Call(mEnv, WV_ENV_CREATE_CONTROLLER, CLngPtr(mHwnd), CLngPtr(handler))
        NV_Release handler: NV_CheckHR hr, "Chat controller"
    End If
    If mController <> 0 And mCore = 0 Then
        NV_CheckHR NV_Call(mController, WV_CONTROLLER_GET_CORE, CLngPtr(VarPtr(mCore))), "Chat view"
        mCore4 = NV_QueryInterface(mCore, WV_IID_CORE4)
        NV_CheckHR NV_Call(mCore, WV_CORE_GET_SETTINGS, CLngPtr(VarPtr(settings))), "Chat settings"
        NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_HOST_OBJECTS, CLng(0)), "Disable host objects"
        NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_WEB_MESSAGE_ENABLED, CLng(0)), "Disable messaging"
        NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_DEVTOOLS, CLng(0)), "Disable tools"
        NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_DEFAULT_DIALOGS, CLng(0)), "Disable dialogs"
        NV_Release settings
        Listen NC_CHAT_NAV, mCore, WV_CORE_ADD_NAV_START, WV_IID_HANDLER_NAV_START
        Listen NC_CHAT_FRAME, mCore, WV_CORE_ADD_FRAME_NAV_START, WV_IID_HANDLER_NAV_START
        Listen NC_CHAT_POPUP, mCore, WV_CORE_ADD_NEW_WINDOW, WV_IID_HANDLER_NEW_WINDOW
        Listen NC_CHAT_PERMISSION, mCore, WV_CORE_ADD_PERMISSION, WV_IID_HANDLER_PERMISSION
        Listen NC_CHAT_DOWNLOAD, mCore4, WV_CORE4_ADD_DOWNLOAD, WV_IID_HANDLER_DOWNLOAD
        url = mStartUrl
        NV_CheckHR NV_Call(mCore, WV_CORE_NAVIGATE, CLngPtr(StrPtr(url))), "Navigate chat"
        NV_CheckHR NV_Call(mController, WV_CONTROLLER_PUT_IS_VISIBLE, CLng(1)), "Show chat"
        mState = "ready"
    End If
    If mController <> 0 Then
        NW_ClientRect mHwnd, rect
        If rect.Right <> mWidth Or rect.Bottom <> mHeight Then
            NV_SetControllerBounds mController, rect
            mWidth = rect.Right: mHeight = rect.Bottom
        End If
    End If
    Exit Sub
Failed:
    NV_Release settings: NV_Release handler
    RN_ChatClose
End Sub

Private Sub Listen(ByVal kind As Long, ByVal instance As LongPtr, ByVal slot As Long, ByVal iid As String)
    Dim handler As LongPtr, hr As Long
    handler = NC_Create(kind, mEpoch, iid)
    hr = NV_Call(instance, slot, CLngPtr(handler), CLngPtr(VarPtr(mTokens(kind))))
    NV_Release handler: NV_CheckHR hr, "Subscribe chat"
    mSubscribed(kind) = True
End Sub

Private Sub Forget(ByVal kind As Long, ByVal instance As LongPtr, ByVal slot As Long)
    If mSubscribed(kind) And instance <> 0 Then NV_RemoveEvent instance, slot, mTokens(kind)
    mSubscribed(kind) = False
End Sub

Public Sub RN_ChatClose()
    On Error Resume Next
    If Len(mState) = 0 Then Exit Sub
    NextEpoch
    Forget NC_CHAT_NAV, mCore, WV_CORE_REMOVE_NAV_START
    Forget NC_CHAT_FRAME, mCore, WV_CORE_REMOVE_FRAME_NAV_START
    Forget NC_CHAT_POPUP, mCore, WV_CORE_REMOVE_NEW_WINDOW
    Forget NC_CHAT_PERMISSION, mCore, WV_CORE_REMOVE_PERMISSION
    Forget NC_CHAT_DOWNLOAD, mCore4, WV_CORE4_REMOVE_DOWNLOAD
    If mController <> 0 Then NV_Call mController, WV_CONTROLLER_CLOSE
    NV_Release mCore4: NV_Release mCore: NV_Release mController: NV_Release mEnv
    If NW_ChatIsOpen(mHwnd) Then NW_Destroy mHwnd
    mChatId = "": mHwnd = 0: mState = "": mTicket = "": mAnswer = "": mOrigin = "": mStartUrl = "": mDriver = ""
    mFailed = False: mScriptPending = False: mWidth = 0: mHeight = 0
End Sub

Public Function RN_ChatAction(ByVal params As Object) As Object
    Dim action As String, value As String, request As Object, script As String, result As Object
    Dim handler As LongPtr, hr As Long, key As Variant
    If Len(mState) = 0 Then RN_ResourceError "CLOSED", "Chat window closed."
    If mState <> "ready" Or mCore = 0 Then RN_ResourceError "NOT_READY", "Chat is opening."
    If Len(mTicket) > 0 Then RN_ResourceError "BUSY", "Collect the previous chat reply first."
    If Not ChatUrl(RN_ComString(mCore, WV_CORE_GET_SOURCE, 8192)) Then RN_ResourceError "NOT_READY", "Waiting for chat origin."
    If Not params.Exists("action") Then RN_ResourceError "INVALID_PARAMS", "Missing chat action."
    action = params.Item("action")
    If mDriverVersion = 1 Then
        Select Case action
            Case "snapshot", "new", "select", "model", "send", "stop"
            Case Else: RN_ResourceError "INVALID_PARAMS", "Unknown legacy chat action."
        End Select
    Else
      Select Case action
        Case "state", "profile", "pick", "picked", "begin", "part", "submit", "capture", "read", "cancelPick"
        Case "new", "select", "model", "stop", "edit", "upload"
        Case Else: RN_ResourceError "INVALID_PARAMS", "Unknown chat action."
      End Select
    End If
    Set request = JsonObject(): request.Add "action", action: request.Add "origin", mOrigin
    For Each key In Array("value", "session")
        value = ""
        If params.Exists(key) Then
            If VarType(params.Item(key)) <> vbString Then RN_ResourceError "INVALID_PARAMS", "Expected chat text."
            value = params.Item(key)
            If mDriverVersion = 1 And Len(value) > 8000 Then RN_ResourceError "LIMIT_EXCEEDED", "Legacy chat argument too long."
            If Len(value) > 131072 Then RN_ResourceError "LIMIT_EXCEEDED", "Chat argument too long."
        End If
        request.Add key, value
    Next key
    script = "(" & mDriver & ")(" & JsonEncode(request) & ")"
    mTicket = RN_NewIdentity(): mAnswer = "": mScriptPending = True
    handler = NC_Create(NC_CHAT_SCRIPT, mEpoch, WV_IID_HANDLER_SCRIPT, True)
    hr = NV_Call(mCore, WV_CORE_EXECUTE_SCRIPT, CLngPtr(StrPtr(script)), CLngPtr(handler))
    NV_Release handler
    If hr < 0 Then mScriptPending = False
    NV_CheckHR hr, "Chat action"
    Set result = JsonObject(): result.Add "ticket", mTicket: Set RN_ChatAction = result
End Function

Public Function RN_ChatResult(ByVal ticket As String) As Object
    Dim result As Object, payload As Object
    If ticket <> mTicket Or Len(mState) = 0 Then RN_ResourceError "STALE_SESSION", "Chat ticket expired."
    Set result = JsonObject(): result.Add "pending", mScriptPending
    If Not mScriptPending Then
        Set payload = JsonParseRequest(mAnswer)
        result.Add "value", payload: mAnswer = "": mTicket = ""
    End If
    Set RN_ChatResult = result
End Function
