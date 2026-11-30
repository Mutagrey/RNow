Attribute VB_Name = "RN_Core_Host"
Option Explicit
Option Private Module

' All session state belongs to the adapter's calling UI/STA thread.
' No Excel automation, JSON dispatch, UI, or wait loop runs inside COM Invoke.
Private mRunning As Boolean
Private mGeneration As Long
Private mTicking As Boolean
Private mThread As Long
Private mWindow As LongPtr
Private mComInitialized As Boolean

Private mEnvironment As LongPtr
Private mController As LongPtr
Private mCore As LongPtr
Private mCore3 As LongPtr
Private mCore4 As LongPtr
Private mEnvPending As Boolean
Private mControllerPending As Boolean
Private mConfigured As Boolean
Private mReady As Boolean
Private mOpened As Boolean
Private mCompleted As Long
Private mBoundsDirty As Boolean
Private mFocusPending As Boolean
Private mCloseRequested As Boolean
Private mClosing As Boolean
Private mFailure As String
Private mPhase As String
Private mStarted As Double
Private mWaitNotice As Boolean
Private mWindowCleanupNotice As Boolean
Private mDocumentGeneration As Long
Private mBridgeGeneration As Long
Private mNavigationId As Currency ' Raw UINT64 bits, not a Currency amount.
Private mHasNavigationId As Boolean
Private mWaitingCallbacks As Long

Private mConfig As RN_HostConfig
Private mBridge As RN_Core_BridgePort
Private mQueue As Collection
Private mQueuedChars As Long
Private mDropped As Long
Private mReportedDropped As Long
Private mEventTokens(1 To NC_RESOURCE) As Currency
Private mSubscribed(1 To NC_RESOURCE) As Boolean

Public Function HostIsRunning() As Boolean
    HostIsRunning = mRunning
End Function

Public Function HostPageReady() As Boolean
    HostPageReady = mRunning And mReady And Not mCloseRequested
End Function

Public Function HostCompletedCount() As Long
    HostCompletedCount = mCompleted
End Function

Public Sub HostStart(ByRef config As RN_HostConfig, ByVal ownerWindow As LongPtr, ByVal bridge As RN_Core_BridgePort)
    Dim i As Long, result As Long
    If mRunning Then Exit Sub
    If bridge Is Nothing Or ownerWindow = 0 Then Err.Raise 5, "HostStart", "An adapter and owner window are required."
    NV_RequireVba7
    If NC_LiveCount() <> 0 Then Err.Raise 5, "HostStart", "Outstanding native callbacks from an earlier session."
    mRunning = True
    mOpened = False
    mThread = NV_GetCurrentThreadId()
    If mGeneration = 2147483647 Then mGeneration = 0
    mGeneration = mGeneration + 1
    mFailure = vbNullString: mPhase = "COM initialization"
    mCloseRequested = False: mClosing = False: mReady = False
    mConfigured = False: mEnvPending = False: mControllerPending = False
    mBoundsDirty = True: mFocusPending = True: mWaitNotice = False
    mWindowCleanupNotice = False: mDocumentGeneration = 0: mBridgeGeneration = -1
    mNavigationId = 0: mHasNavigationId = False: mWaitingCallbacks = -1
    mDropped = 0: mReportedDropped = 0: mQueuedChars = 0
    For i = 1 To 11
        mEventTokens(i) = 0: mSubscribed(i) = False
    Next i
    On Error GoTo Failed
    mConfig.ContentFolder = config.ContentFolder
    mConfig.UserDataFolder = config.UserDataFolder
    mConfig.BrowserFolder = config.BrowserFolder
    mConfig.EntryFile = config.EntryFile
    mConfig.HostName = config.HostName: mConfig.Origin = config.Origin
    Set mQueue = New Collection
    Set mBridge = bridge

    result = NV_CoInitializeEx(0, 2)
    NV_CheckHR result, "CoInitializeEx(STA)"
    mComInitialized = True ' S_OK and S_FALSE each require CoUninitialize.
    mPhase = "native loader"
    NV_LoadLoader config.LoaderPath
    RN_Log "Native session " & CStr(mGeneration) & "; " & NV_Architecture()
    RN_Log "Runtime " & NV_GetRuntimeVersion(config.BrowserFolder)
    mPhase = "native window"
    mWindow = NW_Create(ownerWindow, mGeneration)
    NW_Show mWindow
    mStarted = RN_Ticks()
    BeginEnvironment

    Exit Sub
Failed:
    HostCallbackFailure mPhase, Err.Number, Err.Description
    ' The adapter armed its scheduler before starting. Return to the Office STA.
End Sub

Public Sub HostTick()
    Dim n As Long, started As Double, finalError As String
    If Not mRunning Or mTicking Then Exit Sub
    mTicking = True
    On Error GoTo Failed
    started = RN_Ticks()
    RN_ExpireLeases
    RN_ChatTick mWindow
    For n = 1 To 8
        HostStep
        If mClosing Or Not mReady Then Exit For
        If mQueue.Count = 0 Or RN_ElapsedMs(started) >= 20 Then Exit For
    Next n
    If mClosing And mWindow = 0 And Not NW_ClassIsRegistered() And NC_LiveCount() = 0 Then
        If mEnvironment = 0 And mController = 0 And mCore = 0 Then
            NC_Shutdown
            If Not mBridge Is Nothing Then mBridge.Detach
            Set mBridge = Nothing
            Set mQueue = Nothing
            If mComInitialized Then NV_CoUninitialize
            mComInitialized = False
            mRunning = False
            If mOpened And Len(mFailure) = 0 Then mCompleted = mCompleted + 1
            finalError = mFailure
        End If
    End If
Done:
    mTicking = False
    On Error GoTo 0
    If Len(finalError) > 0 Then Err.Raise vbObjectError + 3100, "RNow WebView2", finalError
    Exit Sub
Failed:
    HostCallbackFailure mPhase, Err.Number, Err.Description
    Resume Done
End Sub

Public Sub HostDrainForUnload()
    ' Used ONLY when deferred cleanup is impossible (add-in unload or scheduler failure).
    Dim timer As LongPtr, quitSeen As Boolean, quitCode As Long
    Dim code As Long, description As String
    HostRequestClose
    HostTick
    If Not mRunning Then Exit Sub
    On Error GoTo Failed
    timer = NW_StartCleanupTimer()
    Do While mRunning
        NW_DispatchOne quitSeen, quitCode
        HostTick
    Loop
Cleanup:
    NW_StopCleanupTimer timer
    If quitSeen Then NW_RestoreQuit quitCode
    On Error GoTo 0
    If code <> 0 Then Err.Raise code, "RNow cleanup", description
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    Resume Cleanup
End Sub

Public Sub HostRequestClose()
    On Error Resume Next
    If mRunning Then mCloseRequested = True
End Sub

Public Sub HostWindowDestroyed(ByVal hwnd As LongPtr)
    On Error Resume Next
    If hwnd = mWindow Then
        mWindow = 0
        mCloseRequested = True
    End If
End Sub

Public Sub HostWindowChanged()
    On Error Resume Next
    mBoundsDirty = True
End Sub

Public Sub HostFocusRequested()
    On Error Resume Next
    mFocusPending = True
End Sub

Public Sub HostCallbackFailure(ByVal operation As String, ByVal code As Long, ByVal description As String)
    On Error Resume Next
    If Len(mFailure) = 0 Then mFailure = operation & ": " & CStr(code) & ": " & description
    mCloseRequested = True
End Sub

Public Function HostCallback(ByVal kind As Long, ByVal generation As Long, ByVal arg1 As LongPtr, ByVal arg2 As LongPtr) As Long
    Dim hr As Long, success As Long, status As Long
    Dim source As String, body As String
    Dim navigationId As Currency
    On Error GoTo Failed
    If Not mRunning Then Exit Function
    If NV_GetCurrentThreadId() <> mThread Then
        HostCallback = &H8001010E ' RPC_E_WRONG_THREAD
        Exit Function
    End If

    If kind >= NC_CHAT_ENV Then
        RN_ChatCallback kind, generation, arg1, arg2
        Exit Function
    End If
    If generation <> mGeneration Then Exit Function
    Select Case kind
        Case NC_RESOURCE
            RN_DataRequest mEnvironment, arg2, mConfig.Origin, (mReady And Not mCloseRequested And mBridgeGeneration = mDocumentGeneration And HostAllowedUrl(RN_ComString(mCore, WV_CORE_GET_SOURCE, 32768)))
        Case NC_ENV
            mEnvPending = False
            hr = CLng(arg1)
            If hr < 0 And mCloseRequested Then Exit Function
            NV_CheckHR hr, "CreateCoreWebView2Environment completion"
            If arg2 = 0 Then Err.Raise 91, , "Environment completion returned NULL."
            If mEnvironment <> 0 Then Err.Raise 5, , "Duplicate environment completion."
            NV_AddRef arg2
            mEnvironment = arg2
            mStarted = RN_Ticks()

        Case NC_CONTROLLER
            mControllerPending = False
            hr = CLng(arg1)
            If hr < 0 And mCloseRequested Then Exit Function
            NV_CheckHR hr, "CreateCoreWebView2Controller completion"
            If arg2 = 0 Then Err.Raise 91, , "Controller completion returned NULL."
            If mController <> 0 Then Err.Raise 5, , "Duplicate controller completion."
            NV_AddRef arg2
            mController = arg2
            mStarted = RN_Ticks()

        Case NC_NAVSTART
            source = RN_ComString(arg2, WV_NAV_START_ARGS_GET_URI, 32768)
            If mCloseRequested Or Not HostAllowedUrl(source) Then
                NV_CheckHR NV_Call(arg2, WV_NAV_START_ARGS_PUT_CANCEL, CLng(1)), "Cancel navigation"
            Else
                NV_CheckHR NV_Call(arg2, WV_NAV_START_ARGS_GET_ID, CLngPtr(VarPtr(navigationId))), "Navigation start ID"
                mNavigationId = navigationId
                mHasNavigationId = True
                ' Old-document replies must never be delivered to a new page.
                Set mQueue = New Collection
                mQueuedChars = 0
                mReady = False
                mStarted = RN_Ticks()
                mPhase = "loading local app"
                If mDocumentGeneration = 2147483647 Then mDocumentGeneration = 0
                mDocumentGeneration = mDocumentGeneration + 1
            End If

        Case NC_FRAMENAV
            source = RN_ComString(arg2, WV_NAV_START_ARGS_GET_URI, 32768)
            If source = "about:srcdoc" Or source = "about:blank" Then Exit Function
            NV_CheckHR NV_Call(arg2, WV_NAV_START_ARGS_PUT_CANCEL, CLng(1)), "Cancel frame navigation"

        Case NC_NEWWINDOW
            NV_CheckHR NV_Call(arg2, WV_NEW_WINDOW_ARGS_PUT_HANDLED, CLng(1)), "Handle new window"

        Case NC_PERMISSION
            NV_CheckHR NV_Call(arg2, WV_PERMISSION_ARGS_PUT_STATE, CLng(WV_PERMISSION_DENY)), "Deny permission"

        Case NC_DOWNLOAD
            NV_CheckHR NV_Call(arg2, WV_DOWNLOAD_ARGS_PUT_CANCEL, CLng(1)), "Cancel download"
            NV_CheckHR NV_Call(arg2, WV_DOWNLOAD_ARGS_PUT_HANDLED, CLng(1)), "Handle download"

        Case NC_WEBMESSAGE
            If mCloseRequested Then Exit Function
            source = RN_ComString(arg2, WV_WEB_MESSAGE_ARGS_GET_SOURCE, 32768)
            If Not HostAllowedUrl(source) Then Exit Function
            body = RN_ComString(arg2, WV_WEB_MESSAGE_ARGS_GET_JSON, RN_MAX_MESSAGE_CHARS)
            If mQueue.Count >= RN_MAX_PENDING_MESSAGES Or Len(body) > RN_MAX_QUEUED_CHARS - mQueuedChars Then
                If mDropped < 2147483647 Then mDropped = mDropped + 1
                Exit Function
            End If
            mQueue.Add body
            mQueuedChars = mQueuedChars + Len(body)

        Case NC_NAVCOMPLETE
            If mCloseRequested Then Exit Function
            NV_CheckHR NV_Call(arg2, WV_NAV_COMPLETE_ARGS_GET_ID, CLngPtr(VarPtr(navigationId))), "Navigation completion ID"
            ' Start(A), Start(B), Complete(A) is a documented event order.
            ' A stale or deliberately blocked navigation cannot ready B.
            If Not mHasNavigationId Then Exit Function
            If navigationId <> mNavigationId Then Exit Function
            NV_CheckHR NV_Call(arg2, WV_NAV_COMPLETE_ARGS_GET_SUCCESS, CLngPtr(VarPtr(success))), "Navigation success"
            If success <> 0 Then
                mReady = True
                mOpened = True
                mFocusPending = True
            Else
                NV_CheckHR NV_Call(arg2, WV_NAV_COMPLETE_ARGS_GET_ERROR_STATUS, CLngPtr(VarPtr(status))), "Navigation error"
                ' OPERATION_CANCELED=14 includes navigations we intentionally block.
                If status <> 14 And Not mReady Then Err.Raise vbObjectError + 3101, , "Initial page failed; WebErrorStatus=" & CStr(status)
            End If

        Case NC_PROCESSFAILED
            If mCloseRequested Then Exit Function
            NV_CheckHR NV_Call(arg2, WV_PROCESS_FAILED_ARGS_GET_KIND, CLngPtr(VarPtr(status))), "Process failure kind"
            Err.Raise vbObjectError + 3102, , "WebView2 process failed; kind=" & CStr(status) & ". Close and reopen the app."

        Case NC_CLOSE
            mCloseRequested = True
    End Select
    Exit Function

Failed:
    hr = Err.Number: source = Err.Description
    On Error Resume Next
    ' Fail closed for the actions that require an immediate event decision.
    If arg2 <> 0 Then
        Select Case kind
            Case NC_NAVSTART, NC_FRAMENAV: NV_Call arg2, WV_NAV_START_ARGS_PUT_CANCEL, CLng(1)
            Case NC_NEWWINDOW: NV_Call arg2, WV_NEW_WINDOW_ARGS_PUT_HANDLED, CLng(1)
            Case NC_PERMISSION: NV_Call arg2, WV_PERMISSION_ARGS_PUT_STATE, CLng(WV_PERMISSION_DENY)
            Case NC_DOWNLOAD: NV_Call arg2, WV_DOWNLOAD_ARGS_PUT_CANCEL, CLng(1)
        End Select
    End If
    HostCallbackFailure "WebView2 callback " & CStr(kind), hr, source
    ' S_OK acknowledges delivery; the host schedules its own error/close path.
    HostCallback = 0
End Function

Public Function HostAllowedUrl(ByVal url As String) As Boolean
    ' Only the selected entry document is privileged. Queries/hash routes may
    ' change, but another HTML file in the mapped directory is not a bridge UI.
    Dim endAt As Long, part As Long, expected As String
    expected = mConfig.Origin & "/" & mConfig.EntryFile
    endAt = Len(url) + 1
    part = InStr(1, url, "?", vbBinaryCompare)
    If part > 0 And part < endAt Then endAt = part
    part = InStr(1, url, "#", vbBinaryCompare)
    If part > 0 And part < endAt Then endAt = part
    HostAllowedUrl = (StrComp(Left$(url, endAt - 1), expected, vbBinaryCompare) = 0)
End Function

Private Sub HostStep()
    Dim request As String, response As String
    Dim documentGeneration As Long
    If mCloseRequested Then
        ShutdownStep
        Exit Sub
    End If
    If Len(NC_LastCallbackError()) > 0 Then
        HostCallbackFailure "Native callback boundary", NV_E_FAIL, NC_LastCallbackError()
        ShutdownStep
        Exit Sub
    End If
    If mEnvironment <> 0 And mController = 0 And Not mControllerPending Then BeginController
    If mController <> 0 And Not mConfigured Then ConfigureController
    If Not mReady Then
        If RN_ElapsedMs(mStarted) >= CDbl(RN_INITIALIZATION_TIMEOUT_SECONDS) * 1000# Then
            HostCallbackFailure mPhase, vbObjectError + 3103, "Initialization timed out; waiting for native callbacks."
            ShutdownStep
            Exit Sub
        End If
    End If
    If mController <> 0 And mBoundsDirty Then UpdateBounds
    If mController <> 0 And mReady And mFocusPending Then
        mFocusPending = False
        If NW_IsForeground(mWindow) Then NV_CheckHR NV_Call(mController, WV_CONTROLLER_MOVE_FOCUS, CLng(WV_MOVE_FOCUS_PROGRAMMATIC)), "MoveFocus"
    End If
    If mDropped <> mReportedDropped Then
        RN_Log "RPC queue full; dropped requests=" & CStr(mDropped)
        mReportedDropped = mDropped
    End If
    If mReady And mQueue.Count > 0 Then
        If mBridgeGeneration <> mDocumentGeneration Then
            mBridge.BeginDocument
            mBridgeGeneration = mDocumentGeneration
        End If
        mPhase = "JSON request"
        request = CStr(mQueue(1))
        mQueue.Remove 1
        mQueuedChars = mQueuedChars - Len(request)
        documentGeneration = mDocumentGeneration
        If Not HostAllowedUrl(RN_ComString(mCore, WV_CORE_GET_SOURCE, 32768)) Then Exit Sub
        response = mBridge.Handle(request)
        If Not mCloseRequested And documentGeneration = mDocumentGeneration Then
            If Not HostAllowedUrl(RN_ComString(mCore, WV_CORE_GET_SOURCE, 32768)) Then Exit Sub
            NV_CheckHR NV_Call(mCore, WV_CORE_POST_JSON, CLngPtr(StrPtr(response))), "PostWebMessageAsJson"
        End If
    End If
End Sub

Private Sub BeginEnvironment()
    Dim handler As LongPtr, hr As Long, code As Long, description As String
    mPhase = "creating environment"
    On Error GoTo Failed
    handler = NC_Create(NC_ENV, mGeneration, WV_IID_HANDLER_ENV, True)
    mEnvPending = True
    hr = NV_CreateEnvironment(mConfig.BrowserFolder, mConfig.UserDataFolder, 0, handler)
    NV_Release handler
    If hr < 0 Then mEnvPending = False
    NV_CheckHR hr, "CreateCoreWebView2EnvironmentWithOptions"
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    mEnvPending = False
    NV_Release handler
    Err.Raise code, "BeginEnvironment", description
End Sub

Private Sub BeginController()
    Dim handler As LongPtr, hr As Long, code As Long, description As String
    mPhase = "creating controller"
    mStarted = RN_Ticks()
    On Error GoTo Failed
    handler = NC_Create(NC_CONTROLLER, mGeneration, WV_IID_HANDLER_CONTROLLER, True)
    mControllerPending = True
    hr = NV_Call(mEnvironment, WV_ENV_CREATE_CONTROLLER, CLngPtr(mWindow), CLngPtr(handler))
    NV_Release handler
    If hr < 0 Then mControllerPending = False
    NV_CheckHR hr, "CreateCoreWebView2Controller"
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    mControllerPending = False
    NV_Release handler
    Err.Raise code, "BeginController", description
End Sub

Private Sub ConfigureController()
    Dim settings As LongPtr, hostName As String, url As String
    Dim code As Long, description As String
    mPhase = "configuring controller"
    On Error GoTo Failed
    NV_CheckHR NV_Call(mController, WV_CONTROLLER_GET_CORE, CLngPtr(VarPtr(mCore))), "Controller.get_CoreWebView2"
    mCore3 = NV_QueryInterface(mCore, WV_IID_CORE3)
    mCore4 = NV_QueryInterface(mCore, WV_IID_CORE4)
    ' Core3 maps local content. Core4 is required to reliably cancel downloads.
    ' These are Runtime feature checks; the donor Loader may be older.
    NV_CheckHR NV_Call(mCore, WV_CORE_GET_SETTINGS, CLngPtr(VarPtr(settings))), "get_Settings"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_SCRIPT_ENABLED, CLng(1)), "Enable JavaScript"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_WEB_MESSAGE_ENABLED, CLng(1)), "Enable web messages"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_DEFAULT_DIALOGS, CLng(0)), "Disable script dialogs"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_STATUS_BAR, CLng(0)), "Disable status bar"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_HOST_OBJECTS, CLng(0)), "Disable host objects"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_DEVTOOLS, CLng(Abs(CInt(RN_ENABLE_DEVTOOLS)))), "Configure DevTools"
    NV_CheckHR NV_Call(settings, WV_SETTINGS_PUT_CONTEXT_MENUS, CLng(Abs(CInt(RN_ENABLE_DEVTOOLS)))), "Configure context menu"
    NV_Release settings

    hostName = mConfig.HostName
    NV_CheckHR NV_Call(mCore3, WV_CORE3_SET_FOLDER_MAPPING, CLngPtr(StrPtr(hostName)), CLngPtr(StrPtr(mConfig.ContentFolder)), CLng(WV_RESOURCE_ACCESS_DENY)), "Map app directory"
    Subscribe NC_NAVSTART, mCore, WV_CORE_ADD_NAV_START, WV_IID_HANDLER_NAV_START
    Subscribe NC_FRAMENAV, mCore, WV_CORE_ADD_FRAME_NAV_START, WV_IID_HANDLER_NAV_START
    Subscribe NC_NAVCOMPLETE, mCore, WV_CORE_ADD_NAV_COMPLETE, WV_IID_HANDLER_NAV_COMPLETE
    Subscribe NC_NEWWINDOW, mCore, WV_CORE_ADD_NEW_WINDOW, WV_IID_HANDLER_NEW_WINDOW
    Subscribe NC_PERMISSION, mCore, WV_CORE_ADD_PERMISSION, WV_IID_HANDLER_PERMISSION
    Subscribe NC_PROCESSFAILED, mCore, WV_CORE_ADD_PROCESS_FAILED, WV_IID_HANDLER_PROCESS_FAILED
    Subscribe NC_DOWNLOAD, mCore4, WV_CORE4_ADD_DOWNLOAD, WV_IID_HANDLER_DOWNLOAD
    Subscribe NC_CLOSE, mCore, WV_CORE_ADD_WINDOW_CLOSE, WV_IID_HANDLER_WINDOW_CLOSE
    url = mConfig.Origin & "/.rnow-data/*"
    NV_CheckHR NV_Call(mCore, WV_CORE_RESOURCE_FILTER, CLngPtr(StrPtr(url)), CLng(0)), "Register data transfer route"
    Subscribe NC_RESOURCE, mCore, WV_CORE_ADD_RESOURCE, WV_IID_HANDLER_RESOURCE
    Subscribe NC_WEBMESSAGE, mCore, WV_CORE_ADD_WEB_MESSAGE, WV_IID_HANDLER_WEB_MESSAGE
    UpdateBounds
    NV_CheckHR NV_Call(mController, WV_CONTROLLER_PUT_IS_VISIBLE, CLng(1)), "Show WebView2"
    mConfigured = True
    mPhase = "loading local app"
    mStarted = RN_Ticks()
    url = mConfig.Origin & "/" & mConfig.EntryFile
    NV_CheckHR NV_Call(mCore, WV_CORE_NAVIGATE, CLngPtr(StrPtr(url))), "Navigate local app"
    RN_Log "App " & url & "; directory=" & mConfig.ContentFolder
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    NV_Release settings
    If mCore <> 0 And (mCore3 = 0 Or mCore4 = 0) Then description = description & vbCrLf & "This Runtime must support ICoreWebView2_3 and ICoreWebView2_4 (local mapping and download cancellation)."
    Err.Raise code, "ConfigureController", description
End Sub

Private Sub Subscribe(ByVal kind As Long, ByVal instance As LongPtr, ByVal slot As Long, ByVal iid As String)
    Dim handler As LongPtr, hr As Long, code As Long, description As String
    On Error GoTo Failed
    handler = NC_Create(kind, mGeneration, iid)
    hr = NV_Call(instance, slot, CLngPtr(handler), CLngPtr(VarPtr(mEventTokens(kind))))
    If hr >= 0 Then mSubscribed(kind) = True
    NV_Release handler
    NV_CheckHR hr, "Subscribe event " & CStr(kind)
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    NV_Release handler
    Err.Raise code, "Subscribe", description
End Sub

Private Sub Unsubscribe(ByVal kind As Long, ByVal instance As LongPtr, ByVal slot As Long)
    Dim hr As Long
    On Error Resume Next
    If Not mSubscribed(kind) Then Exit Sub
    mSubscribed(kind) = False
    If instance <> 0 Then
        hr = NV_RemoveEvent(instance, slot, mEventTokens(kind))
        If hr < 0 Then RN_Log "Remove event " & CStr(kind) & " HRESULT=0x" & Hex$(hr)
    End If
    mEventTokens(kind) = 0
End Sub

Private Sub UpdateBounds()
    Dim rect As NW_RECT
    If mWindow = 0 Or mController = 0 Then Exit Sub
    NW_ClientRect mWindow, rect
    NV_SetControllerBounds mController, rect
    NV_CheckHR NV_Call(mController, WV_CONTROLLER_NOTIFY_PARENT_POSITION), "NotifyParentWindowPositionChanged"
    mBoundsDirty = False
End Sub

Private Sub ShutdownStep()
    Dim hr As Long, remaining As Long, status As String
    On Error Resume Next
    If Not mClosing Then
        mClosing = True
        mPhase = "closing"
        RN_Log "Closing; live callbacks=" & CStr(NC_LiveCount())
        If Len(mFailure) > 0 Then RN_Log mFailure
        NW_Status mWindow, "Closing..."
        Set mQueue = New Collection
        mQueuedChars = 0
    End If
    RN_ChatClose
    RN_DataReset ""
    Unsubscribe NC_RESOURCE, mCore, WV_CORE_REMOVE_RESOURCE
    Unsubscribe NC_WEBMESSAGE, mCore, WV_CORE_REMOVE_WEB_MESSAGE
    Unsubscribe NC_NAVSTART, mCore, WV_CORE_REMOVE_NAV_START
    Unsubscribe NC_FRAMENAV, mCore, WV_CORE_REMOVE_FRAME_NAV_START
    Unsubscribe NC_NAVCOMPLETE, mCore, WV_CORE_REMOVE_NAV_COMPLETE
    Unsubscribe NC_NEWWINDOW, mCore, WV_CORE_REMOVE_NEW_WINDOW
    Unsubscribe NC_PERMISSION, mCore, WV_CORE_REMOVE_PERMISSION
    Unsubscribe NC_PROCESSFAILED, mCore, WV_CORE_REMOVE_PROCESS_FAILED
    Unsubscribe NC_DOWNLOAD, mCore4, WV_CORE4_REMOVE_DOWNLOAD
    Unsubscribe NC_CLOSE, mCore, WV_CORE_REMOVE_WINDOW_CLOSE
    If mCore <> 0 Then hr = NV_Call(mCore, WV_CORE_STOP)
    If mController <> 0 Then
        hr = NV_Call(mController, WV_CONTROLLER_CLOSE)
        If hr < 0 Then RN_Log "Controller.Close HRESULT=0x" & Hex$(hr)
    End If
    NV_Release mCore4
    NV_Release mCore3
    NV_Release mCore
    NV_Release mController
    NV_Release mEnvironment
    remaining = NC_LiveCount()
    If remaining > 0 Then
        If Not mWaitNotice Then
            mWaitNotice = True
            RN_Log "Waiting for native releases across scheduler ticks."
        End If
        If mWaitingCallbacks <> remaining Then
            mWaitingCallbacks = remaining
            status = "Waiting for native callbacks: " & CStr(remaining)
            If Len(mFailure) > 0 Then status = status & " | " & Left$(mFailure, 180)
            NW_Status mWindow, status
        End If
    End If
    If NC_LiveCount() = 0 And mEnvironment = 0 And mController = 0 And mCore = 0 Then
        CloseNativeWindow
    End If
End Sub

Private Sub CloseNativeWindow()
    Dim code As Long, description As String
    On Error GoTo Failed
    NW_Destroy mWindow
    NW_Unregister
    Exit Sub
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    HostCallbackFailure "Native window cleanup", code, description
    If Not mWindowCleanupNotice Then
        mWindowCleanupNotice = True
        RN_Log "Window cleanup pending: " & description
        NW_Status mWindow, "Waiting for native window cleanup..."
    End If
    ' Retry on a later tick. The owning project must stay loaded.
End Sub
