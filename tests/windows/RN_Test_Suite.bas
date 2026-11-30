Attribute VB_Name = "RN_Test_Suite"
Option Explicit

Private Declare PtrSafe Function QA_IsWindowEnabled Lib "user32" Alias "IsWindowEnabled" (ByVal hwnd As LongPtr) As Long

Public Sub RN_WindowSelfCheck()
    Dim report As String
    If HostPageReady() Then
        If QA_IsWindowEnabled(Application.hwnd) <> 0 And RN_Excel_TickPending() Then
            report = "PASS Excel accepts macros with RNow open"
        Else
            report = "FAIL Excel window or scheduler"
        End If
    ElseIf Not HostIsRunning() And HostCompletedCount() > 0 Then
        If NC_LiveCount() = 0 And Not NW_ClassIsRegistered() And Not RN_Excel_TickPending() Then
            report = "PASS closed, callbacks = 0, scheduler stopped"
        Else
            report = "FAIL resources still active"
        End If
    Else
        report = "NOT RUN: open the window and wait for app.info"
    End If
    MsgBox report & vbCrLf & "Clean runs: " & CStr(HostCompletedCount()), vbInformation, "RNow " & RN_VERSION & " / " & NV_Architecture()
End Sub

Public Sub RN_SelfCheck_x86()
    RunChecks "x86"
End Sub

Public Sub RN_SelfCheck_x64()
    RunChecks "x64"
End Sub

Private Sub RunChecks(ByVal expected As String)
    Dim report As String, cfg As RN_HostConfig, phase As String, runtime As String
    Dim configResult As String, nativeResult As String, bridgeResult As String
    Dim loaderResult As String, title As String, resourcesResult As String
    title = "RNow " & RN_VERSION & " / Excel " & NV_Architecture()
    If expected <> NV_Architecture() Then
        MsgBox "NOT RUN. Choose RN_SelfCheck_" & NV_Architecture(), vbExclamation, title
        Exit Sub
    End If
    configResult = "NOT RUN config": nativeResult = "NOT RUN COM / ABI"
    bridgeResult = "NOT RUN bridge": loaderResult = "NOT RUN loader / runtime"
    resourcesResult = "NOT RUN files / bindings"
    On Error GoTo Failed
    phase = "config"
    configResult = RN_CheckConfig()
    If Left$(configResult, 4) <> "PASS" Then GoTo Report
    phase = "COM / ABI"
    nativeResult = RN_CheckNative()
    If Left$(nativeResult, 4) <> "PASS" Then GoTo Report
    phase = "JSON / bridge"
    RN_JsonSelfCheck
    bridgeResult = RN_CheckBridge()
    If Left$(bridgeResult, 4) <> "PASS" Then GoTo Report
    phase = "files / bindings"
    resourcesResult = RN_CheckResources()
    If Left$(resourcesResult, 4) <> "PASS" Then GoTo Report
    phase = "loader / runtime"
    RN_Excel_LoadSettings
    RN_LoadConfig cfg, "excel"
    NV_LoadLoader cfg.LoaderPath
    runtime = NV_GetRuntimeVersion(cfg.BrowserFolder)
    loaderResult = "PASS loader / runtime " & runtime
Report:
    report = "VBA7 / " & CStr(NV_PTR_BYTES * 8) & "-bit / Excel " & Application.Version & vbCrLf & _
             configResult & vbCrLf & nativeResult & vbCrLf & bridgeResult & vbCrLf & _
             resourcesResult & vbCrLf & loaderResult & vbCrLf & "WebView window: NOT RUN (RN_ShowStudio)"
    MsgBox report, vbInformation, title
    Exit Sub
Failed:
    Select Case phase
        Case "config": configResult = "FAIL config: " & Err.Description
        Case "COM / ABI": nativeResult = "FAIL COM / ABI: " & Err.Description
        Case "JSON / bridge": bridgeResult = "FAIL JSON / bridge: " & Err.Description
        Case Else: loaderResult = "FAIL loader / runtime: " & Err.Description
    End Select
    Resume Report
End Sub
