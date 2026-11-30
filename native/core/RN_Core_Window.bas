Attribute VB_Name = "RN_Core_Window"
Option Explicit
Option Private Module

' A real Win32 top-level window; no UserForm designer file or .NET window.
Public Type NW_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type NW_WNDCLASSEX
    cbSize As Long
    style As Long
    lpfnWndProc As LongPtr
    cbClsExtra As Long
    cbWndExtra As Long
    hInstance As LongPtr
    hIcon As LongPtr
    hCursor As LongPtr
    hbrBackground As LongPtr
    lpszMenuName As LongPtr
    lpszClassName As LongPtr
    hIconSm As LongPtr
End Type

Private Type NW_MSG
    hwnd As LongPtr
    message As Long
#If Win64 Then
    alignment As Long
#End If
    wParam As LongPtr
    lParam As LongPtr
    time As Long
    pointX As Long
    pointY As Long
    lPrivate As Long
End Type

#If Win64 Then
Private Const NW_WNDCLASS_BYTES As Long = 80
Private Const NW_MESSAGE_BYTES As Long = 48
#Else
Private Const NW_WNDCLASS_BYTES As Long = 48
' Includes a reserved tail DWORD after the public 28-byte Win32 MSG layout.
' This also covers SDKs exposing lPrivate; offsets of all public fields agree.
Private Const NW_MESSAGE_BYTES As Long = 32
#End If

Private Type NW_MONITORINFO
    cbSize As Long
    monitor As NW_RECT
    work As NW_RECT
    flags As Long
End Type

Private Declare PtrSafe Function NW_RegisterClassExW Lib "user32" Alias "RegisterClassExW" (ByRef wc As NW_WNDCLASSEX) As Integer
Private Declare PtrSafe Function NW_UnregisterClassW Lib "user32" Alias "UnregisterClassW" (ByVal name As LongPtr, ByVal instance As LongPtr) As Long
Private Declare PtrSafe Function NW_CreateWindowExW Lib "user32" Alias "CreateWindowExW" (ByVal exStyle As Long, ByVal className As LongPtr, ByVal title As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long, ByVal owner As LongPtr, ByVal menu As LongPtr, ByVal instance As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function NW_DestroyWindow Lib "user32" Alias "DestroyWindow" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function NW_DefWindowProcW Lib "user32" Alias "DefWindowProcW" (ByVal hwnd As LongPtr, ByVal message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function NW_GetModuleHandleW Lib "kernel32" Alias "GetModuleHandleW" (ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function NW_LoadCursorW Lib "user32" Alias "LoadCursorW" (ByVal instance As LongPtr, ByVal cursor As LongPtr) As LongPtr
Private Declare PtrSafe Function NW_ShowWindow Lib "user32" Alias "ShowWindow" (ByVal hwnd As LongPtr, ByVal command As Long) As Long
Private Declare PtrSafe Function NW_UpdateWindow Lib "user32" Alias "UpdateWindow" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function NW_GetForegroundWindow Lib "user32" Alias "GetForegroundWindow" () As LongPtr
Private Declare PtrSafe Function NW_SetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function NW_IsWindow Lib "user32" Alias "IsWindow" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function NW_SetWindowTextW Lib "user32" Alias "SetWindowTextW" (ByVal hwnd As LongPtr, ByVal text As LongPtr) As Long
Private Declare PtrSafe Function NW_InvalidateRect Lib "user32" Alias "InvalidateRect" (ByVal hwnd As LongPtr, ByVal rect As LongPtr, ByVal bErase As Long) As Long
Private Declare PtrSafe Function NW_GetMessageW Lib "user32" Alias "GetMessageW" (ByRef message As NW_MSG, ByVal hwnd As LongPtr, ByVal minimum As Long, ByVal maximum As Long) As Long
Private Declare PtrSafe Function NW_TranslateMessage Lib "user32" Alias "TranslateMessage" (ByRef message As NW_MSG) As Long
Private Declare PtrSafe Function NW_DispatchMessageW Lib "user32" Alias "DispatchMessageW" (ByRef message As NW_MSG) As LongPtr
Private Declare PtrSafe Sub NW_PostQuitMessage Lib "user32" Alias "PostQuitMessage" (ByVal exitCode As Long)
Private Declare PtrSafe Function NW_SetTimer Lib "user32" Alias "SetTimer" (ByVal hwnd As LongPtr, ByVal timerId As LongPtr, ByVal milliseconds As Long, ByVal callback As LongPtr) As LongPtr
Private Declare PtrSafe Function NW_KillTimer Lib "user32" Alias "KillTimer" (ByVal hwnd As LongPtr, ByVal timerId As LongPtr) As Long
Private Declare PtrSafe Function NW_GetClientRect Lib "user32" Alias "GetClientRect" (ByVal hwnd As LongPtr, ByRef rect As NW_RECT) As Long
Private Declare PtrSafe Function NW_MonitorFromWindow Lib "user32" Alias "MonitorFromWindow" (ByVal hwnd As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function NW_GetMonitorInfoW Lib "user32" Alias "GetMonitorInfoW" (ByVal monitor As LongPtr, ByRef info As NW_MONITORINFO) As Long
Private Declare PtrSafe Function NW_SetWindowPos Lib "user32" Alias "SetWindowPos" (ByVal hwnd As LongPtr, ByVal after As LongPtr, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function NW_BeginPaint Lib "user32" Alias "BeginPaint" (ByVal hwnd As LongPtr, ByVal paintStruct As LongPtr) As LongPtr
Private Declare PtrSafe Function NW_EndPaint Lib "user32" Alias "EndPaint" (ByVal hwnd As LongPtr, ByVal paintStruct As LongPtr) As Long
Private Declare PtrSafe Function NW_DrawTextW Lib "user32" Alias "DrawTextW" (ByVal hdc As LongPtr, ByVal text As LongPtr, ByVal count As Long, ByRef rect As NW_RECT, ByVal flags As Long) As Long

Private mClassName As String
Private mInstance As LongPtr
Private mRegistered As Boolean
Private mStatus As String

Private mChatWindow As LongPtr

Public Function NW_CreateChat(ByVal owner As LongPtr) As LongPtr
    If Not mRegistered Or mChatWindow <> 0 Then Err.Raise 5, , "Chat window unavailable."
    mChatWindow = NW_CreateWindowExW(0, StrPtr(mClassName), StrPtr("RNow - Web chat"), &H12CF0000, 100, 100, 880, 680, owner, 0, mInstance, 0)
    NW_CreateChat = mChatWindow
End Function

Public Function NW_ChatIsOpen(ByVal hwnd As LongPtr) As Boolean
    NW_ChatIsOpen = (hwnd <> 0 And hwnd = mChatWindow)
End Function

Public Function NW_Create(ByVal owner As LongPtr, ByVal generation As Long) As LongPtr
    Dim wc As NW_WNDCLASSEX, monitor As NW_MONITORINFO
    Dim width As Long, height As Long, x As Long, y As Long, hwnd As LongPtr
    Dim title As String, code As Long, description As String
    NV_RequireVba7
    If mRegistered Then Err.Raise 5, "NW_Create", "Window class is still registered."
    NW_AssertLayouts
    On Error GoTo Failed
    mClassName = "RNowNative_" & Hex$(ProcAddress(AddressOf NW_WndProc)) & "_" & CStr(generation)
    mInstance = NW_GetModuleHandleW(0)
    wc.cbSize = LenB(wc)
    wc.lpfnWndProc = ProcAddress(AddressOf NW_WndProc)
    wc.hInstance = mInstance
    wc.hCursor = NW_LoadCursorW(0, 32512)
    wc.hbrBackground = 6 ' COLOR_WINDOW + 1; not an owned GDI brush.
    wc.lpszClassName = StrPtr(mClassName)
    If NW_RegisterClassExW(wc) = 0 Then Err.Raise 5, "NW_Create", "RegisterClassExW failed: " & CStr(Err.LastDllError)
    mRegistered = True
    width = RN_WINDOW_WIDTH: height = RN_WINDOW_HEIGHT
    monitor.cbSize = LenB(monitor)
    If NW_GetMonitorInfoW(NW_MonitorFromWindow(owner, 2), monitor) <> 0 Then
        If width > monitor.work.Right - monitor.work.Left - 32 Then width = monitor.work.Right - monitor.work.Left - 32
        If height > monitor.work.Bottom - monitor.work.Top - 32 Then height = monitor.work.Bottom - monitor.work.Top - 32
        x = monitor.work.Left + (monitor.work.Right - monitor.work.Left - width) \ 2
        y = monitor.work.Top + (monitor.work.Bottom - monitor.work.Top - height) \ 2
    Else
        x = 80: y = 80
    End If
    title = RN_WINDOW_TITLE
    mStatus = "Starting WebView2..."
    ' Independent top-level window. The Office HWND is used only to choose a monitor.
    hwnd = NW_CreateWindowExW(0, StrPtr(mClassName), StrPtr(title), &H2CF0000, x, y, width, height, 0, 0, mInstance, 0)
    If hwnd = 0 Then Err.Raise 5, "NW_Create", "CreateWindowExW failed: " & CStr(Err.LastDllError)
    NW_Create = hwnd
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    NW_Unregister
    On Error GoTo 0
    Err.Raise code, "NW_Create", description
End Function

Public Function NW_IsForeground(ByVal hwnd As LongPtr) As Boolean
    NW_IsForeground = (NW_GetForegroundWindow() = hwnd)
End Function

Public Sub NW_Show(ByVal hwnd As LongPtr)
    NW_ShowWindow hwnd, 5
    NW_UpdateWindow hwnd
    NW_SetForegroundWindow hwnd
End Sub

Public Sub NW_Destroy(ByRef hwnd As LongPtr)
    If hwnd <> 0 Then
        If NW_IsWindow(hwnd) <> 0 Then
            If NW_DestroyWindow(hwnd) = 0 Then Err.Raise 5, "NW_Destroy", "DestroyWindow failed: " & CStr(Err.LastDllError)
        End If
    End If
    hwnd = 0
End Sub

Public Function NW_ClassIsRegistered() As Boolean
    NW_ClassIsRegistered = mRegistered
End Function

Public Sub NW_Unregister()
    If mRegistered Then
        If NW_UnregisterClassW(StrPtr(mClassName), mInstance) = 0 Then Err.Raise 5, "NW_Unregister", "Window class is still in use."
        mRegistered = False
    End If
    mClassName = vbNullString
End Sub

Public Sub NW_Status(ByVal hwnd As LongPtr, ByVal status As String)
    Dim title As String
    mStatus = status
    title = RN_WINDOW_TITLE & " | " & status
    If hwnd <> 0 Then
        NW_SetWindowTextW hwnd, StrPtr(title)
        NW_InvalidateRect hwnd, 0, 1
    End If
End Sub

Public Sub NW_ClientRect(ByVal hwnd As LongPtr, ByRef rect As NW_RECT)
    If NW_GetClientRect(hwnd, rect) = 0 Then Err.Raise 5, "NW_ClientRect", "GetClientRect failed."
End Sub

' Only for a non-cancellable project unload while the runtime still holds VBA callbacks.
Public Function NW_StartCleanupTimer() As LongPtr
    NW_StartCleanupTimer = NW_SetTimer(0, 0, 250, 0)
    If NW_StartCleanupTimer = 0 Then Err.Raise 5, "NW_StartCleanupTimer", "SetTimer failed."
End Function

Public Sub NW_StopCleanupTimer(ByRef timerId As LongPtr)
    If timerId <> 0 Then NW_KillTimer 0, timerId
    timerId = 0
End Sub

Public Sub NW_DispatchOne(ByRef quitSeen As Boolean, ByRef quitCode As Long)
    Dim message As NW_MSG, result As Long
    If LenB(message) <> NW_MESSAGE_BYTES Then Err.Raise 5, "NW_DispatchOne", "Unexpected MSG layout for " & NV_Architecture() & "."
    result = NW_GetMessageW(message, 0, 0, 0)
    If result = -1 Then Err.Raise 5, "NW_DispatchOne", "GetMessageW failed."
    If result = 0 Then
        quitSeen = True
        quitCode = CLng(message.wParam)
    Else
        NW_TranslateMessage message
        NW_DispatchMessageW message
    End If
End Sub

Public Sub NW_RestoreQuit(ByVal exitCode As Long)
    ' Only relay a WM_QUIT consumed from the caller. Closing OUR window never
    ' posts WM_QUIT, which would otherwise interfere with Excel's message loop.
    NW_PostQuitMessage exitCode
End Sub

Public Function NW_WndProc(ByVal hwnd As LongPtr, ByVal message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim rect As NW_RECT, code As Long, description As String
    On Error GoTo Failed
    If NW_ChatIsOpen(hwnd) Then
        If message = &H2 Then mChatWindow = 0
        NW_WndProc = NW_DefWindowProcW(hwnd, message, wParam, lParam)
        Exit Function
    End If
    Select Case message
        Case &H10 ' WM_CLOSE
            HostRequestClose
            Exit Function
        Case &H2 ' WM_DESTROY
            HostWindowDestroyed hwnd
            Exit Function
        Case &H5, &H47 ' WM_SIZE, WM_WINDOWPOSCHANGED
            HostWindowChanged
        Case &H7 ' WM_SETFOCUS
            HostFocusRequested
        Case &H2E0 ' WM_DPICHANGED
            If lParam <> 0 Then
                NV_CopyMemory rect, ByVal lParam, 16
                NW_SetWindowPos hwnd, 0, rect.Left, rect.Top, rect.Right - rect.Left, rect.Bottom - rect.Top, &H14
            End If
            HostWindowChanged
            Exit Function
        Case &HF ' WM_PAINT
            PaintStatus hwnd
            Exit Function
    End Select
    NW_WndProc = NW_DefWindowProcW(hwnd, message, wParam, lParam)
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    HostCallbackFailure "Window procedure", code, description
    NW_WndProc = NW_DefWindowProcW(hwnd, message, wParam, lParam)
End Function

Private Sub PaintStatus(ByVal hwnd As LongPtr)
    Dim storage(0 To 95) As Byte, hdc As LongPtr, rect As NW_RECT, paintPointer As LongPtr
    ' Buffer covers PAINTSTRUCT on x86 (64 bytes) and x64 (72 bytes).
    paintPointer = (VarPtr(storage(0)) + 15) And Not CLngPtr(15)
    hdc = NW_BeginPaint(hwnd, paintPointer)
    If hdc <> 0 Then
        NW_GetClientRect hwnd, rect
        NW_DrawTextW hdc, StrPtr(mStatus), Len(mStatus), rect, &H25
    End If
    NW_EndPaint hwnd, paintPointer
End Sub

Private Function ProcAddress(ByVal value As LongPtr) As LongPtr
    ProcAddress = value
End Function

Public Sub NW_AssertLayouts()
    Dim wc As NW_WNDCLASSEX, message As NW_MSG, rect As NW_RECT
    If LenB(wc) <> NW_WNDCLASS_BYTES Or LenB(message) <> NW_MESSAGE_BYTES Or LenB(rect) <> 16 Then
        Err.Raise 5, "NW_AssertLayouts", "Unexpected native structure size for " & NV_Architecture() & "."
    End If
    If VarPtr(wc.lpfnWndProc) - VarPtr(wc) <> 8 Then
        Err.Raise 5, "NW_AssertLayouts", "Incorrect WNDCLASSEX procedure offset."
    End If
#If Win64 Then
    If VarPtr(wc.hInstance) - VarPtr(wc) <> 24 Or VarPtr(wc.hIconSm) - VarPtr(wc) <> 72 Or _
       VarPtr(message.wParam) - VarPtr(message) <> 16 Or VarPtr(message.time) - VarPtr(message) <> 32 Then
        Err.Raise 5, "NW_AssertLayouts", "Incorrect x64 Windows field alignment."
    End If
#Else
    If VarPtr(wc.hInstance) - VarPtr(wc) <> 20 Or VarPtr(wc.hIconSm) - VarPtr(wc) <> 44 Or _
       VarPtr(message.wParam) - VarPtr(message) <> 8 Or VarPtr(message.time) - VarPtr(message) <> 16 Then
        Err.Raise 5, "NW_AssertLayouts", "Incorrect x86 Windows field alignment."
    End If
#End If
End Sub
