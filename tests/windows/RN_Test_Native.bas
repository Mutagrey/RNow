Attribute VB_Name = "RN_Test_Native"
Option Explicit

' Run on Excel's normal VBA/UI thread, with no native host session open.
' This exercises the COM ABI through DispCallFunc but never loads WebView2,
' creates a window, starts a worker thread, or changes an Excel workbook.
' It is source for a Windows test, not a claim that this environment ran it.

Private mObservedRect As NW_RECT
Private mObservedToken(0 To 1) As Long

Public Sub RN_NativeSelfCheck()
    MsgBox RN_CheckNative(), vbInformation, "RNow " & RN_VERSION & " / " & NV_Architecture()
End Sub

Public Function RN_CheckNative() As String
    Dim completed As LongPtr, eventHandler As LongPtr
    Dim unknown As LongPtr, concrete As LongPtr, extra As LongPtr, unsupported As LongPtr
    Dim iid As NV_GUID, hr As Long, count As Long
    Dim comInitialized As Boolean, e As Long, description As String
    On Error GoTo Failed
    NV_RequireVba7
    If HostIsRunning() Or NC_LiveCount() <> 0 Then
        Err.Raise 5, "RN_NativeSelfCheck", "Close the native host and wait for all callbacks before this test."
    End If
    hr = NV_CoInitializeEx(0, 2)
    NV_CheckHR hr, "Self-check CoInitializeEx(STA)"
    comInitialized = True
    NW_AssertLayouts
    NVS_Assert RN_TextHash("") = "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855", "Empty SHA-256 mismatch."
    NVS_Assert RN_TextHash("RNow") = "5d8a231755631e454364ce16227e3c71d029527e5ef940c29248917338001c0a", "SHA-256 / UTF-16LE mismatch."
    NVS_ProbeAggregateArguments

    completed = NC_Create(NC_ENV, &H7FFFFFFF, WV_IID_HANDLER_ENV, True)
    NVS_Assert NC_LiveCount() = 1, "One live callback was expected."
    unknown = NV_QueryInterface(completed, NV_IID_IUNKNOWN)
    concrete = NV_QueryInterface(completed, WV_IID_HANDLER_ENV)
    NVS_Assert unknown = completed And concrete = completed, "QueryInterface broke COM identity."

    count = NV_Call(completed, 1)
    extra = completed ' Owns the extra AddRef until it is explicitly released.
    NVS_Assert count = 4, "AddRef did not return the expected reference count."
    count = NV_Call(completed, 2)
    extra = 0
    NVS_Assert count = 3, "Release did not return the expected reference count."

    ' This object deliberately does not implement IDispatch.
    NV_GuidFromString "{00020400-0000-0000-C000-000000000046}", iid
    hr = NV_Call(completed, 0, CLngPtr(VarPtr(iid)), CLngPtr(VarPtr(unsupported)))
    NVS_Assert hr = NV_E_NOINTERFACE And unsupported = 0, "Unsupported QueryInterface must return E_NOINTERFACE and NULL."

    ' HostCallback discards these calls because HostIsRunning is False. The
    ' artificial generation is also outside any ordinary initial session.
    hr = NV_Call(completed, 3, CLng(NV_E_FAIL), CLngPtr(0))
    NV_CheckHR hr, "Self-check completion Invoke (32-bit HRESULT, process-width pointer)"
    NVS_Assert hr = NV_S_OK, "A discarded completion must acknowledge delivery."
    eventHandler = NC_Create(NC_WEBMESSAGE, &H7FFFFFFF, WV_IID_HANDLER_WEB_MESSAGE)
    hr = NV_Call(eventHandler, 3, CLngPtr(0), CLngPtr(0))
    NV_CheckHR hr, "Self-check event Invoke (two process-width pointers)"
    NVS_Assert hr = NV_S_OK, "A discarded event must acknowledge delivery."
    NVS_Assert Len(NC_LastCallbackError()) = 0, "An Invoke callback caught a VBA error."
    NVS_Assert NC_LiveCount() = 2, "Invoke must not leak a callback reference or dispose a retained callback."

    NV_Release concrete
    NV_Release unknown
    NV_Release eventHandler
    NVS_Assert NC_LiveCount() = 1, "The event callback was not disposed."
    NV_Release completed
    NVS_Assert NC_LiveCount() = 0, "The completion callback was not disposed."
    NC_Shutdown
    NV_CoUninitialize
    comInitialized = False
    Debug.Print "PASS: native RECT/token ABI, COM callbacks, QI, AddRef/Release, Invoke, zero live callbacks."
    RN_CheckNative = "PASS SHA-256 / COM / ABI, callbacks = 0"
    Exit Function
Failed:
    e = Err.Number: description = Err.Description
    On Error Resume Next
    NV_Release unsupported
    NV_Release extra
    NV_Release concrete
    NV_Release unknown
    NV_Release eventHandler
    NV_Release completed
    If NC_LiveCount() = 0 Then NC_Shutdown
    If comInitialized Then NV_CoUninitialize
    Debug.Print "FAIL: native self-check " & CStr(e) & ": " & description
    RN_CheckNative = "FAIL COM / ABI: " & description & " (callbacks " & CStr(NC_LiveCount()) & ")"
End Function

Private Sub NVS_Assert(ByVal condition As Boolean, ByVal description As String)
    If Not condition Then Err.Raise vbObjectError + 3300, "RN_NativeSelfCheck", description
End Sub

' Exercise the actual DispCallFunc path, including the two signatures that
' differ between x86 and x64. No WebView2 Runtime or loader is needed here.
Private Sub NVS_ProbeAggregateArguments()
    Dim table(0 To 6) As LongPtr, objectVtable As LongPtr
    Dim rect As NW_RECT, token As Currency, words(0 To 1) As Long
    Dim hr As Long
    objectVtable = VarPtr(table(0))
    table(0) = NVS_Address(AddressOf NVS_CaptureToken)
    table(6) = NVS_Address(AddressOf NVS_CaptureBounds)
    rect.Left = -7: rect.Top = 13: rect.Right = 902: rect.Bottom = 637
    NV_SetControllerBounds VarPtr(objectVtable), rect
    NVS_Assert mObservedRect.Left = -7 And mObservedRect.Top = 13 And _
        mObservedRect.Right = 902 And mObservedRect.Bottom = 637, "RECT by-value ABI mismatch."
    words(0) = &H89ABCDEF: words(1) = &H12345678
    NV_CopyMemory token, words(0), 8
    hr = NV_RemoveEvent(VarPtr(objectVtable), 0, token)
    NV_CheckHR hr, "Self-check raw EventRegistrationToken"
    NVS_Assert mObservedToken(0) = words(0) And mObservedToken(1) = words(1), _
        "64-bit event token was truncated or numerically converted."
    Debug.Print "PASS: " & NV_Architecture() & " RECT and 64-bit event-token calling conventions."
End Sub

Private Function NVS_Address(ByVal address As LongPtr) As LongPtr
    NVS_Address = address
End Function

#If Win64 Then
Private Function NVS_CaptureBounds(ByVal instance As LongPtr, ByVal rectPointer As LongPtr) As Long
    On Error GoTo Failed
    NV_CopyMemory mObservedRect, ByVal rectPointer, 16
    Exit Function
Failed:
    NVS_CaptureBounds = NV_E_FAIL
End Function

Private Function NVS_CaptureToken(ByVal instance As LongPtr, ByVal value As LongLong) As Long
    On Error GoTo Failed
    NV_CopyMemory mObservedToken(0), value, 8
    Exit Function
Failed:
    NVS_CaptureToken = NV_E_FAIL
End Function
#Else
Private Function NVS_CaptureBounds(ByVal instance As LongPtr, ByVal leftValue As Long, _
                                   ByVal topValue As Long, ByVal rightValue As Long, _
                                   ByVal bottomValue As Long) As Long
    mObservedRect.Left = leftValue: mObservedRect.Top = topValue
    mObservedRect.Right = rightValue: mObservedRect.Bottom = bottomValue
End Function

Private Function NVS_CaptureToken(ByVal instance As LongPtr, ByVal lowValue As Long, _
                                  ByVal highValue As Long) As Long
    mObservedToken(0) = lowValue: mObservedToken(1) = highValue
End Function
#End If
