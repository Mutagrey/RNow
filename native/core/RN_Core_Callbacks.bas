Attribute VB_Name = "RN_Core_Callbacks"
Option Explicit
Option Private Module

' IUnknown + one Invoke method, implemented by standard-module AddressOf entry
' points. Both vtables and every architecture-sized instance are in CoTaskMem, never in a
' resizable VBA array. Supported only on the Excel UI STA (Windows VBA7 x86/x64).
'
' NC_Create returns ONE owned reference. WebView2 may retain more references.
' Release the owner's reference using NV_Release after the native call/event
' registration has retained it. Do not free an instance manually or on timeout.
'
' Root host contract (in a standard module):
' Public Function HostCallback(ByVal kind As Long, ByVal generation As Long, _
'     ByVal arg1 As LongPtr, ByVal arg2 As LongPtr) As Long
' Completion: arg1 is a SIGN-EXTENDED 32-bit HRESULT; arg2 is the result pointer.
' Event: arg1 is sender; arg2 is event args. All supplied interfaces are BORROWED
' for Invoke's duration. HostCallback must AddRef any interface it keeps.
'
' Do not use End, VBA Reset, edit callback code, or unload the VBA project while
' NC_LiveCount is nonzero. A raw AddressOf cannot survive a VBA project reset.
' NC_Shutdown is called explicitly after host shutdown and pumping has finished.

Public Const NC_ENV As Long = 1
Public Const NC_CONTROLLER As Long = 2
Public Const NC_WEBMESSAGE As Long = 3
Public Const NC_NAVSTART As Long = 4
Public Const NC_NAVCOMPLETE As Long = 5
Public Const NC_NEWWINDOW As Long = 6
Public Const NC_PERMISSION As Long = 7
Public Const NC_PROCESSFAILED As Long = 8
Public Const NC_DOWNLOAD As Long = 9
Public Const NC_CLOSE As Long = 10
Public Const NC_FRAMENAV As Long = 11
Public Const NC_RESOURCE As Long = 12
Public Const NC_CHAT_ENV As Long = 13
Public Const NC_CHAT_CONTROLLER As Long = 14
Public Const NC_CHAT_SCRIPT As Long = 15
Public Const NC_CHAT_NAV As Long = 16
Public Const NC_CHAT_POPUP As Long = 17
Public Const NC_CHAT_PERMISSION As Long = 18
Public Const NC_CHAT_DOWNLOAD As Long = 19
Public Const NC_CHAT_FRAME As Long = 20

#If Win64 Then
Private Const NC_INSTANCE_BYTES As Long = 40
Private Const NC_VTABLE_BYTES As Long = 32
Private Const NC_REFS_OFFSET As Long = 8
Private Const NC_KIND_OFFSET As Long = 12
Private Const NC_GENERATION_OFFSET As Long = 16
Private Const NC_IID_OFFSET As Long = 24
#Else
Private Const NC_INSTANCE_BYTES As Long = 32
Private Const NC_VTABLE_BYTES As Long = 16
Private Const NC_REFS_OFFSET As Long = 4
Private Const NC_KIND_OFFSET As Long = 8
Private Const NC_GENERATION_OFFSET As Long = 12
Private Const NC_IID_OFFSET As Long = 16
#End If

Private Type NC_Instance
    Vtable As LongPtr
    References As Long
    Kind As Long
    Generation As Long
#If Win64 Then
    Padding As Long
#End If
    InterfaceId As NV_GUID
End Type

Private mCompletionVtable As LongPtr
Private mEventVtable As LongPtr
Private mUnknownId As NV_GUID
Private mLive As Long
Private mInvokeDepth As Long
Private mThread As Long
Private mLastError As String

Public Function NC_LiveCount() As Long
    NC_LiveCount = mLive
End Function

Public Function NC_LastCallbackError() As String
    NC_LastCallbackError = mLastError
End Function

Public Function NC_Create(ByVal kind As Long, ByVal generation As Long, _
                          ByVal iidText As String, Optional ByVal isCompletion As Boolean = False) As LongPtr
    Dim record As NC_Instance, memory As LongPtr
    Dim e As Long, d As String, s As String
    NV_RequireVba7
    If kind < NC_ENV Or kind > NC_CHAT_FRAME Then Err.Raise 5, "RNow.Callback", "Unknown callback kind."
    If generation <= 0 Then Err.Raise 5, "RNow.Callback", "A positive callback generation is required."
    If ((kind = NC_ENV Or kind = NC_CONTROLLER Or kind = NC_CHAT_ENV Or kind = NC_CHAT_CONTROLLER Or kind = NC_CHAT_SCRIPT) <> isCompletion) Then
        Err.Raise 5, "RNow.Callback", "Use isCompletion=True only for ENV and CONTROLLER handlers."
    End If
    NC_InitializeTables
    If NV_GetCurrentThreadId() <> mThread Then Err.Raise NV_RPC_E_WRONG_THREAD, "RNow.Callback", "Use the owning Excel UI thread."
    If LenB(record) <> NC_INSTANCE_BYTES Then Err.Raise 5, "RNow.Callback", "Unexpected callback record layout."
    If VarPtr(record.References) - VarPtr(record) <> NC_REFS_OFFSET Or _
       VarPtr(record.Kind) - VarPtr(record) <> NC_KIND_OFFSET Or _
       VarPtr(record.Generation) - VarPtr(record) <> NC_GENERATION_OFFSET Or _
       VarPtr(record.InterfaceId) - VarPtr(record) <> NC_IID_OFFSET Then
        Err.Raise 5, "RNow.Callback", "Unexpected callback field alignment."
    End If
    On Error GoTo Failed
    If isCompletion Then record.Vtable = mCompletionVtable Else record.Vtable = mEventVtable
    record.References = 1
    record.Kind = kind
    record.Generation = generation
    NV_GuidFromString iidText, record.InterfaceId
    If NV_GuidEqual(record.InterfaceId, mUnknownId) Then
        Err.Raise 5, "RNow.Callback", "A concrete WebView2 handler IID is required."
    End If
    memory = NV_CoTaskMemAlloc(NC_INSTANCE_BYTES)
    If memory = 0 Then Err.Raise NV_E_OUTOFMEMORY, "RNow.Callback", "Cannot allocate callback storage."
    NV_CopyMemory ByVal memory, record, NC_INSTANCE_BYTES
    mLive = mLive + 1
    NC_Create = memory
    memory = 0
    Exit Function
Failed:
    e = Err.Number: d = Err.Description: s = Err.Source
    If memory <> 0 Then NV_CoTaskMemFree memory
    Err.Raise e, s, d
End Function

Public Sub NC_Shutdown()
    NV_RequireVba7
    If mLive <> 0 Or mInvokeDepth <> 0 Then
        Err.Raise vbObjectError + 3200, "RNow.Callback", _
            "Callbacks are still retained or running; keep pumping and do not reset VBA. Live=" & CStr(mLive)
    End If
    If mThread <> 0 Then
        If NV_GetCurrentThreadId() <> mThread Then Err.Raise NV_RPC_E_WRONG_THREAD, "RNow.Callback", "Use the owning Excel UI thread."
    End If
    NV_FreeCoTaskMem mCompletionVtable
    NV_FreeCoTaskMem mEventVtable
    mThread = 0
End Sub

Private Sub NC_InitializeTables()
    Dim completed(0 To 3) As LongPtr, events(0 To 3) As LongPtr
    Dim completionTable As LongPtr, eventTable As LongPtr
    Dim e As Long, d As String, s As String
    If mCompletionVtable <> 0 And mEventVtable <> 0 Then Exit Sub
    On Error GoTo Failed
    NV_GuidFromString NV_IID_IUNKNOWN, mUnknownId
    completed(0) = NC_Address(AddressOf NC_QueryInterface)
    completed(1) = NC_Address(AddressOf NC_AddRef)
    completed(2) = NC_Address(AddressOf NC_Release)
    completed(3) = NC_Address(AddressOf NC_InvokeCompletion)
    events(0) = completed(0)
    events(1) = completed(1)
    events(2) = completed(2)
    events(3) = NC_Address(AddressOf NC_InvokeEvent)
    completionTable = NV_CoTaskMemAlloc(NC_VTABLE_BYTES)
    eventTable = NV_CoTaskMemAlloc(NC_VTABLE_BYTES)
    If completionTable = 0 Or eventTable = 0 Then
        Err.Raise NV_E_OUTOFMEMORY, "RNow.Callback", "Cannot allocate callback vtables."
    End If
    NV_CopyMemory ByVal completionTable, completed(0), NC_VTABLE_BYTES
    NV_CopyMemory ByVal eventTable, events(0), NC_VTABLE_BYTES
    mCompletionVtable = completionTable: completionTable = 0
    mEventVtable = eventTable: eventTable = 0
    mThread = NV_GetCurrentThreadId()
    mLastError = ""
    Exit Sub
Failed:
    e = Err.Number: d = Err.Description: s = Err.Source
    NV_FreeCoTaskMem completionTable
    NV_FreeCoTaskMem eventTable
    Err.Raise e, s, d
End Sub

Private Function NC_Address(ByVal procedureAddress As LongPtr) As LongPtr
    NC_Address = procedureAddress
End Function

Private Function NC_QueryInterface(ByVal instance As LongPtr, ByVal requestedIid As LongPtr, _
                                   ByVal outputPointer As LongPtr) As Long
    Dim requested As NV_GUID, supported As NV_GUID, zero As LongPtr
    On Error GoTo Failed
    NC_QueryInterface = NV_E_NOINTERFACE
    If outputPointer = 0 Then NC_QueryInterface = NV_E_POINTER: Exit Function
    NV_CopyMemory ByVal outputPointer, zero, NV_PTR_BYTES
    If instance = 0 Or requestedIid = 0 Then NC_QueryInterface = NV_E_POINTER: Exit Function
    NV_CopyMemory requested, ByVal requestedIid, 16
    NV_CopyMemory supported, ByVal (instance + NC_IID_OFFSET), 16
    If NV_GuidEqual(requested, mUnknownId) Or NV_GuidEqual(requested, supported) Then
        If NC_AddRef(instance) = 0 Then NC_QueryInterface = NV_E_FAIL: Exit Function
        NV_CopyMemory ByVal outputPointer, instance, NV_PTR_BYTES
        NC_QueryInterface = NV_S_OK
    End If
    Exit Function
Failed:
    NC_QueryInterface = NV_E_FAIL
End Function

Private Function NC_AddRef(ByVal instance As LongPtr) As Long
    Dim references As Long
    On Error GoTo Failed
    If instance = 0 Then Exit Function
    NV_CopyMemory references, ByVal (instance + NC_REFS_OFFSET), 4
    If references <= 0 Then Exit Function
    If references = &H7FFFFFFF Then NC_AddRef = references: Exit Function
    references = references + 1
    NV_CopyMemory ByVal (instance + NC_REFS_OFFSET), references, 4
    NC_AddRef = references
    Exit Function
Failed:
    NC_AddRef = 0
End Function

Private Function NC_Release(ByVal instance As LongPtr) As Long
    Dim references As Long
    On Error GoTo Failed
    If instance = 0 Then Exit Function
    NV_CopyMemory references, ByVal (instance + NC_REFS_OFFSET), 4
    If references <= 0 Then Exit Function
    If references = &H7FFFFFFF Then NC_Release = references: Exit Function
    references = references - 1
    NV_CopyMemory ByVal (instance + NC_REFS_OFFSET), references, 4
    If references = 0 Then
        If mLive > 0 Then mLive = mLive - 1
        NV_CoTaskMemFree instance
    End If
    NC_Release = references
    Exit Function
Failed:
    NC_Release = 0
End Function

Private Function NC_InvokeCompletion(ByVal instance As LongPtr, ByVal errorCode As Long, _
                                     ByVal createdInterface As LongPtr) As Long
    On Error GoTo Failed
    ' HRESULT is a 32-bit argument in the native signature, even on x64.
    NC_InvokeCompletion = NC_InvokeCommon(instance, CLngPtr(errorCode), createdInterface)
    Exit Function
Failed:
    NC_InvokeCompletion = NV_E_FAIL
End Function

Private Function NC_InvokeEvent(ByVal instance As LongPtr, ByVal sender As LongPtr, _
                                ByVal eventArgs As LongPtr) As Long
    On Error GoTo Failed
    NC_InvokeEvent = NC_InvokeCommon(instance, sender, eventArgs)
    Exit Function
Failed:
    NC_InvokeEvent = NV_E_FAIL
End Function

Private Function NC_InvokeCommon(ByVal instance As LongPtr, ByVal arg1 As LongPtr, _
                                 ByVal arg2 As LongPtr) As Long
    Dim kind As Long, generation As Long, result As Long, ignored As Long
    Dim errorNumber As Long, errorDescription As String
    Dim held As Boolean, entered As Boolean
    On Error GoTo Failed
    result = NV_E_FAIL
    If instance = 0 Then NC_InvokeCommon = NV_E_POINTER: Exit Function
    If NV_GetCurrentThreadId() <> mThread Then NC_InvokeCommon = NV_RPC_E_WRONG_THREAD: Exit Function
    ' Keep this record alive if HostCallback releases its owner's reference.
    held = (NC_AddRef(instance) <> 0)
    If Not held Then NC_InvokeCommon = NV_E_FAIL: Exit Function
    mInvokeDepth = mInvokeDepth + 1
    entered = True
    NV_CopyMemory kind, ByVal (instance + NC_KIND_OFFSET), 4
    NV_CopyMemory generation, ByVal (instance + NC_GENERATION_OFFSET), 4
    result = HostCallback(kind, generation, arg1, arg2)
Cleanup:
    On Error Resume Next
    If entered Then mInvokeDepth = mInvokeDepth - 1
    If held Then ignored = NC_Release(instance)
    NC_InvokeCommon = result
    Exit Function
Failed:
    errorNumber = Err.Number: errorDescription = Err.Description
    result = NV_E_FAIL
    On Error Resume Next
    mLastError = "Callback kind=" & CStr(kind) & ", generation=" & CStr(generation) & _
        ": " & CStr(errorNumber) & " " & errorDescription
    GoTo Cleanup
End Function
