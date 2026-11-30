Attribute VB_Name = "RN_Core_NativeApi"
Option Explicit
Option Private Module

' Native ABI helpers for Windows Excel VBA7 x86 and x64. No CLR or type library.
' Native argument values must match the SDK signature: Long for HRESULT/BOOL,
' LongPtr for pointers and interface handles. A native BOOL is NOT VBA Boolean.
' Raw LPCWSTR arguments should normally be supplied as CLngPtr(StrPtr(text)).
' A String argument to NV_Call is a by-value BSTR, retained until the call ends.

#If Win64 Then
Public Const NV_PTR_BYTES As Long = 8
Private Const NV_PE_MACHINE As Long = &H8664&
Private Const NV_PE_MAGIC As Long = &H20B&
#Else
Public Const NV_PTR_BYTES As Long = 4
Private Const NV_PE_MACHINE As Long = &H14C&
Private Const NV_PE_MAGIC As Long = &H10B&
#End If

Public Type NV_GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type NV_LARGE_INTEGER
    LowPart As Long
    HighPart As Long
End Type

Public Const NV_S_OK As Long = 0
Public Const NV_S_FALSE As Long = 1
Public Const NV_E_NOINTERFACE As Long = &H80004002
Public Const NV_E_POINTER As Long = &H80004003
Public Const NV_E_FAIL As Long = &H80004005
Public Const NV_E_OUTOFMEMORY As Long = &H8007000E
Public Const NV_E_INVALIDARG As Long = &H80070057
Public Const NV_RPC_E_WRONG_THREAD As Long = &H8001010E
Public Const NV_IID_IUNKNOWN As String = "{00000000-0000-0000-C000-000000000046}"

Public Declare PtrSafe Sub NV_CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByRef destination As Any, ByRef source As Any, ByVal byteCount As LongPtr)
Public Declare PtrSafe Function NV_CoTaskMemAlloc Lib "ole32.dll" Alias "CoTaskMemAlloc" ( _
    ByVal byteCount As LongPtr) As LongPtr
Public Declare PtrSafe Sub NV_CoTaskMemFree Lib "ole32.dll" Alias "CoTaskMemFree" ( _
    ByVal memory As LongPtr)
Public Declare PtrSafe Function NV_GetCurrentThreadId Lib "kernel32.dll" Alias "GetCurrentThreadId" () As Long
Public Declare PtrSafe Function NV_CoInitializeEx Lib "ole32.dll" Alias "CoInitializeEx" ( _
    ByVal reserved As LongPtr, ByVal flags As Long) As Long
Public Declare PtrSafe Sub NV_CoUninitialize Lib "ole32.dll" Alias "CoUninitialize" ()

Private Declare PtrSafe Function NV_DispCallFunc Lib "oleaut32.dll" Alias "DispCallFunc" ( _
    ByVal instance As LongPtr, ByVal functionOrOffset As LongPtr, _
    ByVal callingConvention As Long, ByVal returnType As Integer, _
    ByVal argumentCount As Long, ByRef argumentTypes As Integer, _
    ByRef argumentPointers As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Function NV_VariantCopyInd Lib "oleaut32.dll" Alias "VariantCopyInd" ( _
    ByRef destination As Variant, ByRef source As Variant) As Long
Private Declare PtrSafe Function NV_CLSIDFromString Lib "ole32.dll" Alias "CLSIDFromString" ( _
    ByVal textPointer As LongPtr, ByRef result As NV_GUID) As Long
Private Declare PtrSafe Function NV_LoadLibraryExW Lib "kernel32.dll" Alias "LoadLibraryExW" ( _
    ByVal fileName As LongPtr, ByVal fileHandle As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function NV_GetModuleHandleW Lib "kernel32.dll" Alias "GetModuleHandleW" ( _
    ByVal moduleName As LongPtr) As LongPtr
Private Declare PtrSafe Function NV_GetModuleHandleExW Lib "kernel32.dll" Alias "GetModuleHandleExW" ( _
    ByVal flags As Long, ByVal nameOrAddress As LongPtr, ByRef moduleHandle As LongPtr) As Long
Private Declare PtrSafe Function NV_GetModuleFileNameW Lib "kernel32.dll" Alias "GetModuleFileNameW" ( _
    ByVal moduleHandle As LongPtr, ByVal buffer As LongPtr, ByVal charCount As Long) As Long
Private Declare PtrSafe Function NV_GetProcAddress Lib "kernel32.dll" Alias "GetProcAddress" ( _
    ByVal moduleHandle As LongPtr, ByVal procedureName As String) As LongPtr
Private Declare PtrSafe Function NV_FreeLibrary Lib "kernel32.dll" Alias "FreeLibrary" ( _
    ByVal moduleHandle As LongPtr) As Long
Private Declare PtrSafe Function NV_CreateFileW Lib "kernel32.dll" Alias "CreateFileW" ( _
    ByVal fileName As LongPtr, ByVal desiredAccess As Long, ByVal shareMode As Long, _
    ByVal securityAttributes As LongPtr, ByVal creationDisposition As Long, _
    ByVal flagsAndAttributes As Long, ByVal templateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function NV_GetFileSizeEx Lib "kernel32.dll" Alias "GetFileSizeEx" ( _
    ByVal fileHandle As LongPtr, ByRef fileSize As NV_LARGE_INTEGER) As Long
Private Declare PtrSafe Function NV_ReadFile Lib "kernel32.dll" Alias "ReadFile" ( _
    ByVal fileHandle As LongPtr, ByRef buffer As Any, ByVal byteCount As Long, _
    ByRef bytesRead As Long, ByVal overlapped As LongPtr) As Long
Private Declare PtrSafe Function NV_SetFilePointer Lib "kernel32.dll" Alias "SetFilePointer" ( _
    ByVal fileHandle As LongPtr, ByVal distance As Long, ByVal distanceHigh As LongPtr, _
    ByVal moveMethod As Long) As Long
Private Declare PtrSafe Function NV_CloseHandle Lib "kernel32.dll" Alias "CloseHandle" ( _
    ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function NV_GetFullPathNameW Lib "kernel32.dll" Alias "GetFullPathNameW" ( _
    ByVal fileName As LongPtr, ByVal charCount As Long, ByVal buffer As LongPtr, _
    ByVal filePart As LongPtr) As Long
Private Declare PtrSafe Function NV_GetLastError Lib "kernel32.dll" Alias "GetLastError" () As Long
Private Declare PtrSafe Function NV_FormatMessageW Lib "kernel32.dll" Alias "FormatMessageW" ( _
    ByVal flags As Long, ByVal source As LongPtr, ByVal messageId As Long, _
    ByVal languageId As Long, ByVal buffer As LongPtr, ByVal charCount As Long, _
    ByVal arguments As LongPtr) As Long

Private Const NV_LOADER_NAME As String = "WebView2Loader.dll"
Private Const NV_LOAD_DLL_DIRECTORY As Long = &H100
Private Const NV_LOAD_SYSTEM32 As Long = &H800
Private Const NV_PIN_FROM_ADDRESS As Long = 5
Private mLoader As LongPtr
Private mCreateEnvironment As LongPtr
Private mGetVersion As LongPtr

Public Sub NV_RequireVba7()
#If Mac Then
    Err.Raise vbObjectError + 3100, "RNAssistant.Native", "Windows Excel is required."
#ElseIf VBA7 Then
    ' Both VBA7 x86 and x64 are supported; the loaded DLL must match Excel.
#Else
    Err.Raise vbObjectError + 3100, "RNAssistant.Native", "Excel VBA7 or newer is required."
#End If
End Sub

Public Function NV_Architecture() As String
#If Win64 Then
    NV_Architecture = "x64"
#Else
    NV_Architecture = "x86"
#End If
End Function

Public Sub NV_GuidFromString(ByVal text As String, ByRef result As NV_GUID)
    If Len(text) = 0 Or InStr(1, text, vbNullChar, vbBinaryCompare) <> 0 Then
        Err.Raise 5, "RNAssistant.Native", "A non-empty GUID string is required."
    End If
    NV_CheckHR NV_CLSIDFromString(StrPtr(text), result), "CLSIDFromString"
End Sub

Public Function NV_GuidEqual(ByRef leftGuid As NV_GUID, ByRef rightGuid As NV_GUID) As Boolean
    Dim i As Long
    If leftGuid.Data1 <> rightGuid.Data1 Then Exit Function
    If leftGuid.Data2 <> rightGuid.Data2 Then Exit Function
    If leftGuid.Data3 <> rightGuid.Data3 Then Exit Function
    For i = 0 To 7
        If leftGuid.Data4(i) <> rightGuid.Data4(i) Then Exit Function
    Next i
    NV_GuidEqual = True
End Function

Public Function NV_Call(ByVal instance As LongPtr, ByVal slot As Long, _
                        ParamArray arguments() As Variant) As Long
    Dim copiedArguments As Variant
    NV_RequireVba7
    If instance = 0 Then Err.Raise 91, "RNAssistant.Native", "A native interface pointer is null."
    If slot < 0 Then Err.Raise 5, "RNAssistant.Native", "A vtable slot cannot be negative."
    ' A ParamArray must not be forwarded as a ByRef array argument.
    copiedArguments = arguments
    NV_Call = NV_CallPrepared(instance, CLngPtr(slot) * NV_PTR_BYTES, copiedArguments)
End Function

Public Function NV_CallAddress(ByVal procedureAddress As LongPtr, _
                               ParamArray arguments() As Variant) As Long
    Dim copiedArguments As Variant
    NV_RequireVba7
    If procedureAddress = 0 Then Err.Raise 91, "RNAssistant.Native", "A native procedure address is null."
    copiedArguments = arguments
    NV_CallAddress = NV_CallPrepared(0, procedureAddress, copiedArguments)
End Function

Private Function NV_CallPrepared(ByVal instance As LongPtr, ByVal location As LongPtr, _
                                ByRef arguments As Variant) As Long
    Dim values() As Variant, types() As Integer, pointers() As LongPtr
    Dim i As Long, n As Long, hr As Long, result As Variant, vt As Integer
    n = UBound(arguments) - LBound(arguments) + 1
    ReDim values(0 To n)
    ReDim types(0 To n)
    ReDim pointers(0 To n)
    For i = 0 To n - 1
        ' ParamArray entries can be VT_BYREF, including a by-reference Variant.
        ' An owned, dereferenced value is mandatory before choosing the ABI type.
        NV_CheckHR NV_VariantCopyInd(values(i), arguments(LBound(arguments) + i)), "VariantCopyInd"
        NV_CopyMemory vt, ByVal VarPtr(values(i)), 2
        Select Case vt
            Case 3, 4, 5, 6, 7, 8, 17
                types(i) = vt
#If Win64 Then
            Case 20
                types(i) = vt
#End If
            Case 2, 11
                Err.Raise 5, "RNAssistant.Native", _
                    "Use CLng for native BOOL/enums/integer literals, and CLngPtr for pointers. " & _
                    "VBA Boolean and Integer are 16-bit values."
            Case Else
                Err.Raise 5, "RNAssistant.Native", _
                    "Unsupported native argument VARTYPE " & CStr(vt) & _
                    ". Pass pointer values as LongPtr; do not pass VBA objects or arrays."
        End Select
        pointers(i) = VarPtr(values(i))
    Next i
    ' CC_STDCALL=4. On Windows x64 the platform ABI has one calling convention.
    ' DispCallFunc's HRESULT and the called function's HRESULT are separate.
    hr = NV_DispCallFunc(instance, location, 4, vbLong, n, types(0), pointers(0), result)
    NV_CheckHR hr, "DispCallFunc"
    NV_CallPrepared = CLng(result)
End Function

Public Function NV_QueryInterface(ByVal instance As LongPtr, ByVal iidText As String) As LongPtr
    Dim iid As NV_GUID, result As LongPtr
    NV_GuidFromString iidText, iid
    NV_CheckHR NV_Call(instance, 0, CLngPtr(VarPtr(iid)), CLngPtr(VarPtr(result))), _
        "QueryInterface " & iidText
    If result = 0 Then Err.Raise NV_E_POINTER, "RNAssistant.Native", "QueryInterface returned a null pointer."
    NV_QueryInterface = result
End Function

Public Sub NV_AddRef(ByVal interfacePointer As LongPtr)
    Dim ignored As Long
    If interfacePointer <> 0 Then ignored = NV_Call(interfacePointer, 1)
End Sub

Public Sub NV_Release(ByRef interfacePointer As LongPtr)
    Dim owned As LongPtr, ignored As Long
    owned = interfacePointer
    interfacePointer = 0
    If owned <> 0 Then ignored = NV_Call(owned, 2)
End Sub

Public Sub NV_FreeCoTaskMem(ByRef memory As LongPtr)
    Dim owned As LongPtr
    owned = memory
    memory = 0
    If owned <> 0 Then NV_CoTaskMemFree owned
End Sub

Public Function NV_ReadUtf16(ByVal textPointer As LongPtr, _
                             Optional ByVal maxChars As Long = 32768) As String
    Dim count As Long, unit As Integer, result As String
    NV_RequireVba7
    If textPointer = 0 Then Exit Function
    If maxChars < 0 Or maxChars > 16777216 Then
        Err.Raise 5, "RNAssistant.Native", "Invalid UTF-16 character limit."
    End If
    ' Read one code unit at a time: never copy beyond an observed terminator.
    For count = 0 To maxChars
        NV_CopyMemory unit, ByVal (textPointer + CLngPtr(count) * 2), 2
        If unit = 0 Then
            If count > 0 Then
                result = String$(count, vbNullChar)
                NV_CopyMemory ByVal StrPtr(result), ByVal textPointer, CLngPtr(count) * 2
            End If
            NV_ReadUtf16 = result
            Exit Function
        End If
    Next count
    Err.Raise vbObjectError + 3101, "RNAssistant.Native", "Native UTF-16 text exceeds the configured limit."
End Function

Public Function NV_HResultText(ByVal hr As Long) As String
    NV_HResultText = "0x" & Right$("00000000" & Hex$(hr), 8)
End Function

Public Function NV_Win32ErrorText(ByVal code As Long) As String
    Dim buffer As String, count As Long, text As String
    buffer = String$(2048, vbNullChar)
    count = NV_FormatMessageW(&H1200, 0, code, 0, StrPtr(buffer), Len(buffer), 0)
    If count > 0 Then
        text = Left$(buffer, count)
        Do While Len(text) > 0
            If Right$(text, 1) <> vbCr And Right$(text, 1) <> vbLf Then Exit Do
            text = Left$(text, Len(text) - 1)
        Loop
    End If
    NV_Win32ErrorText = text
End Function

Public Sub NV_CheckHR(ByVal hr As Long, ByVal operation As String)
    Dim detail As String
    If hr >= 0 Then Exit Sub
    detail = NV_Win32ErrorText(hr)
    If Len(detail) > 0 Then detail = vbCrLf & detail
    Err.Raise hr, "RNAssistant.Native", operation & " failed (HRESULT " & NV_HResultText(hr) & ")." & detail
End Sub

Private Sub NV_RaiseLastError(ByVal operation As String, ByVal code As Long)
    Dim detail As String
    detail = NV_Win32ErrorText(code)
    Err.Raise vbObjectError + 3102, "RNAssistant.Native", _
        operation & " failed (Win32 " & CStr(code) & ")." & vbCrLf & detail
End Sub

Public Function NV_AbsolutePath(ByVal value As String) As String
    Dim buffer As String, count As Long, errorCode As Long, absolute As Boolean
    If InStr(1, value, vbNullChar, vbBinaryCompare) <> 0 Then
        Err.Raise 5, "RNAssistant.Native", "A path cannot contain a NUL character."
    End If
    If Len(value) >= 3 Then
        absolute = (Mid$(value, 2, 2) = ":\" And _
            UCase$(Left$(value, 1)) >= "A" And UCase$(Left$(value, 1)) <= "Z")
    End If
    If Left$(value, 2) = "\\" Then absolute = True
    If Not absolute Then Err.Raise 5, "RNAssistant.Native", "An absolute Windows path is required: " & value
    count = NV_GetFullPathNameW(StrPtr(value), 0, 0, 0)
    errorCode = NV_GetLastError()
    If count = 0 Then NV_RaiseLastError "GetFullPathNameW", errorCode
    If count > 32768 Then Err.Raise 5, "RNAssistant.Native", "The path is too long."
    buffer = String$(count, vbNullChar)
    count = NV_GetFullPathNameW(StrPtr(value), Len(buffer), StrPtr(buffer), 0)
    errorCode = NV_GetLastError()
    If count = 0 Then NV_RaiseLastError "GetFullPathNameW", errorCode
    If count >= Len(buffer) Then Err.Raise 5, "RNAssistant.Native", "The path was truncated."
    NV_AbsolutePath = Left$(buffer, count)
End Function

Private Function NV_ModulePath(ByVal moduleHandle As LongPtr) As String
    Dim buffer As String, count As Long, errorCode As Long
    If moduleHandle = 0 Then Exit Function
    buffer = String$(32768, vbNullChar)
    count = NV_GetModuleFileNameW(moduleHandle, StrPtr(buffer), Len(buffer))
    errorCode = NV_GetLastError()
    If count = 0 Then NV_RaiseLastError "GetModuleFileNameW", errorCode
    If count >= Len(buffer) Then Err.Raise 5, "RNAssistant.Native", "The loaded module path was truncated."
    NV_ModulePath = Left$(buffer, count)
End Function

Public Function NV_LoaderHandle() As LongPtr
    Dim moduleName As String
    NV_RequireVba7
    moduleName = NV_LOADER_NAME
    NV_LoaderHandle = NV_GetModuleHandleW(StrPtr(moduleName))
End Function

Public Function NV_LoaderIsLoaded() As Boolean
    NV_LoaderIsLoaded = (NV_LoaderHandle() <> 0)
End Function

Public Function NV_LoadedLoaderPath() As String
    NV_LoadedLoaderPath = NV_ModulePath(NV_LoaderHandle())
End Function

Public Sub NV_RequirePeArchitecture(ByVal fileName As String)
    Dim fileHandle As LongPtr, fileSize As NV_LARGE_INTEGER
    Dim size As Long, offset As Long, bytesRead As Long, errorCode As Long, ignored As Long
    Dim dos(0 To 63) As Byte, pe(0 To 25) As Byte
    Dim e As Long, d As String, s As String
    NV_RequireVba7
    fileName = NV_AbsolutePath(fileName)
    On Error GoTo Failed
    fileHandle = NV_CreateFileW(StrPtr(fileName), &H80000000, 7, 0, 3, &H80, 0)
    errorCode = NV_GetLastError()
    If fileHandle = -1 Then
        fileHandle = 0
        NV_RaiseLastError "CreateFileW(" & fileName & ")", errorCode
    End If
    If NV_GetFileSizeEx(fileHandle, fileSize) = 0 Then
        errorCode = NV_GetLastError()
        NV_RaiseLastError "GetFileSizeEx", errorCode
    End If
    If fileSize.HighPart <> 0 Or fileSize.LowPart < 0 Then
        Err.Raise 5, "RNAssistant.Native", "The selected loader file is unexpectedly large."
    End If
    size = fileSize.LowPart
    If size < 64 Then Err.Raise 5, "RNAssistant.Native", "The loader file has no complete DOS header."
    If NV_ReadFile(fileHandle, dos(0), 64, bytesRead, 0) = 0 Then
        errorCode = NV_GetLastError()
        NV_RaiseLastError "ReadFile(DOS header)", errorCode
    End If
    If bytesRead <> 64 Then Err.Raise 5, "RNAssistant.Native", "The DOS header was truncated."
    If dos(0) <> &H4D Or dos(1) <> &H5A Then
        Err.Raise 5, "RNAssistant.Native", "The loader is not a PE file (MZ signature missing)."
    End If
    NV_CopyMemory offset, dos(60), 4
    If offset < 64 Or offset > size - 26 Then
        Err.Raise 5, "RNAssistant.Native", "The loader has an invalid PE header offset."
    End If
    If NV_SetFilePointer(fileHandle, offset, 0, 0) <> offset Then
        errorCode = NV_GetLastError()
        NV_RaiseLastError "SetFilePointer(PE header)", errorCode
    End If
    If NV_ReadFile(fileHandle, pe(0), 26, bytesRead, 0) = 0 Then
        errorCode = NV_GetLastError()
        NV_RaiseLastError "ReadFile(PE header)", errorCode
    End If
    If bytesRead <> 26 Then Err.Raise 5, "RNAssistant.Native", "The PE header was truncated."
    ignored = NV_CloseHandle(fileHandle)
    fileHandle = 0
    If pe(0) <> &H50 Or pe(1) <> &H45 Or pe(2) <> 0 Or pe(3) <> 0 Then
        Err.Raise 5, "RNAssistant.Native", "The loader has an invalid PE signature."
    End If
    If pe(4) + CLng(pe(5)) * 256 <> NV_PE_MACHINE Then
        Err.Raise 5, "RNAssistant.Native", "Select the " & NV_Architecture() & " WebView2Loader.dll matching Excel, not Windows bitness."
    End If
    If pe(20) + CLng(pe(21)) * 256 < 2 Or pe(24) + CLng(pe(25)) * 256 <> NV_PE_MAGIC Then
        Err.Raise 5, "RNAssistant.Native", "The loader optional header does not match Excel " & NV_Architecture() & "."
    End If
    If (pe(23) And &H20) = 0 Then Err.Raise 5, "RNAssistant.Native", "The selected PE image is not a DLL."
    Exit Sub
Failed:
    e = Err.Number: d = Err.Description: s = Err.Source
    On Error Resume Next
    If fileHandle <> 0 Then ignored = NV_CloseHandle(fileHandle)
    On Error GoTo 0
    Err.Raise e, s, d
End Sub

Public Function NV_LoadLoader(ByVal fullDllPath As String) As LongPtr
    Dim requested As String, existingPath As String, existing As LongPtr
    Dim loaded As LongPtr, pinned As LongPtr, createProc As LongPtr, versionProc As LongPtr
    Dim errorCode As Long, ignored As Long, e As Long, d As String, s As String
    NV_RequireVba7
    requested = NV_AbsolutePath(fullDllPath)
    If StrComp(Mid$(requested, InStrRev(requested, "\") + 1), NV_LOADER_NAME, vbTextCompare) <> 0 Then
        Err.Raise 5, "RNAssistant.Native", "The configured file must be WebView2Loader.dll."
    End If
    existing = NV_LoaderHandle()
    If existing <> 0 Then
        existingPath = NV_AbsolutePath(NV_ModulePath(existing))
        If StrComp(existingPath, requested, vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 3103, "RNAssistant.Native", _
                "A different WebView2Loader.dll is already loaded in Excel:" & vbCrLf & _
                existingPath & vbCrLf & "Requested: " & requested & vbCrLf & _
                "Restart Excel before changing loader paths."
        End If
    End If
    NV_RequirePeArchitecture requested
    On Error GoTo Failed
    ' An absolute path and per-load search flags; no SetDllDirectory or PATH edit.
    loaded = NV_LoadLibraryExW(StrPtr(requested), 0, NV_LOAD_DLL_DIRECTORY Or NV_LOAD_SYSTEM32)
    errorCode = NV_GetLastError()
    If loaded = 0 Then NV_RaiseLastError "LoadLibraryExW(" & requested & ")", errorCode
    existingPath = NV_AbsolutePath(NV_ModulePath(loaded))
    If StrComp(existingPath, requested, vbTextCompare) <> 0 Then
        Err.Raise 5, "RNAssistant.Native", "Windows loaded the loader from another path: " & existingPath
    End If
    createProc = NV_GetProcAddress(loaded, "CreateCoreWebView2EnvironmentWithOptions")
    errorCode = NV_GetLastError()
    If createProc = 0 Then NV_RaiseLastError "GetProcAddress(CreateCoreWebView2EnvironmentWithOptions)", errorCode
    versionProc = NV_GetProcAddress(loaded, "GetAvailableCoreWebView2BrowserVersionString")
    errorCode = NV_GetLastError()
    If versionProc = 0 Then NV_RaiseLastError "GetProcAddress(GetAvailableCoreWebView2BrowserVersionString)", errorCode
    ' HMODULE is this image's base address, even if an export is forwarded.
    ' Pin this exact module. The OS pin also survives VBA Reset.
    If NV_GetModuleHandleExW(NV_PIN_FROM_ADDRESS, loaded, pinned) = 0 Then
        errorCode = NV_GetLastError()
        NV_RaiseLastError "GetModuleHandleExW(PIN)", errorCode
    End If
    mLoader = loaded
    mCreateEnvironment = createProc
    mGetVersion = versionProc
    ' Balance our LoadLibrary reference; the OS process-lifetime pin remains.
    ignored = NV_FreeLibrary(loaded)
    loaded = 0
    NV_LoadLoader = mLoader
    Exit Function
Failed:
    e = Err.Number: d = Err.Description: s = Err.Source
    On Error Resume Next
    If loaded <> 0 Then ignored = NV_FreeLibrary(loaded)
    On Error GoTo 0
    Err.Raise e, s, d
End Function

Public Function NV_GetRuntimeVersion(Optional ByVal browserFolder As String = "") As String
    Dim folderPointer As LongPtr, versionPointer As LongPtr
    Dim e As Long, d As String, s As String
    If mLoader = 0 Or mGetVersion = 0 Then
        Err.Raise 5, "RNAssistant.Native", "Call NV_LoadLoader before querying the WebView2 Runtime."
    End If
    If Len(browserFolder) > 0 Then
        browserFolder = NV_AbsolutePath(browserFolder)
        folderPointer = StrPtr(browserFolder)
    End If
    On Error GoTo Failed
    NV_CheckHR NV_CallAddress(mGetVersion, CLngPtr(folderPointer), CLngPtr(VarPtr(versionPointer))), _
        "GetAvailableCoreWebView2BrowserVersionString"
    If versionPointer = 0 Then Err.Raise NV_E_POINTER, "RNAssistant.Native", "The Runtime version pointer is null."
    NV_GetRuntimeVersion = NV_ReadUtf16(versionPointer, 1024)
    NV_FreeCoTaskMem versionPointer
    Exit Function
Failed:
    e = Err.Number: d = Err.Description: s = Err.Source
    NV_FreeCoTaskMem versionPointer
    Err.Raise e, s, d
End Function

Public Function NV_CreateEnvironment(ByVal browserFolder As String, ByVal userDataFolder As String, _
                                     ByVal optionsPointer As LongPtr, ByVal handlerPointer As LongPtr) As Long
    Dim folderPointer As LongPtr
    If mLoader = 0 Or mCreateEnvironment = 0 Then
        Err.Raise 5, "RNAssistant.Native", "Call NV_LoadLoader before creating the WebView2 environment."
    End If
    If handlerPointer = 0 Then Err.Raise 91, "RNAssistant.Native", "The environment completion handler is null."
    If Len(browserFolder) > 0 Then
        browserFolder = NV_AbsolutePath(browserFolder)
        folderPointer = StrPtr(browserFolder)
    End If
    userDataFolder = NV_AbsolutePath(userDataFolder)
    NV_CreateEnvironment = NV_CallAddress(mCreateEnvironment, CLngPtr(folderPointer), _
        CLngPtr(StrPtr(userDataFolder)), CLngPtr(optionsPointer), CLngPtr(handlerPointer))
End Function

' RECT is passed BY VALUE in the SDK. x64 passes an aligned address; x86
' places all four 32-bit fields on the stack (in their original order).
Public Sub NV_SetControllerBounds(ByVal controller As LongPtr, ByRef rect As NW_RECT)
#If Win64 Then
    Dim buffer(0 To 31) As Byte, aligned As LongPtr
    aligned = (VarPtr(buffer(0)) + 15) And Not CLngPtr(15)
    NV_CopyMemory ByVal aligned, rect, 16
    NV_CheckHR NV_Call(controller, WV_CONTROLLER_PUT_BOUNDS, CLngPtr(aligned)), "Controller.put_Bounds"
#Else
    NV_CheckHR NV_Call(controller, WV_CONTROLLER_PUT_BOUNDS, _
        CLng(rect.Left), CLng(rect.Top), CLng(rect.Right), CLng(rect.Bottom)), "Controller.put_Bounds"
#End If
End Sub

' EventRegistrationToken is always eight bytes. Currency is STORAGE ONLY:
' native add_Event writes its raw bits; do not CCur/CLng or multiply/divide it.
' x64 passes the aggregate as one 64-bit integer; x86 uses two stack DWORDs.
Public Function NV_RemoveEvent(ByVal instance As LongPtr, ByVal slot As Long, _
                               ByRef token As Currency) As Long
#If Win64 Then
    Dim rawToken As LongLong
    NV_CopyMemory rawToken, token, 8
    NV_RemoveEvent = NV_Call(instance, slot, CLngLng(rawToken))
#Else
    Dim words(0 To 1) As Long
    NV_CopyMemory words(0), token, 8
    NV_RemoveEvent = NV_Call(instance, slot, CLng(words(0)), CLng(words(1)))
#End If
End Function
