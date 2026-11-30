Attribute VB_Name = "RN_Core_Hash"
Option Explicit

Private Declare PtrSafe Function AR_CryptAcquireContextW Lib "advapi32.dll" Alias "CryptAcquireContextW" (ByRef provider As LongPtr, ByVal container As LongPtr, ByVal providerName As LongPtr, ByVal providerType As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CryptCreateHash Lib "advapi32.dll" Alias "CryptCreateHash" (ByVal provider As LongPtr, ByVal algorithm As Long, ByVal key As LongPtr, ByVal flags As Long, ByRef hash As LongPtr) As Long
Private Declare PtrSafe Function AR_CryptHashData Lib "advapi32.dll" Alias "CryptHashData" (ByVal hash As LongPtr, ByVal bytes As LongPtr, ByVal count As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CryptGetHashParam Lib "advapi32.dll" Alias "CryptGetHashParam" (ByVal hash As LongPtr, ByVal parameter As Long, ByRef bytes As Byte, ByRef count As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function AR_CryptDestroyHash Lib "advapi32.dll" Alias "CryptDestroyHash" (ByVal hash As LongPtr) As Long
Private Declare PtrSafe Function AR_CryptReleaseContext Lib "advapi32.dll" Alias "CryptReleaseContext" (ByVal provider As LongPtr, ByVal flags As Long) As Long

Private Const RN_CALG_SHA_256 As Long = 32780  ' ALG_ID 0x0000800C

Public Function RN_TextHash(ByVal value As String) As String
    Dim provider As LongPtr, hash As LongPtr, bytes(0 To 31) As Byte
    Dim lastError As Long
    Dim count As Long, i As Long, result As String, code As Long, description As String
    On Error GoTo Failed
    If AR_CryptAcquireContextW(provider, 0, 0, 24, &HF0000000) = 0 Then Err.Raise 5, , "Cannot acquire the Windows SHA-256 provider."
    If AR_CryptCreateHash(provider, RN_CALG_SHA_256, 0, 0, hash) = 0 Then
        lastError = Err.LastDllError
        Err.Raise 5, "RN_TextHash", "Cannot create SHA-256 hash (Win32 0x" & Hex$(lastError) & ")."
    End If
    If LenB(value) > 0 Then
        If AR_CryptHashData(hash, StrPtr(value), LenB(value), 0) = 0 Then Err.Raise 5, , "Cannot hash text."
    End If
    count = 32
    If AR_CryptGetHashParam(hash, 2, bytes(0), count, 0) = 0 Then Err.Raise 5, , "Cannot read text hash."
    If count <> 32 Then Err.Raise 5, , "Unexpected SHA-256 size."
    For i = 0 To 31
        result = result & LCase$(Right$("0" & Hex$(bytes(i)), 2))
    Next i
    AR_CryptDestroyHash hash: hash = 0
    AR_CryptReleaseContext provider, 0: provider = 0
    RN_TextHash = result
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    If hash <> 0 Then AR_CryptDestroyHash hash
    If provider <> 0 Then AR_CryptReleaseContext provider, 0
    Err.Raise code, "RN_TextHash", description
End Function
