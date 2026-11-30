VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RN_Core_FileLease"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mBinding As String
Private mFile As LongPtr
Private mPins As Collection
Private mPath As String, mStage As String, mExpected As String
Private mSize As Long, mCursor As Long, mLastUse As Double
Private mWrite As Boolean

Friend Property Get Binding() As String
    Binding = mBinding
End Property

Friend Function Start(ByVal bindingId As String, ByVal path As String, ByVal writing As Boolean, ByVal expected As String, ByVal size As Long) As Object
    Dim result As Object, candidate As String
    mBinding = bindingId
    Set mPins = RN_PinDirectory(RN_ParentPath(path))
    mPath = path: mWrite = writing: mLastUse = RN_Ticks()
    If writing Then
        If size < 0 Or size > RN_FILE_LIMIT Then RN_ResourceError "LIMIT_EXCEEDED", "Invalid file size."
        If RN_FileRevision(path) <> expected Then RN_ResourceError "CONFLICT", "The file has changed."
        mSize = size: mExpected = expected
        candidate = RN_JoinPath(RN_ParentPath(path), ".rnow-" & RN_NewIdentity() & ".tmp")
        mFile = RN_CreateStage(candidate): mStage = candidate
    Else
        mFile = RN_OpenFileRead(path, mExpected, mSize)
    End If
    Set result = JsonObject()
    result.Add "size", mSize: result.Add "revision", mExpected: result.Add "chunkSize", RN_CHUNK_BYTES
    Set Start = result
End Function

Friend Function Expired() As Boolean
    Expired = RN_ElapsedMs(mLastUse) > 120000#
End Function

' The resource callback moves at most one bounded chunk on a pre-authorized handle.
Friend Function Transfer(ByVal verb As String, ByVal offset As Long, ByVal inputStream As LongPtr) As LongPtr
    Dim count As Long, got As Long, extra As Long, tail As Byte, bytes() As Byte, hr As Long
    If mFile = 0 Or Expired() Or offset <> mCursor Then RN_ResourceError "STALE_CURSOR", "Cursor expired or out of order."
    count = mSize - mCursor
    If count > RN_CHUNK_BYTES Then count = RN_CHUNK_BYTES
    If count < 1 Then RN_ResourceError "STALE_CURSOR", "Transfer is complete."
    ReDim bytes(0 To count - 1)
    If mWrite Then
        If verb <> "PUT" Or inputStream = 0 Then RN_ResourceError "INVALID_PARAMS", "Expected a byte chunk."
        Do While got < count
            extra = 0
            hr = NV_Call(inputStream, 3, CLngPtr(VarPtr(bytes(got))), CLng(count - got), CLngPtr(VarPtr(extra)))
            If hr < 0 Or extra < 1 Or extra > count - got Then RN_ResourceError "INVALID_PARAMS", "Invalid chunk size."
            got = got + extra
        Loop
        extra = 0
        hr = NV_Call(inputStream, 3, CLngPtr(VarPtr(tail)), CLng(1), CLngPtr(VarPtr(extra)))
        If hr < 0 Or extra <> 0 Then RN_ResourceError "INVALID_PARAMS", "Overlong chunk."
        RN_FilePut mFile, VarPtr(bytes(0)), count
    Else
        If verb <> "GET" Then RN_ResourceError "INVALID_PARAMS", "Expected a byte read."
        RN_FileGet mFile, VarPtr(bytes(0)), count
        Transfer = RN_MemoryStream(VarPtr(bytes(0)), count)
        If Transfer = 0 Then Err.Raise 7
    End If
    mCursor = mCursor + count: mLastUse = RN_Ticks()
End Function

Friend Function Publish() As Object
    Dim gate As LongPtr, flags As Long, code As Long, message As String, source As String
    Dim result As Object, published As Boolean, revision As String, held As LongPtr, length As Long
    On Error GoTo Failed
    If Not mWrite Or mFile = 0 Or Expired() Or mCursor <> mSize Then RN_ResourceError "INCOMPLETE", "Incomplete or expired write."
    gate = RN_CreateFileNew(RN_JoinPath(RN_ParentPath(mPath), ".rnow-write.lock"), True)
    If RN_FileRevision(mPath) <> mExpected Then RN_ResourceError "CONFLICT", "Another writer published first."
    RN_FlushFile mFile
    RN_KeepStage mFile
    RN_CloseFileHandle mFile
    flags = 8
    If mExpected <> "missing" Then flags = flags Or 1
    If RN_MoveFile(StrPtr(mStage), StrPtr(mPath), flags) = 0 Then RN_ResourceError "BUSY", "Could not publish the staged file."
    published = True: mStage = ""
    held = RN_OpenFileRead(mPath, revision, length)
    Set result = JsonObject(): result.Add "revision", revision: result.Add "size", length
    Set Publish = result
    RN_CloseFileHandle held: RN_CloseFileHandle gate
    Exit Function
Failed:
    code = Err.Number: source = Err.Source: message = Err.Description
    RN_CloseFileHandle held: RN_CloseFileHandle gate
    If published Then RN_ResourceError "WRITE_OUTCOME_UNKNOWN", "Read the file again."
    Err.Raise code, source, message
End Function

Friend Sub Dispose()
    On Error Resume Next
    RN_CloseFileHandle mFile
    If Len(mStage) > 0 Then Kill mStage
    mStage = ""
    RN_Unpin mPins
End Sub

Private Sub Class_Terminate()
    Dispose
End Sub
