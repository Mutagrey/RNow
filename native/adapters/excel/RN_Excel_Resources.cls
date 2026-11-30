VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RN_Excel_Resources"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mItems As Object, mBooks As Object
Private mHistory As String
Private mDefault As String, mRoot As String
Private mBookRead As Boolean, mBookWrite As Boolean, mFileRead As Boolean, mFileWrite As Boolean

Friend Sub Initialize(ByVal book As Excel.Workbook, ByRef config As RN_HostConfig)
    Set mItems = JsonObject(): Set mBooks = JsonObject()
    mBookRead = config.AllowRead: mBookWrite = config.AllowWrite
    mFileRead = config.FilesRead: mFileWrite = config.FilesWrite: mRoot = config.ContentFolder
    If mBookRead Then mDefault = BindWorkbook(book, mBookWrite)
End Sub

Friend Property Get DefaultId() As String
    DefaultId = mDefault
End Property

Friend Function BindWorkbook(ByVal book As Excel.Workbook, ByVal writeAccess As Boolean) As String
    Dim item As Object, id As String
    id = RN_NewIdentity()
    Set item = JsonObject(): item.Add "kind", "workbook": item.Add "name", book.Name
    item.Add "write", writeAccess: item.Add "id", id
    mItems.Add id, item: mBooks.Add id, book
    BindWorkbook = id
End Function

Friend Sub RemoveBinding(ByVal id As String)
    If Not mItems.Exists(id) Then Exit Sub
    RN_RevokeBinding id
    If mBooks.Exists(id) Then mBooks.Remove id
    mItems.Remove id
    If id = mDefault Then mDefault = ""
End Sub

Private Function ItemFor(ByVal id As String) As Object
    If Not mItems.Exists(id) Then RN_ResourceError "CLOSED", "Binding is closed."
    Set ItemFor = mItems.Item(id)
End Function

Friend Function BookFor(ByVal id As String, ByVal writing As Boolean) As Excel.Workbook
    Dim book As Excel.Workbook, bound As Excel.Workbook, item As Object
    Set item = ItemFor(id)
    If Not mBookRead Or Not mBooks.Exists(id) Then RN_ResourceError "READ_DISABLED", "Workbook access denied."
    If writing And Not (mBookWrite And item.Item("write")) Then RN_ResourceError "WRITE_DISABLED", "Read-only workbook binding."
    Set bound = mBooks.Item(id)
    For Each book In Application.Workbooks
        If book Is bound Then Set BookFor = book: Exit Function
    Next book
    RN_ResourceError "CLOSED", "The bound workbook was closed."
End Function

Friend Function Describe(ByVal id As String) As Object
    Dim item As Object, result As Object, key As Variant, book As Excel.Workbook
    Set item = ItemFor(id): Set result = JsonObject()
    For Each key In Array("id", "kind", "name", "write")
        result.Add key, item.Item(key)
    Next key
    If mBooks.Exists(id) Then
        Set book = BookFor(id, False)
        If Len(book.Path) = 0 Then
            result.Add "identity", "unsaved-" & id
        Else
            result.Add "identity", RN_TextHash("book:" & LCase$(book.FullName))
        End If
        result.Item("name") = book.Name: result.Item("write") = item.Item("write") And Not book.ReadOnly
    Else
        result.Add "identity", RN_TextHash(item.Item("kind") & ":" & LCase$(item.Item("path")))
    End If
    Set Describe = result
End Function

Friend Function HistoryBinding() As Object
    Dim path As String, item As Object
    If Not mFileRead Or Not mFileWrite Then RN_ResourceError "ACCESS_DENIED", "Chat history requires local file access."
    If Not mItems.Exists(mHistory) Then
        path = RN_ExpandPath("%LOCALAPPDATA%\RNow\review", "")
        RN_EnsureFolder RN_JoinPath(path, "snapshots")
        mHistory = RN_NewIdentity(): Set item = JsonObject()
        item.Add "kind", "folder": item.Add "path", path: item.Add "id", mHistory
        item.Add "name", "Chat history": item.Add "write", True
        mItems.Add mHistory, item
    End If
    Set HistoryBinding = Describe(mHistory)
End Function

Friend Function Listing() As Object
    Dim rows As New Collection, item As Object, id As Variant, result As Object
    For Each id In mItems.Keys
        Set item = Nothing
        On Error Resume Next
        Set item = Describe(CStr(id))
        On Error GoTo 0
        If Not item Is Nothing And CStr(id) <> mHistory Then rows.Add item
    Next id
    Set result = JsonObject(): result.Add "items", rows
    Set Listing = result
End Function

Friend Function Attach(ByVal kind As String, ByVal accessMode As String, ByVal bookName As String) As Object
    Dim picker As Object, path As String, book As Excel.Workbook, candidate As Excel.Workbook, item As Object
    Dim id As String, writable As Boolean, pins As Collection, caption As String
    If mItems.Count >= 64 Then RN_ResourceError "LIMIT_EXCEEDED", "Binding limit reached."
    If accessMode <> "read" And accessMode <> "write" Then RN_ResourceError "INVALID_PARAMS", "Choose read or write."
    writable = (accessMode = "write")
    Select Case kind
        Case "workbook"
            If Not mBookRead Or (writable And Not mBookWrite) Then RN_ResourceError "ACCESS_DENIED", "Workbook grant denied."
            If Len(bookName) = 0 Then
                Set book = Application.ActiveWorkbook
            Else
                For Each candidate In Application.Workbooks
                    If StrComp(candidate.Name, bookName, vbTextCompare) = 0 Then Set book = candidate: Exit For
                Next candidate
            End If
            If book Is Nothing Then RN_ResourceError "CLOSED", "Open the workbook in this Excel process."
            If book.IsAddin Then RN_ResourceError "INVALID_PARAMS", "Choose a data workbook."
            If MsgBox("Attach " & book.Name & " for " & accessMode & " access?", vbYesNo Or vbDefaultButton2, "RNow") <> vbYes Then GoTo Cancelled
            id = BindWorkbook(book, writable)
        Case "folder", "file"
            If Not mFileRead Or (writable And Not mFileWrite) Then RN_ResourceError "ACCESS_DENIED", "File grant denied."
            If kind = "folder" Then Set picker = Application.FileDialog(4) Else Set picker = Application.FileDialog(3)
            picker.Title = "RNow - choose one " & kind & " for " & accessMode & " access"
            picker.AllowMultiSelect = False
            If picker.Show <> -1 Then GoTo Cancelled
            path = RN_ExpandPath(CStr(picker.SelectedItems(1)), "")
            If kind = "folder" Then Set pins = RN_PinDirectory(path) Else Set pins = RN_PinDirectory(RN_ParentPath(path))
            RN_Unpin pins
            id = RN_NewIdentity(): Set item = JsonObject()
            caption = Mid$(path, InStrRev(path, "\") + 1)
            If Len(caption) = 0 Then caption = path
            item.Add "name", caption: item.Add "kind", kind: item.Add "id", id
            item.Add "write", writable: item.Add "path", path
            mItems.Add id, item
        Case Else: RN_ResourceError "INVALID_PARAMS", "Unknown binding kind."
    End Select
    Set Attach = Describe(id)
    Exit Function
Cancelled:
    RN_ResourceError "CANCELLED", "Attachment cancelled."
End Function

Friend Function FilePath(ByVal id As String, ByVal relative As String, ByVal writing As Boolean, Optional ByVal folder As Boolean = False) As String
    Dim item As Object, path As String, blocked As Variant, canonical As String
    Set item = ItemFor(id)
    If Not mFileRead Or mBooks.Exists(id) Then RN_ResourceError "ACCESS_DENIED", "File read denied."
    If writing And Not (mFileWrite And item.Item("write")) Then RN_ResourceError "WRITE_DISABLED", "Read-only file binding."
    If item.Item("kind") = "file" And (folder Or Len(relative) > 0) Then RN_ResourceError "INVALID_PATH", "A single-file binding has no children."
    If item.Item("kind") = "folder" And Not folder And Len(relative) = 0 Then RN_ResourceError "INVALID_PATH", "Choose a file inside the folder."
    path = RN_ResourcePath(item.Item("path"), relative)
    If writing Then
        If InStr(path, "~") > 0 Then RN_ResourceError "INVALID_PATH", "Use the full directory and file names."
        path = RN_JoinPath(RN_PhysicalDirectory(RN_ParentPath(path)), Mid$(path, InStrRev(path, "\") + 1))
        For Each blocked In Array(mRoot, RN_CONTENT_DIRECTORY(), RN_USER_DATA_DIRECTORY(), RN_LOCAL_APPS_DIRECTORY(), RN_SettingsSource(), ThisWorkbook.FullName)
            canonical = CStr(blocked)
            If RN_FolderExists(canonical) Then
                canonical = RN_PhysicalDirectory(canonical)
            ElseIf RN_FileExists(canonical) Then
                canonical = RN_JoinPath(RN_PhysicalDirectory(RN_ParentPath(canonical)), Mid$(canonical, InStrRev(canonical, "\") + 1))
            End If
            If StrComp(path, canonical, vbTextCompare) = 0 Or RN_PathInside(path, canonical) Then RN_ResourceError "ACCESS_DENIED", "Use a separate project copy."
        Next blocked
    End If
    FilePath = path
End Function

Friend Function ListFiles(ByVal id As String, ByVal relative As String) As Object
    Dim directory As String, leaf As String, full As String, item As Object
    Dim pins As Collection, rows As New Collection, result As Object, attributes As Long
    Dim code As Long, source As String, message As String, scanned As Long
    On Error GoTo Failed
    directory = FilePath(id, relative, False, True): Set pins = RN_PinDirectory(directory)
    leaf = Dir$(RN_JoinPath(directory, "*"), vbDirectory Or vbReadOnly Or vbHidden Or vbSystem Or vbArchive)
    Do While Len(leaf) > 0
        scanned = scanned + 1
        If scanned > 1024 Then RN_ResourceError "LIMIT_EXCEEDED", "Choose a smaller directory."
        If leaf <> "." And leaf <> ".." And LCase$(Left$(leaf, 6)) <> ".rnow-" Then
            full = RN_JoinPath(directory, leaf): attributes = RN_Attributes(StrPtr(full))
            If attributes <> -1 And (attributes And &H400) = 0 Then
                If rows.Count = 512 Then RN_ResourceError "LIMIT_EXCEEDED", "Choose a smaller directory (512 entries)."
                Set item = JsonObject(): item.Add "name", leaf
                If (attributes And 16) = 0 Then item.Add "kind", "file" Else item.Add "kind", "folder"
                rows.Add item
            End If
        End If
        leaf = Dir$()
    Loop
    Set result = JsonObject(): result.Add "items", rows: Set ListFiles = result
    RN_Unpin pins
    Exit Function
Failed:
    code = Err.Number: source = Err.Source: message = Err.Description
    RN_Unpin pins
    Err.Raise code, source, message
End Function
