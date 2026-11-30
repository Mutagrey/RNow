Attribute VB_Name = "RN_Excel_Entry"
Option Explicit

Public Sub RN_ShowApp()
    Dim book As Excel.Workbook
    On Error GoTo Failed
    If HostIsRunning() Then Exit Sub
    RN_SettingsLoad ThisWorkbook.Path
    Set book = ActiveDataBook()
    RunSelected book, "", "default", RN_ALLOW_WRITE
    Exit Sub
Failed:
    ShowFailure "RN WebShell", Err.Number, Err.Description
End Sub

Public Sub RN_ShowWorkbookApp()
    Dim book As Excel.Workbook, path As String
    On Error GoTo Failed
    If HostIsRunning() Then Exit Sub
    RN_SettingsLoad ThisWorkbook.Path
    Set book = ActiveDataBook()
    If Len(book.Path) = 0 Then Err.Raise 5, , "Save the workbook first, or use RN_OpenAppFolder."
    path = RN_ExpandPath(RN_WORKBOOK_APP_DIRECTORY, book.Path)
    RunSelected book, path, "workspace", RN_ALLOW_PROJECT_WRITE
    Exit Sub
Failed:
    ShowFailure "Workbook application", Err.Number, Err.Description
End Sub

Public Sub RN_OpenAppFolder()
    Dim book As Excel.Workbook, picker As Object, path As String
    On Error GoTo Failed
    If HostIsRunning() Then Exit Sub
    RN_SettingsLoad ThisWorkbook.Path
    Set book = ActiveDataBook()
    Set picker = Application.FileDialog(4) ' msoFileDialogFolderPicker
    picker.Title = "Open a trusted HTML application folder"
    picker.AllowMultiSelect = False
    If picker.Show <> -1 Then Exit Sub
    path = CStr(picker.SelectedItems(1))
    RunSelected book, path, "selected", RN_ALLOW_PROJECT_WRITE
    Exit Sub
Failed:
    ShowFailure "Open application", Err.Number, Err.Description
End Sub

Private Function ActiveDataBook() As Excel.Workbook
    Dim book As Excel.Workbook
    Set book = Application.ActiveWorkbook
    If book Is Nothing Then Err.Raise 91, "RN WebShell", "Open and activate a workbook first."
    If book.IsAddin Then Err.Raise 5, "RN WebShell", "Activate a data workbook, not the add-in."
    Set ActiveDataBook = book
End Function

Private Sub RunSelected(ByVal book As Excel.Workbook, ByVal folder As String, ByVal sourceKind As String, ByVal grantWrite As Boolean)
    Dim config As RN_HostConfig
    On Error GoTo Failed
    If HostIsRunning() Then Exit Sub
    RN_JsonSelfCheck
    RN_LoadConfig config, folder, sourceKind, grantWrite
    HostRun config, book
    Exit Sub
Failed:
    ShowFailure "RN WebShell", Err.Number, Err.Description
End Sub

Public Sub RN_CloseApp()
    HostRequestClose
End Sub

Public Sub RN_Diagnostics()
    Dim config As RN_HostConfig, report As String, path As String
    On Error GoTo Failed
    If HostIsRunning() Then Err.Raise 5, , "Close the app before running diagnostics."
    RN_SettingsLoad ThisWorkbook.Path
    path = RN_ExpandPath(RN_ConfiguredLoaderPath(), ThisWorkbook.Path)
    NV_LoadLoader path
    report = "RN WebShell " & RN_VERSION & vbCrLf & _
        "Excel " & NV_Architecture() & " / pointers " & CStr(NV_PTR_BYTES) & " bytes" & vbCrLf & _
        "Config: " & RN_SettingsSource() & vbCrLf & _
        "Loader: " & NV_LoadedLoaderPath() & vbCrLf & _
        "Runtime: " & NV_GetRuntimeVersion(RN_BROWSER_EXECUTABLE_FOLDER) & vbCrLf
    RN_JsonSelfCheck
    RN_LoadConfig config
    report = report & "App: " & config.ContentFolder & vbCrLf & _
        "Entry: " & config.EntryFile & vbCrLf & _
        "Origin: " & config.Origin & vbCrLf & _
        "Profile: " & config.UserDataFolder & vbCrLf & _
        "JSON: passed. Window: modal." & vbCrLf & _
        "Run RN_ConfigSelfCheck, RN_NativeSelfCheck and RN_BridgeSelfCheck before RN_ShowApp."
    RN_Log report
    MsgBox report, vbInformation, "Native diagnostics"
    Exit Sub
Failed:
    report = report & vbCrLf & CStr(Err.Number) & ": " & Err.Description
    RN_Log report
    MsgBox report, vbExclamation, "Native diagnostics"
End Sub

Public Sub RN_OnWorkbookBeforeClose(ByRef cancel As Boolean)
    If HostIsRunning() Then
        cancel = True
        HostRequestClose
    End If
End Sub

Private Sub ShowFailure(ByVal title As String, ByVal number As Long, ByVal description As String)
    RN_Log CStr(number) & ": " & description
    MsgBox CStr(number) & ": " & description, vbExclamation, title
End Sub
