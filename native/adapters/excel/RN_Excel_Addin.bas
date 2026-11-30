Attribute VB_Name = "RN_Excel_Addin"
Option Explicit

Private Const MENU_TAG As String = "RNOW_NATIVE_WEBVIEW2_LAUNCH"

' Temporary built-in CommandBars controls: no Ribbon XML or VBProject access.
' Excel displays these on the Add-Ins ribbon tab. Macro entry points also work.
Public Sub RN_InstallMenu()
    Dim menu As Object
    RN_RemoveMenu
    Set menu = Application.CommandBars("Worksheet Menu Bar").Controls.Add(Type:=10, Temporary:=True)
    menu.Caption = "RNow"
    menu.Tag = MENU_TAG
    AddAction menu, "Open Studio", "RN_ShowStudio"
    AddAction menu, "Excel ranges", "RN_ShowRanges"
    AddAction menu, "Open default app", "RN_ShowApp"
    AddAction menu, "Open workbook app", "RN_ShowWorkbookApp"
    AddAction menu, "Open app folder...", "RN_OpenAppFolder"
    AddAction menu, "Install local workbench", "RN_InstallLocalApp", True
    AddAction menu, "Diagnostics", "RN_Diagnostics", True
    AddAction menu, "Check this Excel (" & NV_Architecture() & ")", "RN_SelfCheck_" & NV_Architecture()
    AddAction menu, "32 MiB WebView transfer check", "RN_StreamBrowserCheck"
    AddAction menu, "Window / cleanup check", "RN_WindowSelfCheck"
    AddAction menu, "Bridge self-check", "RN_BridgeSelfCheck"
End Sub

Private Sub AddAction(ByVal menu As Object, ByVal caption As String, _
                      ByVal macro As String, Optional ByVal beginGroup As Boolean = False)
    Dim button As Object
    Set button = menu.Controls.Add(Type:=1, Temporary:=True)
    button.Caption = caption
    button.Style = 2
    button.BeginGroup = beginGroup
    button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
End Sub

Public Sub RN_RemoveMenu()
    Dim control As Object
    Do
        Set control = Application.CommandBars("Worksheet Menu Bar").FindControl(Tag:=MENU_TAG)
        If control Is Nothing Then Exit Do
        control.Delete
    Loop
End Sub
