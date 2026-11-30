Attribute VB_Name = "RN_Test_Review"
Option Explicit

Public Sub RN_ReviewCheck_x86()
    CheckReview "x86"
End Sub

Public Sub RN_ReviewCheck_x64()
    CheckReview "x64"
End Sub

Private Sub CheckReview(ByVal expected As String)
    Dim book As Excel.Workbook, component As String, report As String, phase As String
    Dim list As Object, original As Object, result As Object, reread As Object, marker As String
    If expected <> NV_Architecture() Then
        MsgBox "NOT RUN. Choose RN_ReviewCheck_" & NV_Architecture(), vbInformation, "RNow"
        Exit Sub
    End If
    On Error GoTo Failed
    phase = "temporary workbook": Set book = Application.Workbooks.Add(xlWBATWorksheet)
    component = book.Worksheets(1).CodeName
    phase = "VBProject access": Set list = RN_VbaModules(book)
    phase = "code snapshot": Set original = RN_VbaRead(book, component)
    marker = "' RNow review check"
    If Len(original.Item("text")) > 0 Then marker = vbLf & marker
    phase = "approved comment edit"
    Set result = RN_VbaWrite(book, component, marker, original.Item("revision"), Len(original.Item("text")), 0)
    Set reread = RN_VbaRead(book, component)
    If reread.Item("text") <> original.Item("text") & marker Then Err.Raise 5, , "Read-back mismatch."
    If reread.Item("revision") <> result.Item("revision") Then Err.Raise 5, , "Revision mismatch."
    report = "PASS source capture, approved edit, read-back" & vbCrLf & component & " / " & list.Item("items").Count & " components"
    GoTo Finish
Failed:
    report = "FAIL " & phase & vbCrLf & Err.Description
    If Err.Source = "RN_BRIDGE:ACCESS_DENIED" Or Err.Source = "RN_BRIDGE:CANCELLED" Then report = "NOT RUN " & phase & vbCrLf & Err.Description
Finish:
    On Error Resume Next
    If Not book Is Nothing Then book.Close SaveChanges:=False
    MsgBox report, vbInformation, "RNow " & RN_VERSION & " / Excel " & NV_Architecture()
End Sub
