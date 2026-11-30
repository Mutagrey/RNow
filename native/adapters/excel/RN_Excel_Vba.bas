Attribute VB_Name = "RN_Excel_Vba"
Option Explicit

Private Function ProjectFor(ByVal book As Excel.Workbook) As Object
    Dim project As Object, protection As Long
    On Error GoTo Denied
    Set project = book.VBProject
    protection = project.Protection
    On Error GoTo 0
    If protection <> 0 Then RN_ResourceError "ACCESS_DENIED", "The VBA project is locked."
    Set ProjectFor = project
    Exit Function
Denied:
    RN_ResourceError "ACCESS_DENIED", "Excel denied VBProject access. Use an exported source folder or check Trust Center."
End Function

Public Function RN_VbaModules(ByVal book As Excel.Workbook) As Object
    Dim project As Object, component As Object, rows As New Collection, row As Object, result As Object
    Set project = ProjectFor(book)
    For Each component In project.VBComponents
        Select Case CLng(component.Type)
            Case 1, 2, 3, 100
                Set row = JsonObject(): row.Add "name", CStr(component.Name): row.Add "type", CLng(component.Type)
                rows.Add row
            Case Else: RN_ResourceError "UNSUPPORTED", "The project contains an unsupported component type."
        End Select
    Next component
    Set result = JsonObject(): result.Add "items", rows: Set RN_VbaModules = result
End Function

Private Function VisibleCode(ByVal codeModule As Object) As String
    Dim count As Long, value As String
    count = codeModule.CountOfLines
    If count > 0 Then value = codeModule.Lines(1, count)
    VisibleCode = Replace(value, vbCrLf, vbLf)
    If Len(VisibleCode) > 4194304 Then RN_ResourceError "LIMIT_EXCEEDED", "Module exceeds 4 Mi characters. Choose exported source."
End Function

Public Function RN_VbaRead(ByVal book As Excel.Workbook, ByVal moduleName As String, Optional ByVal offset As Long = 0, Optional ByVal expected As String = "") As Object
    Dim project As Object, component As Object, value As String, result As Object
    Set project = ProjectFor(book): Set component = project.VBComponents.Item(moduleName)
    value = VisibleCode(component.CodeModule)
    Dim revision As String, chunk As String, last As Long
    revision = RN_TextHash(value)
    If Len(expected) > 0 And expected <> revision Then RN_ResourceError "CONFLICT", "Module changed while reading."
    If offset < 0 Or offset > Len(value) Then RN_ResourceError "INVALID_PARAMS", "Invalid module offset."
    chunk = Mid$(value, offset + 1, 100000)
    If Len(chunk) > 0 And offset + Len(chunk) < Len(value) Then
        last = AscW(Right$(chunk, 1)) And &HFFFF&
        If last >= 55296 And last <= 56319 Then chunk = Left$(chunk, Len(chunk) - 1)
    End If
    Set result = JsonObject(): result.Add "text", chunk: result.Add "size", Len(value): result.Add "revision", revision
    Set RN_VbaRead = result
End Function

Private Function HasDeclaration(ByVal lineText As String) As Boolean
    Dim part As Variant, lower As String
    lower = " " & LCase$(Trim$(Replace(lineText, vbTab, " "))) & " "
    For Each part In Array(" sub ", " function ", " property ", " attribute ", " declare ")
        If InStr(lower, CStr(part)) > 0 Then HasDeclaration = True: Exit Function
    Next part
End Function

Public Function RN_VbaWrite(ByVal book As Excel.Workbook, ByVal moduleName As String, ByVal inserted As String, ByVal expected As String, ByVal start As Long, ByVal count As Long, Optional ByVal checkOnly As Boolean = False) As Object
    Dim project As Object, component As Object, cm As Object, old As String, value As String, result As Object
    Dim before As Variant, after As Variant, first As Long, tail As Long, n As Long, m As Long
    Dim removeCount As Long, addCount As Long, i As Long, extra As String, overlap As Long
    Dim replacements As Long, dispatched As Boolean, number As Long, source As String, message As String
    On Error GoTo Failed
    If book.IsAddin Or book Is ThisWorkbook Or book.ReadOnly Then RN_ResourceError "WRITE_DISABLED", "Choose a writable data workbook."
    If InStr(inserted, vbCr) > 0 Then RN_ResourceError "INVALID_PARAMS", "Use LF in live module text."
    If Not checkOnly Then
      If MsgBox("Apply reviewed changes to " & book.Name & " / " & moduleName & "?", vbYesNo Or vbDefaultButton2, "RNow") <> vbYes Then RN_ResourceError "CANCELLED", "Edit cancelled."
    End If
    Set project = ProjectFor(book): Set component = project.VBComponents.Item(moduleName): Set cm = component.CodeModule
    old = VisibleCode(cm)
    If RN_TextHash(old) <> expected Then RN_ResourceError "CONFLICT", "The module changed after capture."
    If start < 0 Or count < 0 Or start + count > Len(old) Then RN_ResourceError "INVALID_PARAMS", "Invalid source span."
    value = Left$(old, start) & inserted & Mid$(old, start + count + 1)
    If Len(value) > 4194304 Then RN_ResourceError "LIMIT_EXCEEDED", "Updated module exceeds 4 Mi characters."
    If old <> value Then
        before = Split(old, vbLf): after = Split(value, vbLf)
        If Len(old) > 0 Then n = UBound(before) + 1
        If Len(value) > 0 Then m = UBound(after) + 1
        Do While first < n And first < m
            If before(first) <> after(first) Then Exit Do
            first = first + 1
        Loop
        Do While tail < n - first And tail < m - first
            If before(n - tail - 1) <> after(m - tail - 1) Then Exit Do
            tail = tail + 1
        Loop
        removeCount = n - first - tail: addCount = m - first - tail
        overlap = removeCount: If overlap > addCount Then overlap = addCount
        For i = 0 To removeCount - 1
            If i < overlap Then
                If before(first + i) <> after(first + i) Then replacements = replacements + 1
            End If
            If HasDeclaration(CStr(before(first + i))) Then
                If i >= overlap Then RN_ResourceError "INVALID_PARAMS", "Edit procedure declarations in exported source."
                If before(first + i) <> after(first + i) Then RN_ResourceError "INVALID_PARAMS", "Edit procedure declarations in exported source."
            End If
        Next i
        If replacements > 128 Then RN_ResourceError "INVALID_PARAMS", "Choose smaller edits or use exported source for bulk rewrites."
        If checkOnly Then Set RN_VbaWrite = JsonObject(): Exit Function
        For i = 0 To overlap - 1
            If before(first + i) <> after(first + i) Then
                dispatched = True: cm.ReplaceLine first + i + 1, CStr(after(first + i))
            End If
        Next i
        If removeCount > overlap Then dispatched = True: cm.DeleteLines first + overlap + 1, removeCount - overlap
        If addCount > overlap Then
            For i = overlap To addCount - 1
                If i > overlap Then extra = extra & vbCrLf
                extra = extra & CStr(after(first + i))
            Next i
            dispatched = True: cm.InsertLines first + overlap + 1, extra
        End If
    End If
    If VisibleCode(cm) <> value Then RN_ResourceError "WRITE_UNCERTAIN", "Read the module again. The VBE retained different text."
    Set result = JsonObject(): result.Add "revision", RN_TextHash(value): Set RN_VbaWrite = result
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: message = Err.Description
    If dispatched Then RN_ResourceError "WRITE_UNCERTAIN", message
    Err.Raise number, source, message
End Function
