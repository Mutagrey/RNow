Attribute VB_Name = "RN_Excel_Values"
Option Explicit

Private Const MAX_SAFE_INTEGER As Double = 9007199254740991#

Public Function RN_JsonSelfCheck() As String
    ' Runs against the user's actual converter. It does not access a worksheet.
    Dim previous As Boolean, pass As Long, code As Long, description As String, parseError As Long
    Dim request As Object, parameters As Object, parsed As Object, parsedParameters As Object, rows As Object
    Dim matrix(1 To 2, 1 To 3) As Variant, singleCell(1 To 1, 1 To 1) As Variant
    Dim values As Variant, encoded As String, special As String
    On Error GoTo Failed
    previous = JsonConverter.JsonOptions.UseDoubleForLargeNumbers
    special = ChrW$(&H4E2D) & vbLf & "literal\n" & vbCrLf & """quoted"""
    matrix(1, 1) = "12345678901234567890"
    matrix(1, 2) = special
    matrix(1, 3) = Null
    matrix(2, 1) = True
    matrix(2, 2) = 1000000000000000#
    matrix(2, 3) = ""
    For pass = 0 To 1
        JsonConverter.JsonOptions.UseDoubleForLargeNumbers = CBool(pass)
        Set request = JsonObject(): Set parameters = JsonObject()
        request.Add "id", "self-check"
        request.Add "method", "excel.writeRange"
        parameters.Add "values", matrix
        request.Add "params", parameters
        encoded = JsonEncode(request)
        If JsonConverter.JsonOptions.UseDoubleForLargeNumbers <> CBool(pass) Then JsonFail "Serializer did not restore the converter option."
        Set parsed = JsonParseRequest(encoded)
        If JsonConverter.JsonOptions.UseDoubleForLargeNumbers <> CBool(pass) Then JsonFail "Parser did not restore the converter option."
        Set parsedParameters = parsed.Item("params")
        Set rows = parsedParameters.Item("values")
        values = JsonMatrixValues(rows)
        If UBound(values, 1) <> 2 Or UBound(values, 2) <> 3 Then JsonFail "Nested array shape did not survive JSON roundtrip."
        If VarType(values(1, 1)) <> vbString Then JsonFail "A numeric identifier lost its string type."
        If CStr(values(1, 1)) <> "12345678901234567890" Then JsonFail "A numeric identifier changed."
        If StrComp(CStr(values(1, 2)), special, vbBinaryCompare) <> 0 Then JsonFail "Unicode or line breaks changed."
        If Not IsEmpty(values(1, 3)) Then JsonFail "JSON null must become an Empty cell value."
        If VarType(values(2, 1)) <> vbBoolean Then JsonFail "Boolean type changed."
        If Not CBool(values(2, 1)) Then JsonFail "Boolean value changed."
        If VarType(values(2, 2)) <> vbDouble Then JsonFail "A JSON number was not preserved as a number."
        If CDbl(values(2, 2)) <> 1000000000000000# Then JsonFail "Numeric value changed."
        If VarType(values(2, 3)) <> vbString Then JsonFail "An empty string changed type."
        If Len(CStr(values(2, 3))) <> 0 Then JsonFail "An empty string changed."
        singleCell(1, 1) = Empty
        parameters.Item("values") = singleCell
        Set parsed = JsonParseRequest(JsonEncode(request))
        Set parsedParameters = parsed.Item("params")
        Set rows = parsedParameters.Item("values")
        values = JsonMatrixValues(rows)
        If UBound(values, 1) <> 1 Or UBound(values, 2) <> 1 Then JsonFail "A single-cell matrix lost its two-dimensional shape."
        If Not IsEmpty(values(1, 1)) Then JsonFail "Empty did not roundtrip through JSON null."
        On Error Resume Next
        Err.Clear
        Set parsed = JsonParseRequest("{""id"":""self-check"",""params"":{""bad"":not_json}}")
        parseError = Err.Number
        Err.Clear
        On Error GoTo Failed
        If parseError = 0 Then JsonFail "The converter accepted an unknown JSON literal."
        If JsonConverter.JsonOptions.UseDoubleForLargeNumbers <> CBool(pass) Then JsonFail "Parser error did not restore the converter option."
    Next pass
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = previous
    RN_JsonSelfCheck = "JSON adapter OK: 2D/1-cell shape, Unicode, LF/CRLF, identifiers, null/Empty, scalars, option restoration."
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = previous
    On Error GoTo 0
    Err.Raise code, "RN_JsonSelfCheck", description
End Function

Public Function JsonRangeResult(ByVal target As Excel.Range) As Object
    Dim result As Object, values As Variant
    values = RangeMatrix(target)
    Set result = JsonObject()
    result.Add "sheet", target.Worksheet.Name
    result.Add "address", target.Address(False, False, xlA1)
    result.Add "rows", target.Rows.Count
    result.Add "columns", target.Columns.Count
    result.Add "values", values
    result.Add "revision", RangeRevision(target, values)
    Set JsonRangeResult = result
End Function

Private Function RangeRevision(ByVal target As Excel.Range, ByRef values As Variant) As String
    Dim formulas As Variant
    formulas = target.Formula
    RangeRevision = RN_TextHash(JsonEncode(values) & vbNullChar & JsonEncode(formulas))
End Function

Public Function RN_CurrentRevision(ByVal target As Excel.Range) As String
    Dim values As Variant
    values = RangeMatrix(target)
    RN_CurrentRevision = RangeRevision(target, values)
End Function

Public Function JsonMatrixValues(ByVal rows As Object) As Variant
    Dim candidate As Object, row As Collection, result() As Variant, value As Variant
    Dim r As Long, c As Long, columns As Long, nr As Long
    If rows Is Nothing Then JsonFail "The values matrix cannot be null."
    If Not TypeOf rows Is Collection Then JsonFail "Values must be an array of rows."
    nr = rows.Count
    If nr < 1 Or nr > RN_MAX_RANGE_CELLS Then JsonFail "The matrix row count is outside the limit."
    For r = 1 To nr
        If Not IsObject(rows.Item(r)) Then JsonFail "Every matrix row must be an array."
        Set candidate = rows.Item(r)
        If candidate Is Nothing Then JsonFail "A matrix row cannot be null."
        If Not TypeOf candidate Is Collection Then JsonFail "Every matrix row must be an array."
        Set row = candidate
        If row.Count = 0 Then JsonFail "Empty rows are not supported."
        If r = 1 Then columns = row.Count
        If row.Count <> columns Then JsonFail "The matrix must be rectangular."
        If CDbl(nr) * columns > RN_MAX_RANGE_CELLS Then JsonFail "The matrix exceeds the cell limit."
    Next r
    ReDim result(1 To nr, 1 To columns)
    For r = 1 To nr
        Set row = rows.Item(r)
        For c = 1 To columns
            If IsObject(row.Item(c)) Or IsArray(row.Item(c)) Then JsonFail "A cell must be a scalar value."
            value = NormalizeCell(row.Item(c), True)
            If IsNull(value) Then result(r, c) = Empty Else result(r, c) = value
        Next c
    Next r
    JsonMatrixValues = result
End Function

Private Function RangeMatrix(ByVal target As Excel.Range) As Variant
    Dim values As Variant, singleCell(1 To 1, 1 To 1) As Variant
    Dim nr As Long, nc As Long, r As Long, c As Long, budget As Double
    If target.Areas.Count <> 1 Then JsonFail "Only one rectangular range is supported."
    nr = target.Rows.Count: nc = target.Columns.Count
    If CDbl(nr) * nc > RN_MAX_RANGE_CELLS Then JsonFail "The range exceeds the cell limit."
    If nr = 1 And nc = 1 Then
        singleCell(1, 1) = target.Value2
        values = singleCell
    Else
        values = target.Value2
    End If
    For r = 1 To nr
        For c = 1 To nc
            If IsError(values(r, c)) Then
                JsonFail "Excel error at " & target.Cells(r, c).Address(False, False, xlA1) & ". Resolve it before reading this range."
            End If
            values(r, c) = NormalizeCell(values(r, c), False)
            If VarType(values(r, c)) = vbString Then
                budget = budget + Len(CStr(values(r, c))) + 8
            Else
                budget = budget + 32
            End If
            If budget > RN_MAX_MESSAGE_CHARS Then JsonFail "Range data exceeds the message size budget."
        Next c
    Next r
    RangeMatrix = values
End Function

Private Function NormalizeCell(ByVal value As Variant, ByVal forWrite As Boolean) As Variant
    Dim number As Double
    If IsObject(value) Or IsArray(value) Then JsonFail "A cell must be a scalar value."
    If IsError(value) Then JsonFail "Excel error values cannot be exported."
    If IsNull(value) Or IsEmpty(value) Then
        NormalizeCell = Null
        Exit Function
    End If
    Select Case VarType(value)
        Case vbString
            If Len(CStr(value)) > 32767 Then JsonFail "A cell cannot exceed 32767 characters."
            If forWrite Then
                If InStr(1, CStr(value), vbNullChar, vbBinaryCompare) > 0 Then JsonFail "NUL characters cannot be written to Excel cells."
            End If
            NormalizeCell = CStr(value)
        Case vbBoolean
            NormalizeCell = CBool(value)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            number = CDbl(value)
            If number <> number Then JsonFail "Non-finite numbers are not supported."
            If number <> 0 Then
                If number / 2 = number Then JsonFail "Non-finite numbers are not supported."
            End If
            If forWrite Then
                If number = Fix(number) Then
                    If Abs(number) > MAX_SAFE_INTEGER Then JsonFail "Unsafe integer: send an exact identifier as a JSON string."
                End If
            End If
            NormalizeCell = number
        Case vbDate
            If forWrite Then JsonFail "JSON strings must not be converted to Date values."
            NormalizeCell = CDbl(value)
        Case Else
            JsonFail "Unsupported cell value type."
    End Select
End Function
