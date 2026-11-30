Attribute VB_Name = "RN_Core_Json"
Option Explicit

' Requires the user's existing VBA-JSON-compatible JsonConverter.bas.
' No vendor module is bundled. JsonConverter may itself require a reference to
' Microsoft Scripting Runtime (or the Dictionary implementation it already uses).
' Limits are public constants in RN_Config_Settings and count UTF-16 code units (VBA Len).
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

Public Function JsonObject() As Object
    Set JsonObject = CreateObject("Scripting.Dictionary")
End Function

Public Function JsonEncode(ByVal value As Variant) As String
    Dim previous As Boolean, changed As Boolean, code As Long, description As String
    On Error GoTo Failed
    previous = JsonConverter.JsonOptions.UseDoubleForLargeNumbers
    changed = True
    ' False in upstream VBA-JSON can emit a long numeric STRING as a NUMBER.
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = True
    JsonEncode = JsonConverter.ConvertToJson(value)
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = previous
    changed = False
    If Len(JsonEncode) > RN_MAX_MESSAGE_CHARS Then JsonFail "JSON exceeds the message size limit."
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    If changed Then JsonConverter.JsonOptions.UseDoubleForLargeNumbers = previous
    On Error GoTo 0
    Err.Raise code, "RN_Core_Json.JsonEncode", description
End Function

Public Function JsonParseRequest(ByVal text As String) As Object
    Dim parsed As Object, previous As Boolean, changed As Boolean
    Dim code As Long, description As String
    On Error GoTo Failed
    If Len(text) > RN_MAX_MESSAGE_CHARS Then JsonFail "Request exceeds the message size limit."
    CheckJsonEnvelope text
    text = NormalizeLfEscapes(text)
    If Len(text) > RN_MAX_MESSAGE_CHARS Then JsonFail "Normalized request exceeds the message size limit."
    previous = JsonConverter.JsonOptions.UseDoubleForLargeNumbers
    changed = True
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = True
    Set parsed = JsonConverter.ParseJson(text)
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = previous
    changed = False
    If parsed Is Nothing Then JsonFail "JsonConverter returned Nothing."
    If TypeName(parsed) <> "Dictionary" Then JsonFail "The request must be a JSON object."
    Set JsonParseRequest = parsed
    Exit Function
Failed:
    code = Err.Number: description = Err.Description
    On Error Resume Next
    If changed Then JsonConverter.JsonOptions.UseDoubleForLargeNumbers = previous
    On Error GoTo 0
    Err.Raise code, "RN_Core_Json.JsonParseRequest", description
End Function

Public Function JsonSuccess(ByVal id As String, ByVal result As Object) As String
    Dim response As Object
    Set response = JsonObject()
    response.Add "v", RN_PROTOCOL_VERSION
    response.Add "id", id
    response.Add "ok", True
    response.Add "result", result
    JsonSuccess = JsonEncode(response)
End Function

Public Function JsonFailure(ByVal id As String, ByVal code As String, ByVal message As String) As String
    Dim response As Object, detail As Object
    Set response = JsonObject(): Set detail = JsonObject()
    detail.Add "code", code
    detail.Add "message", Left$(message, 4000)
    response.Add "v", RN_PROTOCOL_VERSION
    response.Add "id", id
    response.Add "ok", False
    response.Add "error", detail
    JsonFailure = JsonEncode(response)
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
    Set JsonRangeResult = result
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

Private Sub CheckJsonEnvelope(ByVal text As String)
    ' Non-decoding envelope guard, not a second JSON parser. Limit recursion,
    ' reject trailing documents and invalid control characters before VBA-JSON.
    Dim i As Long, depth As Long, quoted As Boolean, started As Boolean, finished As Boolean
    Dim ch As String, units As Long, stack As String, structures As Long
    i = 1
    Do While i <= Len(text)
        ch = Mid$(text, i, 1)
        If quoted Then
            If ch = "\" Then
                If i = Len(text) Then JsonFail "Incomplete JSON escape."
                units = AscW(Mid$(text, i + 1, 1)) And &HFFFF&
                If units < 32 Then JsonFail "Unescaped control character in a JSON string."
                i = i + 1
            ElseIf ch = """" Then
                quoted = False
            Else
                units = AscW(ch) And &HFFFF&
                If units < 32 Then JsonFail "Unescaped control character in a JSON string."
            End If
        ElseIf ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            ' JSON whitespace.
        ElseIf finished Then
            JsonFail "Unexpected text after the JSON object."
        Else
            If Not started Then
                If ch <> "{" Then JsonFail "The request must be a JSON object."
                started = True
            End If
            Select Case ch
                Case "{", "["
                    depth = depth + 1
                    If depth > 8 Then JsonFail "Request nesting exceeds the limit."
                    stack = stack & ch
                    structures = structures + 1
                Case "}", "]"
                    If depth = 0 Then JsonFail "Unbalanced JSON brackets."
                    If ch = "}" And Right$(stack, 1) <> "{" Then JsonFail "Unbalanced JSON brackets."
                    If ch = "]" And Right$(stack, 1) <> "[" Then JsonFail "Unbalanced JSON brackets."
                    stack = Left$(stack, Len(stack) - 1)
                    depth = depth - 1
                    If depth = 0 Then finished = True
                Case """": quoted = True
                Case "'": JsonFail "JSON strings must use double quotes."
                Case ",": structures = structures + 1
            End Select
            If structures > CDbl(RN_MAX_RANGE_CELLS) * 3 + 256 Then JsonFail "Request has too many elements."
        End If
        i = i + 1
    Loop
    If Not started Or Not finished Or quoted Or depth <> 0 Then JsonFail "Unterminated JSON object or string."
End Sub

Private Function NormalizeLfEscapes(ByVal text As String) As String
    ' Upstream VBA-JSON decodes \n as CRLF. Preserve LF with equivalent \u000a,
    ' without changing escaped literal backslash+n or any other JSON option.
    Dim i As Long, start As Long, output As String
    i = 1: start = 1
    Do While i < Len(text)
        If Mid$(text, i, 1) = "\" Then
            If Mid$(text, i + 1, 1) = "n" Then
                output = output & Mid$(text, start, i - start) & "\u000a"
                start = i + 2
            End If
            i = i + 2
        Else
            i = i + 1
        End If
    Loop
    NormalizeLfEscapes = output & Mid$(text, start)
End Function

Private Sub JsonFail(ByVal description As String)
    Err.Raise vbObjectError + 2200, "RN_Core_Json", description
End Sub
