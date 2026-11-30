Attribute VB_Name = "RN_Core_Json"
Option Explicit

' Requires the user's existing VBA-JSON-compatible JsonConverter.bas.
' No vendor module is bundled. JsonConverter may itself require a reference to
' Microsoft Scripting Runtime (or the Dictionary implementation it already uses).
' Limits are public constants in RN_Config_Settings and count UTF-16 code units (VBA Len).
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
    Dim i As Long, start As Long, pieces() As String, used As Long
    ReDim pieces(0 To 63)
    i = 1: start = 1
    Do While i < Len(text)
        If Mid$(text, i, 1) = "\" Then
            If Mid$(text, i + 1, 1) = "n" Then
                If used >= UBound(pieces) Then ReDim Preserve pieces(0 To used * 2)
                pieces(used) = Mid$(text, start, i - start) & "\u000a"
                used = used + 1
                start = i + 2
            End If
            i = i + 2
        Else
            i = i + 1
        End If
    Loop
    If used = 0 Then NormalizeLfEscapes = text: Exit Function
    ReDim Preserve pieces(0 To used)
    pieces(used) = Mid$(text, start)
    NormalizeLfEscapes = Join(pieces, vbNullString)
End Function

Public Sub JsonFail(ByVal description As String)
    Err.Raise vbObjectError + 2200, "RN_Core_Json", description
End Sub
