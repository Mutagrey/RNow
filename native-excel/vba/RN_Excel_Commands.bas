Attribute VB_Name = "RN_Excel_Commands"
Option Explicit

' One small native host API. Descriptions are advertised by app.info; handler
' IDs are internal. Add a descriptor AND handler together for a new command.
Public Const RN_CMD_INFO As Long = 1
Public Const RN_CMD_SHEETS As Long = 2
Public Const RN_CMD_SELECTION As Long = 3
Public Const RN_CMD_READ As Long = 4
Public Const RN_CMD_WRITE As Long = 5
Public Const RN_CMD_COMMANDS As Long = 6

Public Function RN_FindCommand(ByVal name As String) As Object
    Dim item As Object, catalog As Collection
    Set catalog = RN_Commands()
    For Each item In catalog
        If StrComp(CStr(item.Item("name")), name, vbBinaryCompare) = 0 Then
            Set RN_FindCommand = item
            Exit Function
        End If
    Next item
End Function

Public Function RN_Commands() As Collection
    Dim result As New Collection
    AddCommand result, "app.info", RN_CMD_INFO, "", False
    AddCommand result, "excel.sheets", RN_CMD_SHEETS, "excel.read", False
    AddCommand result, "excel.selection", RN_CMD_SELECTION, "excel.read", False
    AddCommand result, "excel.readRange", RN_CMD_READ, "excel.read", False
    AddCommand result, "excel.writeRange", RN_CMD_WRITE, "excel.write", True
    AddCommand result, "host.commands", RN_CMD_COMMANDS, "", False
    Set RN_Commands = result
End Function

Public Function RN_PublicCommands() As Collection
    Dim result As New Collection, catalog As Collection, source As Object, item As Object
    Set catalog = RN_Commands()
    For Each source In catalog
        Set item = JsonObject()
        item.Add "name", source.Item("name")
        item.Add "permission", source.Item("permission")
        item.Add "mutates", source.Item("mutates")
        item.Add "cancellable", source.Item("cancellable")
        result.Add item
    Next source
    Set RN_PublicCommands = result
End Function

Private Sub AddCommand(ByVal target As Collection, ByVal name As String, ByVal handler As Long, ByVal permission As String, ByVal mutates As Boolean)
    Dim item As Object
    Set item = JsonObject()
    item.Add "name", name
    item.Add "handler", handler
    item.Add "permission", permission
    item.Add "mutates", mutates
    item.Add "cancellable", False
    target.Add item
End Sub
