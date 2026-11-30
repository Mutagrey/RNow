Attribute VB_Name = "RN_Excel_Commands"
Option Explicit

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

Public Sub RN_AddCommand(ByVal target As Collection, ByVal name As String, ByVal handler As Long, ByVal permission As String, ByVal mutates As Boolean, ByVal cancellable As Boolean)
    Dim item As Object
    Set item = JsonObject()
    item.Add "name", name
    item.Add "handler", handler
    item.Add "permission", permission
    item.Add "mutates", mutates
    item.Add "cancellable", cancellable
    target.Add item
End Sub
