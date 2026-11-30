VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RN_Core_BridgePort"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' A per-session adapter supplied to HostRun. Calls run on the owning STA.
Public Sub BeginDocument()
End Sub

Public Function Handle(ByVal requestJson As String) As String
End Function

Public Sub Detach()
End Sub
