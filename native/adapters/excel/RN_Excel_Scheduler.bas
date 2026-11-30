Attribute VB_Name = "RN_Excel_Scheduler"
Option Explicit

Private mNext As Date
Private mProcedure As String

Private Function TickName() As String
    TickName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RN_Excel_Tick"
End Function

Public Sub RN_Excel_ArmTick()
    Dim due As Date, proc As String
    If mNext <> 0 Then Exit Sub
    due = DateAdd("s", 1, Now)
    proc = TickName()
    Application.OnTime EarliestTime:=due, Procedure:=proc
    mNext = due: mProcedure = proc
End Sub

Public Function RN_Excel_TickPending() As Boolean
    RN_Excel_TickPending = (mNext <> 0)
End Function

Public Sub RN_Excel_CancelTick()
    If mNext = 0 Then Exit Sub
    Application.OnTime EarliestTime:=mNext, Procedure:=mProcedure, Schedule:=False
    mNext = 0: mProcedure = vbNullString
End Sub

Public Sub RN_Excel_RebindTick()
    If mNext = 0 Or mProcedure = TickName() Then Exit Sub
    RN_Excel_CancelTick
    If HostIsRunning() Then RN_Excel_ArmTick
End Sub

Public Sub RN_Excel_Tick()
    Dim detail As String
    If mNext = 0 Then Exit Sub
    ' OnTime rounds to the nearest second. Ignore only an early manual invocation.
    If (mNext - Now) * 86400# > 0.5 Then Exit Sub
    mNext = 0: mProcedure = vbNullString
    If Not HostIsRunning() Then Exit Sub
    On Error GoTo Failed
    HostTick
    If HostIsRunning() Then RN_Excel_ArmTick
    Exit Sub
Failed:
    detail = Err.Description
    If HostIsRunning() Then HostDrainForUnload
    MsgBox detail, vbExclamation, "RNow / " & NV_Architecture()
End Sub

Public Sub RN_Excel_Unload()
    RN_Excel_CancelTick
    If HostIsRunning() Then HostDrainForUnload
End Sub
