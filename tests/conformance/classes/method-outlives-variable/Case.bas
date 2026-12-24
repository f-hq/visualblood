Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    KeepText = ""
    Set KeepItem = New KeeperItem
    KeepItem.Name = "k"
    KeepItem.Leave
    KeepText = KeepText & "after "
    s = KeepText & CStr(KeepItem Is Nothing)
    Probe = CStr(VarType(s)) & "|" & s
End Function
