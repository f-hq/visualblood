Attribute VB_Name = "Case"
Option Explicit

Private Sub Inner()
    Dim a As UnwindItem
    Set a = New UnwindItem
    a.Name = "inner"
    Err.Raise 13, "me", "why"
End Sub

Public Function Probe() As String
    Dim a As UnwindItem
    Dim s As String
    UnwindText = ""
    On Error Resume Next
    Inner
    s = UnwindText & CStr(Err.Number) & Err.Source & Err.Description & " "
    Err.Clear
    Set a = New UnwindItem
    Set a = Nothing
    s = s & CStr(Err.Number)
    On Error GoTo 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
