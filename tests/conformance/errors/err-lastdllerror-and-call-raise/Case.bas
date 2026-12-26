Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dll As Long
    dll = Err.LastDllError
    Dim r As String
    r = VarType(dll) & ":" & dll

    On Error Resume Next
    Call Err.Raise(1001, "MySrc", "MyDesc")
    r = r & "|" & Err.Number & "," & Err.Source & "," & Err.Description
    Call Err.Clear
    r = r & "|" & Err.Number
    Call Err.Raise(Number:=1002, Description:="Named")
    r = r & "|" & Err.Number & "," & Err.Description
    Call Err.Clear()
    r = r & "|" & Err.Number
    On Error GoTo 0

    Probe = "8|" & r
End Function
