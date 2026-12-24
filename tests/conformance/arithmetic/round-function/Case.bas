Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    If IsArray(v) Then
        Show = CStr(VarType(v)) & "[] "
    ElseIf IsNull(v) Then
        Show = "null "
    Else
        Show = CStr(VarType(v)) & ":" & CStr(v) & " "
    End If
End Function

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    Dim x As Variant
    For Each x In Array(2.5, 3.5, -2.5, 0.5, -0.4, 1234.5678)
        s = s & Round(x) & " "
    Next x
    s = s & Round(2.345, 2) & " " & Round(2.675, 2) & " " & Round(1.005, 2) & " " & Round(5.015, 2) & " " & Round(1.35, 1) & " " & Round(1.45, 1) & " " & Round(0.285, 2) & " "
    s = s & Round(123456789.987654, 4) & " " & Round(1E+20, 2) & " " & Round(1E+300, 20) & " " & Round(1.5, 22) & " "
    s = s & Show(Round(5)) & Show(Round(5.5)) & Show(Round(CLng(5))) & Show(Round("5.5")) & Show(Round(True)) & Show(Round(Empty)) & Show(Round(CSng(2.55), 1)) & Show(Round(Null))
    On Error Resume Next
    v = Round(1.5, -1): s = s & Failure()
    v = Round(1.5, 23): s = s & Failure()
    v = Round(1.5, Null): s = s & Failure()
    v = Round("a"): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
