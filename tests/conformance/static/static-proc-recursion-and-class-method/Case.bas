Attribute VB_Name = "Case"
Option Explicit

Private Static Function AccProc(ByVal d As Long) As Long
    Dim total As Long
    total = total + d
    AccProc = total
End Function

Private Function RecCount(ByVal n As Long) As Long
    Static calls As Long
    calls = calls + 1
    If n <= 0 Then
        RecCount = calls
    Else
        RecCount = RecCount(n - 1)
    End If
End Function

Public Function Probe() As String
    Dim p As String: p = AccProc(3) & "," & AccProc(7)
    Dim r As Long: r = RecCount(3)
    Dim a As New StaticBox500
    Dim b As New StaticBox500
    Probe = "8|" & p & "|" & r & "|" & a.StepCount & "," & b.StepCount & "," & a.StepCount
End Function
