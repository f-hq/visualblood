Attribute VB_Name = "Case"
Option Explicit

Private Sub CountDown(ByVal n As Long, ByRef acc As Long)
    If n <= 0 Then Exit Sub
    acc = acc + n
    CountDown n - 1, acc
End Sub

Private Function OptCheck(Optional ByVal a As Long = 7, Optional ByVal b As Variant, Optional ByVal c As String = "ok") As String
    OptCheck = a & ":" & CStr(IsMissing(a)) & ":" & CStr(IsMissing(b)) & ":" & c
End Function

Public Function Probe() As String
    Dim total As Long
    CountDown 5, total
    Probe = "8|" & total & "|" & OptCheck() & "|" & OptCheck(c:="hi") & "|" & OptCheck(1, 2, "z")
End Function
