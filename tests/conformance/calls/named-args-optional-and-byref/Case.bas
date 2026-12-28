Attribute VB_Name = "Case"
Option Explicit
Private Sub SwapOut(ByRef a As Long, ByRef b As Long)
    Dim t As Long
    t = a: a = b: b = t
End Sub

Private Function Fmt(ByVal n As Long, Optional ByVal prefix As String = "[", Optional ByVal suffix As String = "]", Optional ByVal flag As Boolean = True) As String
    Fmt = prefix & CStr(n) & suffix & ":" & CStr(flag)
End Function

Public Function Probe() As String
    Dim x As Long: x = 10
    Dim y As Long: y = 25
    SwapOut b:=y, a:=x
    Probe = "8|" & CStr(x) & "," & CStr(y) & "|" & Fmt(7, suffix:="!") & "|" & Fmt(flag:=False, n:=3, prefix:="(")
End Function
