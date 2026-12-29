Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = "[" & Join(Array(1, 2, 3)) & "]|[" & Join(Array(1, Empty, 3), ",") & "]|[" & Join(Array(True, False), "|") & "]"
    b = "[" & Join(Array("a", "b"), "") & "]|[" & Join(Array("single"), ",") & "]|[" & Join(Split(""), ",") & "]"
    Probe = "8|" & a & "||" & b
End Function
