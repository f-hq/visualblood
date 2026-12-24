Attribute VB_Name = "Case"
Option Explicit

Private Function Join4(ByVal a As Long, Optional ByVal b As Long = 5, Optional ByVal c As String = "c", Optional ByVal d As Double) As String
    Join4 = "[" & a & "," & b & "," & c & "," & d & "]"
End Function

Private Sub Grow(Optional n As Long = 10, Optional ByVal by As Integer = 1)
    n = n + by
End Sub

Private Function Kinds(Optional i As Integer, Optional s As String, Optional b As Boolean, Optional v As Variant = 7, Optional o As Object, Optional g As Single) As String
    Kinds = VarType(i) & VarType(s) & VarType(b) & VarType(v) & (o Is Nothing) & VarType(g) & " " & i & s & b & v & g
End Function

Public Function Probe() As String
    Dim s As String
    Dim n As Long
    s = Join4(1) & Join4(1, 2) & Join4(1, , "x") & Join4(1, , , 2.5) & Join4(1, 2, "y", 3)
    s = s & Join4(d:=4, a:=9) & Join4(8, c:="n")
    n = 1
    Grow n
    Grow n, 5
    Grow
    Grow by:=3
    s = s & " " & n & " " & Kinds() & " " & Kinds(1, , True)
    Probe = CStr(VarType(s)) & "|" & s
End Function
