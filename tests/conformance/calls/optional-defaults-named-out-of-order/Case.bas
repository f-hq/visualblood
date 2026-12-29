Attribute VB_Name = "Case"
Option Explicit

Private Function FmtArgs(Optional ByVal a As Long = -1, Optional ByVal b As String = "hi", Optional ByVal c As Boolean = True, Optional ByVal d As Currency = 1.25@) As String
    FmtArgs = a & ":" & b & ":" & c & ":" & CStr(d)
End Function

Public Function Probe() As String
    Dim r1 As String: r1 = FmtArgs()
    Dim r2 As String: r2 = FmtArgs(5, , False)
    Dim r3 As String: r3 = FmtArgs(d:=9.5@, b:="yo")
    Dim r4 As String: r4 = FmtArgs(c:=False, a:=7)
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4
End Function
