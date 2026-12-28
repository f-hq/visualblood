Attribute VB_Name = "Case"
Option Explicit
Private Function DoubleIt(ByVal x As Long) As Long
    DoubleIt = x * 2
End Function

Public Function Probe() As String
    Dim b As New CellBox
    b = 15
    Dim other As CellBox
    Set other = b
    Dim raw As Variant
    raw = b
    Probe = "8|" & CStr(b + 10) & "|" & (b & "!") & "|" & CStr(DoubleIt(b)) & "|" & _
            CStr(other Is b) & "|" & CStr(IsObject(raw)) & "|" & CStr(raw)
End Function
