Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim arr(1 To 2) As Long
    Dim o As Object
    Dim vs(1 To 15) As Variant
    vs(1) = Empty
    vs(2) = Null
    vs(3) = CInt(1)
    vs(4) = CLng(2)
    vs(5) = CSng(3)
    vs(6) = CDbl(4)
    vs(7) = CCur(5)
    vs(8) = DateSerial(2024, 1, 2)
    vs(9) = "s"
    vs(10) = True
    vs(11) = CVErr(2042)
    vs(12) = CByte(9)
    vs(13) = CDec("1.5")
    vs(14) = CLngLng(10)
    vs(15) = arr
    Dim out As String
    Dim i As Long
    For i = 1 To 15
        If i > 1 Then out = out & ";"
        out = out & VarType(vs(i)) & ":" & TypeName(vs(i))
    Next i
    out = out & ";" & VarType(o) & ":" & TypeName(o)
    Probe = "8|" & out
End Function
