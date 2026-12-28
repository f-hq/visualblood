Attribute VB_Name = "Case"
Option Explicit

Private Function SumPA(ParamArray args() As Variant) As String
    Dim lb As Long, ub As Long
    lb = LBound(args)
    ub = UBound(args)
    If ub < lb Then
        SumPA = "empty:" & lb & ":" & ub
        Exit Function
    End If
    args(0) = 999
    Dim s As String, i As Long
    For i = lb To ub
        If i > lb Then s = s & ","
        s = s & CStr(args(i))
    Next
    SumPA = lb & ":" & ub & ":" & s
End Function

Private Function OptCheck(Optional a As Variant, Optional b As Long = 7, Optional c As Variant = "hi") As String
    OptCheck = CStr(IsMissing(a)) & ":" & CStr(IsMissing(b)) & ":" & CStr(IsMissing(c)) & ":" & b & ":" & CStr(c)
End Function

Public Function Probe() As String
    Dim x As Long
    x = 10
    Dim r1 As String, r2 As String
    r1 = SumPA()
    r2 = SumPA(x, "ab", True)
    Dim r3 As String, r4 As String, r5 As String
    r3 = OptCheck()
    r4 = OptCheck(Empty, , "yo")
    r5 = OptCheck(c:="named", b:=42)
    Probe = r1 & "|" & r2 & "|x=" & x & "|" & r3 & "|" & r4 & "|" & r5
End Function
