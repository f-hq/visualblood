Attribute VB_Name = "Case"
Option Explicit

Private Function InspectPA(ParamArray args() As Variant) As String
    Dim lb As Long, ub As Long
    lb = LBound(args): ub = UBound(args)
    If ub < lb Then
        InspectPA = lb & ".." & ub
        Exit Function
    End If
    Dim i As Long, s As String
    For i = lb To ub
        If i > lb Then s = s & ","
        If IsArray(args(i)) Then
            s = s & "ARR(" & LBound(args(i)) & ".." & UBound(args(i)) & ")"
        Else
            s = s & CStr(args(i))
        End If
    Next i
    If ub >= lb And Not IsArray(args(lb)) Then
        args(lb) = 999
    End If
    InspectPA = lb & ".." & ub & ":" & s
End Function

Public Function Probe() As String
    Dim x As Long: x = 42
    Dim a(1 To 2) As Long: a(1) = 7: a(2) = 8
    Dim r0 As String: r0 = InspectPA()
    Dim r1 As String: r1 = InspectPA(x, "ok")
    Dim r2 As String: r2 = InspectPA(a)
    Probe = "8|" & r0 & "|" & r1 & "|x=" & x & "|" & r2
End Function
