Attribute VB_Name = "Case"
Option Explicit

Private Function InspectPA(ParamArray args() As Variant) As String
    Dim lb As Long: lb = LBound(args)
    Dim ub As Long: ub = UBound(args)
    Dim res As String: res = CStr(lb) & ".." & CStr(ub)
    Dim i As Long
    For i = lb To ub
        If IsArray(args(i)) Then
            res = res & ":arr(" & CStr(UBound(args(i)) - LBound(args(i)) + 1) & ")"
        Else
            res = res & ":" & CStr(VarType(args(i))) & "=" & CStr(args(i))
        End If
    Next i
    InspectPA = res
End Function

Private Sub BumpPA(ParamArray args() As Variant)
    args(0) = args(0) + 10
    args(1) = args(1) & "!"
End Sub

Public Function Probe() As String
    Dim arr(1 To 2) As Long: arr(1) = 5: arr(2) = 6
    Dim s0 As String: s0 = InspectPA()
    Dim s1 As String: s1 = InspectPA(1&, "ab", arr)
    Dim x As Long: x = 4
    Dim y As String: y = "hi"
    BumpPA x, y
    Probe = "8|" & s0 & "|" & s1 & "|" & CStr(x) & "," & y
End Function
