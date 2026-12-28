Attribute VB_Name = "Case"
Option Explicit
Private Function PackBounds(ParamArray items() As Variant) As String
    PackBounds = CStr(LBound(items)) & ":" & CStr(UBound(items))
End Function

Public Function Probe() As String
    Dim d() As Long, f(1 To 3) As Long, e1 As Long, e2 As Long
    ReDim d(-2 To 3)
    d(-2) = 10: d(0) = 20: d(1) = 30: d(3) = 40
    ReDim Preserve d(-2 To 1)
    ReDim Preserve d(-2 To 4)
    f(1) = 7: f(2) = 8: f(3) = 9
    Erase f
    Erase d
    On Error Resume Next
    Err.Clear
    e1 = UBound(d)
    e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(f(1)) & "," & CStr(f(2)) & "," & CStr(UBound(f)) & "|" & _
            CStr(e2) & "|" & PackBounds() & "|" & PackBounds("x", "y")
End Function
