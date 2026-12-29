Attribute VB_Name = "Case"
Option Explicit

Private Function TryMidLenNull() As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant: r = Mid("abc", 1, Null)
    If Err.Number <> 0 Then TryMidLenNull = "E" & Err.Number Else TryMidLenNull = "Null=" & IsNull(r)
End Function

Private Function TryMidStartNull() As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant: r = Mid("abc", Null, 1)
    If Err.Number <> 0 Then TryMidStartNull = "E" & Err.Number Else TryMidStartNull = "Null=" & IsNull(r)
End Function

Private Function TryLeftLenNull() As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant: r = Left("abc", Null)
    If Err.Number <> 0 Then TryLeftLenNull = "E" & Err.Number Else TryLeftLenNull = "Null=" & IsNull(r)
End Function

Private Function TryRightLenNull() As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant: r = Right("abc", Null)
    If Err.Number <> 0 Then TryRightLenNull = "E" & Err.Number Else TryRightLenNull = "Null=" & IsNull(r)
End Function

Public Function Probe() As String
    Dim a As String, b As String
    a = IsNull(Left(Null, 2)) & "|" & IsNull(Right(Null, 2)) & "|" & IsNull(Mid(Null, 1, 2)) & "|" & TryMidLenNull() & "|" & TryMidStartNull() & "|" & TryLeftLenNull() & "|" & TryRightLenNull()
    b = "[" & Left("abc", 0) & "]|[" & Right("abc", 0) & "]|[" & Mid("abc", 1, 0) & "]|[" & Mid("abc", 10, 2) & "]|" & VarType(Left$("abc", 2)) & "|" & VarType(Left("abc", 2))
    Probe = "8|" & a & "||" & b
End Function
