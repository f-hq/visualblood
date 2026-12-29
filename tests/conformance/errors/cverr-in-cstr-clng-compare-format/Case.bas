Attribute VB_Name = "Case"
Option Explicit

Private Function TryStr(ByVal mode As Long) As String
    On Error Resume Next
    Err.Clear
    Dim e As Variant: e = CVErr(2042)
    Dim r As Variant
    Select Case mode
        Case 1: r = CStr(e)
        Case 2: r = CLng(e)
        Case 3: r = (e = CVErr(2042))
        Case 4: r = Format(e, "0")
        Case 5: r = IsNumeric(e)
        Case 6: r = IsError(e)
    End Select
    If Err.Number <> 0 Then
        TryStr = "E" & Err.Number
    Else
        TryStr = VarType(r) & ":" & CStr(r)
    End If
End Function

Public Function Probe() As String
    Probe = "8|" & TryStr(1) & "|" & TryStr(2) & "|" & TryStr(3) & "|" & TryStr(4) & "|" & TryStr(5) & "|" & TryStr(6)
End Function
