Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a(1 To 2) As Variant
    a(1) = CVErr(2042)
    a(2) = CVErr(2007)
    Dim col As New Collection
    col.Add a(1), "na"
    col.Add a(2), "div"
    Probe = "8|" & IsError(a(1)) & ":" & VarType(a(1)) & ":" & CStr(a(1)) & "|" & _
            IsError(col("div")) & ":" & CLng(col("na")) & "," & CLng(col("div"))
End Function
