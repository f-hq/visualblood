Attribute VB_Name = "Case"
Option Explicit

Private Function CheckOpt(Optional ByVal v As Variant) As String
    CheckOpt = IsMissing(v) & ":" & VarType(v) & ":" & IsError(v)
End Function

Public Function Probe() As String
    Dim o As Object
    Dim col As New Collection
    Dim a As String, b As String
    a = CheckOpt() & "|" & CheckOpt(42) & "|" & IsObject(o) & "|" & IsObject(col) & "|" & IsObject(123)
    b = IsEmpty(Empty) & "|" & IsNull(Null) & "|" & IsError(CVErr(2007)) & "|" & IsDate(DateSerial(2024, 1, 1)) & "|" & IsDate("2024-01-01")
    Probe = "8|" & a & "||" & b
End Function
