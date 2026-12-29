Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = IsDate("2024-02-29") & "|" & IsDate("2023-02-29") & "|" & IsDate("Jan 2, 2024") & "|" & IsDate("14:30") & "|" & IsDate("2:30 PM") & "|" & IsDate(Empty) & "|" & IsDate(Null) & "|" & IsDate(123)
    Dim dv As Variant: dv = DateValue("2024-03-05 14:30:15")
    Dim tv As Variant: tv = TimeValue("2024-03-05 14:30:15")
    b = VarType(dv) & ":" & Format(dv, "yyyy-mm-dd hh:nn:ss") & "|" & VarType(tv) & ":" & Format(tv, "hh:nn:ss") & "|" & Year(DateSerial(99, 1, 1)) & "|" & Year(DateSerial(100, 1, 1))
    Probe = "8|" & a & "||" & b
End Function
