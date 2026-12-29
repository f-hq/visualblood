Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim cf(0 To 3) As Double
    cf(0) = -1000: cf(1) = 400: cf(2) = 400: cf(3) = 400
    Dim a As String, b As String
    a = Format(SLN(1000, 100, 5), "0.00") & "|" & Format(SYD(1000, 100, 5, 1), "0.00") & "|" & Format(DDB(1000, 100, 5, 1, 2), "0.00")
    b = Format(NPV(0.1, cf), "0.00") & "|" & Format(IRR(cf), "0.0000") & "|" & Format(MIRR(cf, 0.1, 0.12), "0.0000") & "|" & Format(Rate(12, -100, 1000), "0.0000") & "|" & Format(NPer(0.01, -100, 1000), "0.00")
    Probe = "8|" & a & "||" & b
End Function
