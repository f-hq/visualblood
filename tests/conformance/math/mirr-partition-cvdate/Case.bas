Attribute VB_Name = "Case"
Option Explicit

Private Function TryVal(ByVal errNum As Long, ByVal s As String) As String
    If errNum <> 0 Then TryVal = "E" & CStr(errNum) Else TryVal = s
End Function

Public Function Probe() As String
    Dim cf(0 To 3) As Double
    cf(0) = -100000
    cf(1) = 30000
    cf(2) = 40000
    cf(3) = 50000
    Dim m1 As Double
    m1 = MIRR(cf, 0.1, 0.12)

    Dim bad(0 To 1) As Double
    bad(0) = 100
    bad(1) = 200
    Dim mErr1 As String, mErr2 As String
    Dim dummy As Double
    On Error Resume Next
    Err.Clear: dummy = MIRR(bad, 0.1, 0.12): mErr1 = TryVal(Err.Number, CStr(dummy))
    Err.Clear: dummy = MIRR(cf, -1, 0.12): mErr2 = TryVal(Err.Number, CStr(dummy))

    Dim p1 As String, p2 As String, p3 As String, p4 As String, p5 As String, p6 As String
    Dim pTmp As Variant, pErr1 As String, pErr2 As String
    p1 = Partition(20, 0, 99, 5)
    p2 = Partition(0, 0, 99, 5)
    p3 = Partition(-1, 0, 99, 5)
    p4 = Partition(100, 0, 99, 5)
    p5 = Partition(5, 0, 10, 1)
    p6 = Partition(20.6, 0, 99, 5)
    Err.Clear: pTmp = Partition(5, -1, 10, 5): pErr1 = TryVal(Err.Number, CStr(pTmp))
    Err.Clear: pTmp = Partition(5, 0, 10, 0): pErr2 = TryVal(Err.Number, CStr(pTmp))

    Dim d1 As Variant, dNull As Variant
    d1 = CVDate("2026-03-05")
    Err.Clear: dNull = CVDate(Null)
    Dim cvNullStr As String
    cvNullStr = TryVal(Err.Number, CStr(VarType(dNull)))
    On Error GoTo 0

    Probe = "8|" & Format$(m1, "0.000000") & "|" & mErr1 & "|" & mErr2 & "|[" & p1 & "]|[" & p2 & "]|[" & p3 & "]|[" & p4 & "]|[" & p5 & "]|[" & p6 & "]|" & pErr1 & "|" & pErr2 & "|" & CStr(VarType(d1)) & ":" & Format$(d1, "yyyy-mm-dd") & "|" & cvNullStr
End Function
