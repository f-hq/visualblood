Attribute VB_Name = "Case"
Option Explicit

Private Function Fmt(ByVal v As Double) As String
    Fmt = Format(v, "0.0000000000")
End Function

Private Function ErrOf(ByVal which As Long) As String
    Dim v As Variant
    On Error Resume Next
    Select Case which
        Case 1: v = PV(-1, 10, -50)
        Case 2: v = PMT(0.05, 0, 1000)
        Case 3: v = NPer(0, 0, 1000)
        Case 4: v = IPmt(0.05, 0, 12, 1200)
        Case 5: v = PPmt(0.05, 13, 12, 1200)
        Case 6
            Dim cf(0 To 1) As Double
            cf(0) = 100: cf(1) = 200
            v = NPV(-1, cf)
        Case 7: v = SLN(30000, 7500, 0)
        Case 8: v = SYD(30000, 7500, 10, 11)
        Case 9: v = Rate(0, -200, 8000)
        Case 10
            Dim icf(0 To 2) As Double
            icf(0) = 100: icf(1) = 200: icf(2) = 300
            v = IRR(icf)
    End Select
    ErrOf = "E" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
End Function

Public Function Probe() As String
    Dim cf1(0 To 3) As Double
    cf1(0) = -10000: cf1(1) = 3000: cf1(2) = 4200: cf1(3) = 6800
    Dim cf2(0 To 2) As Double
    cf2(0) = 100: cf2(1) = 200: cf2(2) = 300
    Dim icf1(0 To 4) As Double
    icf1(0) = -70000: icf1(1) = 12000: icf1(2) = 15000: icf1(3) = 18000: icf1(4) = 21000
    Dim icf2(0 To 3) As Double
    icf2(0) = -100: icf2(1) = 50: icf2(2) = 60: icf2(3) = 70

    Dim s As String
    s = Fmt(PV(0.05 / 12, 60, -100)) & "," & Fmt(PV(0.05 / 12, 60, -100, 0, 1)) & "," & Fmt(PV(0, 10, -50, 100))
    s = s & "|" & Fmt(FV(0.06 / 12, 12, -100, -1000)) & "," & Fmt(FV(0.06 / 12, 12, -100, -1000, 1)) & "," & Fmt(FV(0, 12, -100, -1000))
    s = s & "|" & Fmt(PMT(0.08 / 12, 10, 10000)) & "," & Fmt(PMT(0.08 / 12, 10, 10000, 0, 1)) & "," & Fmt(PMT(0, 10, 10000))
    s = s & "|" & Fmt(NPer(0.01, -100, 1000)) & "," & Fmt(NPer(0.01, -100, 1000, 0, 1)) & "," & Fmt(NPer(0, -100, 1000))
    s = s & "|" & Fmt(IPmt(0.1 / 12, 1, 36, 8000)) & "," & Fmt(IPmt(0.1 / 12, 1, 36, 8000, 0, 1)) & "," & Fmt(IPmt(0, 1, 12, 1200))
    s = s & "|" & Fmt(PPmt(0.1 / 12, 1, 36, 8000)) & "," & Fmt(PPmt(0.1 / 12, 1, 36, 8000, 0, 1)) & "," & Fmt(PPmt(0, 1, 12, 1200))
    s = s & "|" & Fmt(NPV(0.1, cf1)) & "," & Fmt(NPV(0, cf2))
    s = s & "|" & Fmt(SLN(30000, 7500, 10)) & "," & Fmt(SYD(30000, 7500, 10, 1))
    s = s & "|" & Fmt(DDB(2400, 300, 10, 1)) & "," & Fmt(DDB(2400, 300, 10, 2, 3)) & "," & Fmt(DDB(-100, 10, 5, 1))
    s = s & "|" & Fmt(Rate(48, -200, 8000)) & "," & Fmt(Rate(48, -200, 8000, 0, 1))
    s = s & "|" & Fmt(IRR(icf1)) & "," & Fmt(IRR(icf2, 0.1))
    s = s & "|" & ErrOf(1) & "," & ErrOf(2) & "," & ErrOf(3) & "," & ErrOf(4) & "," & ErrOf(5) & "," & ErrOf(6) & "," & ErrOf(7) & "," & ErrOf(8) & "," & ErrOf(9) & "," & ErrOf(10)
    Probe = "8|" & s
End Function
