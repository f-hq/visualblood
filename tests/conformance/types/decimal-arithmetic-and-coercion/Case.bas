Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim big As Variant: big = CDec("1000000000000000000000000000")
    Dim big1 As Variant: big1 = big + CDec(1)
    Dim diff As Variant: diff = big1 - big
    Dim neg As Variant: neg = CDec("-12.75")
    Dim p1 As Variant: p1 = Int(neg)
    Dim p2 As Variant: p2 = Fix(neg)
    Dim p3 As Variant: p3 = Round(CDec("2.5"), 0)
    Dim p4 As Variant: p4 = Round(CDec("3.5"), 0)
    Dim cmp1 As Boolean: cmp1 = (CDec("1.50") = 1.5#)
    Dim cmp2 As Boolean: cmp2 = (CDec("1.50") = CCur(1.5))
    On Error Resume Next
    Err.Clear
    Dim ov As Variant: ov = CDec("79228162514264337593543950335") + CDec(1)
    Dim ovErr As Long: ovErr = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(big1) & "|" & CStr(diff) & "|" & CStr(p1) & "," & CStr(p2) & "," & CStr(p3) & "," & CStr(p4) & "|" & _
        cmp1 & "," & cmp2 & "|ov=" & CStr(ovErr)
End Function
