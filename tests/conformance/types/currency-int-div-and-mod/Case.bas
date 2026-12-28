Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Currency, b As Currency
    a = CCur(10.5): b = CCur(3)
    Dim c1 As Currency: c1 = CCur(0.00005)
    Dim c2 As Currency: c2 = CCur(0.00015)
    Dim c3 As Currency: c3 = CCur(-2.5)
    Probe = "8|" & CStr(a \ b) & "|" & CStr(a Mod b) & "|" & CStr(Int(c3)) & "," & CStr(Fix(c3)) & "|" & _
        CStr(c1) & "," & CStr(c2) & "|" & CStr(Round(CCur(2.5))) & "," & CStr(Round(CCur(3.5)))
End Function
