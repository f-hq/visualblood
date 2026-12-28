Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d1 As Variant: d1 = CCur(1) / CCur(4)
    Dim d2 As Variant: d2 = CCur(7) \ CCur(2)
    Dim r1 As Currency: r1 = CCur(0.00005)
    Dim r2 As Currency: r2 = CCur(0.00015)
    Dim addL As Variant: addL = CCur(1.25) + 3&
    Dim mulC As Variant: mulC = CCur("1.2345") * CCur("2.3456")
    Probe = "8|" & VarType(d1) & ":" & d1 & "|" & VarType(d2) & ":" & d2 & "|" & r1 & "," & r2 & "|" & VarType(addL) & ":" & addL & "|" & VarType(mulC) & ":" & mulC
End Function
