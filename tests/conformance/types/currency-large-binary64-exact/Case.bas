Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim x As Double, y As Double, z As Double
    x = 900000000000000# + 0.125#
    y = 500000000000000.13#
    z = 123456789012345.67#
    Probe = "8|" & CStr(CCur(x)) & "|" & CStr(CCur(-x)) & "|" & CStr(CCur(y)) & "|" & CStr(CCur(z))
End Function
