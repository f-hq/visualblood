Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As Date
    d = DateTime.DateSerial(2024, 1, 2)
    Probe = "8|" & VBA.Strings.Mid$("abcd", 2, 2) & "|" & Strings.Replace$("a-b", "-", "+") & "|" & CStr(VBA.Math.Sqr(9)) & "|" & Conversion.CStr(42) & "|" & CStr(Information.IsNull(Null)) & "|" & CStr(Interaction.IIf(True, "y", "n")) & "|" & CStr(DateTime.Year(d)) & "-" & CStr(DateTime.Month(d)) & "-" & CStr(DateTime.Day(d))
End Function
