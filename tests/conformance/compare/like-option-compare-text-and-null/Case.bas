Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim n1 As Variant: n1 = (Null Like "*")
    Dim n2 As Variant: n2 = ("a" Like Null)
    Probe = "8|" & CStr("ABC" Like "a*c") & "," & CStr("b" Like "[A-C]") & "," & CStr("abc" = "ABC") & "," & _
        StrComp("abc", "ABC") & "|" & IsNull(n1) & "," & IsNull(n2)
End Function
