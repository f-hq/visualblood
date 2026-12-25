Attribute VB_Name = "Case"
Option Explicit
Option Compare Binary

Public Function Probe() As String
    Probe = "8|" & ("a" = "A") & "," & ("é" = "É") & "," & ("AbC" Like "a*c") & "," & InStr(1, "Hello", "ELL") & "," & InStrRev("Hello", "L") & "," & InStr(1, "Hello", "ell", vbBinaryCompare) & "," & Replace("aBa", "b", "x") & "," & StrComp("A", "a")
End Function
