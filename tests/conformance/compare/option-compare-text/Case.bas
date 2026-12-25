Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim s As String
    Select Case "b"
        Case "A" To "C": s = "hit"
        Case Else: s = "miss"
    End Select
    Probe = "8|" & ("a" = "A") & "," & ("a" < "B") & "," & ("é" = "É") & "," & ("é" = "e") & "," & ("ß" = "ss") & "," & ("AbC" Like "a*c") & "," & ("AbC" Like "[a-z]*") & "," & InStr(1, "Hello", "ell") & "," & InStrRev("Hello", "L") & "," & InStr(1, "Hello", "ELL", vbBinaryCompare) & "," & Replace("aBa", "b", "x") & "," & Replace("aBa", "b", "x", 1, -1, vbBinaryCompare) & "," & s & "," & StrComp("a", "A")
End Function
