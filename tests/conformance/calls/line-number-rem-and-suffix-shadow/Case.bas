Attribute VB_Name = "Case"
Option Explicit

Private Function Num() As Long
    Num = 7
End Function

Private Function Trim(ByVal s As Variant) As String
    Trim = "[" & VBA.Trim$(s) & "]"
End Function

Public Function Probe() As String
    Dim x As Long
10  Rem comment after line number
    x = Num&()
20  x = x + 3
    Probe = "8|" & CStr(x) & "|" & Trim("  hi  ")
End Function
