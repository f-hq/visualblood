Attribute VB_Name = "Case"
Option Explicit

Private Function Mix(Optional ByVal a As Long = 1, Optional ByVal b As Long = 2, Optional ByVal c As Variant) As String
    Mix = a & ":" & b & ":" & IIf(IsMissing(c), "M", CStr(c))
End Function

Public Function Probe() As String
    Probe = "8|" & Mix() & "|" & Mix(, 20) & "|" & Mix(, , 30) & "|" & Mix(c:=30, a:=10) & "|" & Mix(10, c:=30)
End Function
