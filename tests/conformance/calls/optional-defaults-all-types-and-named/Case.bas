Attribute VB_Name = "Case"
Option Explicit

Private Function Mix(Optional ByVal a As String = "def", _
                     Optional ByVal n As Long = 42, _
                     Optional ByVal flag As Boolean = True, _
                     Optional ByVal v As Variant) As String
    Mix = a & ":" & n & ":" & flag & ":" & IsMissing(v)
End Function

Public Function Probe() As String
    Probe = "8|" & Mix() & "|" & Mix(, 7) & "|" & Mix(flag:=False, a:="hi") & "|" & Mix(v:=99)
End Function
