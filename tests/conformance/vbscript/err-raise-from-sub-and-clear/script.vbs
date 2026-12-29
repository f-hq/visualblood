Option Explicit
Sub Boom()
    Err.Raise vbObjectError + 7, "ModX", "BadX"
End Sub
On Error Resume Next
Dim n1, n2, s2, d2, n3
Err.Raise 11
n1 = Err.Number
Err.Clear
Boom
n2 = Err.Number - vbObjectError
s2 = Err.Source
d2 = Err.Description
Err.Clear
n3 = Err.Number
On Error GoTo 0
WScript.Echo n1 & "|" & n2 & ":" & s2 & ":" & d2 & "|" & n3
