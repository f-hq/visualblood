Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    Dim errNum As Long
    Dim ranNext As Long
    ranNext = 0
    On Error GoTo Handler
    v = 1 / 0
    ranNext = 1
    GoTo Done
Handler:
    errNum = Err.Number
    Resume Next
Done:
    On Error GoTo 0
    Probe = CStr(VarType(CStr(errNum) & "," & CStr(ranNext))) & "|" & CStr(errNum) & "," & CStr(ranNext)
End Function
