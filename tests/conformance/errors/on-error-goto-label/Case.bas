Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    Dim errNum As Long
    On Error GoTo Handler
    v = 1 / 0
    errNum = 0
    GoTo Done
Handler:
    errNum = Err.Number
Done:
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
