Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim ops(1 To 2) As IOpPoly
    Set ops(1) = New CAddOp
    Set ops(2) = New CMulOp
    Dim s As String
    s = ops(1).Apply(3, 4) & "," & ops(2).Apply(3, 4)
    s = s & "|" & TypeName(ops(1)) & "," & TypeName(ops(2))
    s = s & "|" & CStr(TypeOf ops(1) Is IOpPoly) & "," & CStr(TypeOf ops(1) Is CAddOp) & "," & CStr(TypeOf ops(1) Is CMulOp)
    Probe = s
End Function
