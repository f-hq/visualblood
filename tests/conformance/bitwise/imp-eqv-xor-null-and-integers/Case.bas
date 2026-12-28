Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n As Variant: n = Null
    Dim b As Byte: b = 5
    Dim i As Integer: i = 5
    Dim r As String
    r = CStr(True Imp True) & "," & CStr(True Imp False) & "," & CStr(False Imp True) & "," & CStr(False Imp False)
    r = r & "|" & CStr(False Imp n) & "," & CStr(n Imp True) & "," & CStr(IsNull(True Imp n)) & "," & CStr(IsNull(n Imp False)) & "," & CStr(IsNull(n Imp n))
    r = r & "|" & CStr(True Eqv True) & "," & CStr(True Eqv False) & "," & CStr(False Eqv False) & "," & CStr(IsNull(True Eqv n))
    r = r & "|" & CStr(12 Imp 10) & "," & CStr(12 Eqv 10) & "," & CStr(12 Xor 10)
    r = r & "|" & CStr(Not b) & ":" & CStr(VarType(Not b)) & "," & CStr(Not i) & ":" & CStr(VarType(Not i))
    Probe = "8|" & r
End Function
