Attribute VB_Name = "Case"
Option Explicit

Private Function ShowV(ByVal v As Variant) As String
    If IsNull(v) Then
        ShowV = "Null"
    Else
        ShowV = CStr(v)
    End If
End Function

Public Function Probe() As String
    Dim p1 As String, p2 As String, p3 As String
    p1 = CStr(True Imp True) & "," & CStr(True Imp False) & "," & CStr(False Imp True) & "," & CStr(False Imp False)
    p2 = CStr(True Eqv True) & "," & CStr(True Eqv False) & "," & CStr(False Eqv False) & "|" & (10 Eqv 12) & "," & (10 Imp 12)
    p3 = ShowV(True Imp Null) & "," & ShowV(False Imp Null) & "," & ShowV(Null Imp True) & "," & ShowV(Null Imp False) & "," & ShowV(Null Eqv False)
    Probe = "8|" & p1 & "|" & p2 & "|" & p3
End Function
