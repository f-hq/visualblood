Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim eAsc As Long
    On Error Resume Next
    Err.Clear: Dim k As Integer: k = Asc(""): eAsc = Err.Number
    On Error GoTo 0
    Probe = "8|" & Asc("A") & "," & AscW(ChrW$(945)) & "," & AscB("A") & "," & LenB("AB") & _
        "|" & Chr$(66) & "," & AscW(ChrW$(233)) & "|e=" & eAsc
End Function
