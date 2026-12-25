Attribute VB_Name = "Case"
Option Explicit

Private Sub MutateByte(ByRef x As Byte)
    x = 99
End Sub

Public Function Probe() As String
    Dim ba() As Byte
    ReDim ba(0 To 2)
    ba(0) = 65
    ba(1) = 66
    Dim r As String
    r = VarType(ba) & "," & TypeName(ba) & "," & ba(0) & "," & ba(2)
    ReDim Preserve ba(0 To 4)
    MutateByte ba(1)
    r = r & "," & UBound(ba) & "," & ba(1)
    Erase ba
    ReDim ba(0 To 1)
    r = r & "," & ba(0)
    Probe = "8|" & r
End Function
