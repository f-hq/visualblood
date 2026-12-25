Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim d As New DualImplB7
    Dim a As IFirstB7
    Dim b As ISecondB7
    Set a = d
    Set b = d
    Probe = "8|" & a.Name() & "," & b.Name() & "," & (a Is b)
End Function
