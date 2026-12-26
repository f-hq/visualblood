Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As Byte
    Dim bl As Boolean
    Dim i As Integer
    Dim l As Long
    Dim sg As Single
    Dim d As Double
    Dim cu As Currency
    Dim dt As Date
    Dim ll As LongLong
    Probe = "8|" & Len(b) & "," & Len(bl) & "," & Len(i) & "," & Len(l) & "," & Len(sg) & "," & Len(d) & "," & Len(cu) & "," & Len(dt) & "," & Len(ll) & "," & VarType(Len(l))
End Function
