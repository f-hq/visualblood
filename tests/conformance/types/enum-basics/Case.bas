Attribute VB_Name = "Case"
Option Explicit

Private Enum Color
    Red = -1
    Green
    Blue = Green + 10
End Enum

Public Function Probe() As String
    Dim e As Color
    e = Color.Blue
    Probe = "8|" & VarType(e) & "," & Color.Red & "," & Green & "," & e & "," & (Blue + 2)
End Function
