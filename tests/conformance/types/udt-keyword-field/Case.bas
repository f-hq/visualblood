Attribute VB_Name = "Case"
Option Explicit

Private Type PictDesc
    Size As Long
    Type As Long
    Name As String
End Type

Public Function Probe() As String
    Dim p As PictDesc
    p.Size = 16
    p.Type = 3
    p.Name = "icon"
    Probe = "8|" & p.Size & "," & p.Type & "," & p.Name
End Function
