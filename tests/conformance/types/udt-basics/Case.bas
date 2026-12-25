Attribute VB_Name = "Case"
Option Explicit

Private Type InnerPt
    X As Long
    Y As Long
End Type

Private Type OuterRec
    Name As String
    Pt As InnerPt
    Nums(0 To 2) As Byte
End Type

Public Function Probe() As String
    Dim u1 As OuterRec, u2 As OuterRec
    u1.Name = "hi"
    u1.Pt.X = 10
    u1.Nums(1) = 7
    u2 = u1
    u2.Pt.X = 99
    u2.Nums(1) = 42
    With u1
        .Pt.Y = 55
    End With
    Probe = "8|" & u1.Name & "," & u1.Pt.X & "," & u1.Nums(1) & "," & u2.Pt.X & "," & u2.Nums(1) & "," & u1.Pt.Y
End Function
