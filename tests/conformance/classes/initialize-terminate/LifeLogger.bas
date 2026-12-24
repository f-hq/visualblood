Attribute VB_Name = "LifeLogger"
Option Explicit

Public LifeText As String

Public Sub LifeLog(ByVal s As String)
    LifeText = LifeText & s & " "
End Sub
