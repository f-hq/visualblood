Attribute VB_Name = "OrderLogger"
Option Explicit

Public OrderText As String

Public Sub OrderLog(ByVal s As String)
    OrderText = OrderText & s & " "
End Sub
