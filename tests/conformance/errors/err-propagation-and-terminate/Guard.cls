Attribute VB_Name = "Guard"
Option Explicit
Public Tag As String
Public LogBox As Collection

Private Sub Class_Terminate()
    If Not LogBox Is Nothing Then LogBox.Add "term:" & Tag
End Sub
