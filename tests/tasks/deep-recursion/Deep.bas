Attribute VB_Name = "Deep"
Option Explicit

' Calls itself without end. On Error in each call must not hide the limit.
Sub Main()
    Debug.Print Down(1)
End Sub

Private Function Down(ByVal n As Long) As Long
    On Error Resume Next
    Down = Down(n + 1) + 1
End Function
