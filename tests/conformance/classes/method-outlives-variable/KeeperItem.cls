VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "KeeperItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String

Public Sub Leave()
    Set KeepItem = Nothing
    KeepText = KeepText & "still:" & Name & " "
End Sub

Private Sub Class_Terminate()
    KeepText = KeepText & "end:" & Name & " "
End Sub
