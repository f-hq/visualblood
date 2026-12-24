VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OrderItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public Num As Long

Public Function Add(ByVal n As Long) As Long
    Add = Num + n
End Function

Private Sub Class_Terminate()
    OrderLog Name
End Sub
