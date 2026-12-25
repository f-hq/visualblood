VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DualImplB7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IFirstB7
Implements ISecondB7

Private Function IFirstB7_Name() As String
    IFirstB7_Name = "first"
End Function

Private Function ISecondB7_Name() As String
    ISecondB7_Name = "second"
End Function
