Attribute VB_Name = "NamesHelper"
Option Explicit

Public Const NAMES_TAG As String = "tag"
Public NamesTotal As Long

Private Function Secret() As String
    Secret = "helper"
End Function

Public Function NamesCall() As String
    NamesCall = Secret()
End Function

Public Function Twice(ByVal n As Long) As Long
    Twice = n * 2
End Function

Public Sub NamesReset()
    NamesTotal = 0
End Sub
