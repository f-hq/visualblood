VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DefaultBox420"
Option Explicit

Private mVal As String

Public Property Get Value() As String
Attribute Value.VB_UserMemId = 0
    Value = mVal
End Property

Public Property Let Value(ByVal v As String)
    mVal = v
End Property

Public Function IsSame(ByVal other As Object) As Boolean
    IsSame = (Me Is other)
End Function

Private Sub Class_Terminate()
    gTermCount420 = gTermCount420 + 1
End Sub
