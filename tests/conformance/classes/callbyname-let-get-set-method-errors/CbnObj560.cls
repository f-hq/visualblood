Attribute VB_Name = "CbnObj560"
Option Explicit
Public Name As String
Public Child As CbnObj560
Private mNum As Long
Public Property Get Num() As Long
    Num = mNum
End Property
Public Property Let Num(ByVal v As Long)
    mNum = v + 1
End Property
Public Function AddPair(ByVal a As Long, ByVal b As Long) As Long
    AddPair = a + b + mNum
End Function
