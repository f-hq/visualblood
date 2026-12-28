Attribute VB_Name = "Case"
Option Explicit

Private Function MakeArr() As String()
    Dim a(1 To 2) As String
    a(1) = "x"
    a(2) = "y"
    MakeArr = a
End Function

Private Function TakeArr(a() As String) As String
    a(2) = "z"
    TakeArr = a(1) & "-" & a(2)
End Function

Public Function Probe() As String
    Dim direct As String
    direct = TakeArr(MakeArr())
    Dim localArr() As String
    localArr = MakeArr()
    Dim viaLocal As String
    viaLocal = TakeArr(localArr)
    Probe = "8|" & direct & "|" & viaLocal & "|" & localArr(2)
End Function
