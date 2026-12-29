Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As New DefaultBox420
    a = "hello"
    Dim sameMe As Boolean: sameMe = a.IsSame(a)
    Dim s As String: s = a
    Dim isBox As Boolean: isBox = TypeOf a Is DefaultBox420
    Dim nothingSame As Boolean: nothingSame = (Nothing Is Nothing)
    Set a = Nothing
    Probe = "8|" & s & "|" & sameMe & "|" & isBox & "|" & nothingSame & "|" & gTermCount420
End Function
