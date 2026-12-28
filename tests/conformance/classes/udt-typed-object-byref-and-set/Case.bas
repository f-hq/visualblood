Attribute VB_Name = "Case"
Option Explicit

Private Type Holder
    c As Collection
    a(1 To 2) As Collection
End Type

Private Sub InitColl(ByRef x As Collection, ByVal tag As String)
    Set x = New Collection
    x.Add tag
End Sub

Public Function Probe() As String
    Dim t As Holder
    InitColl t.c, "one"
    InitColl t.a(1), "two"
    Probe = "8|" & CStr(t.c Is Nothing) & "," & CStr(t.c(1)) & "|" & CStr(t.a(1) Is Nothing) & "," & CStr(t.a(1)(1))
End Function
