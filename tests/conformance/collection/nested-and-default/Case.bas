Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim outer As New Collection
    Dim inner As New Collection
    Dim shelf As New BookShelf
    Dim late As Object
    Dim s As String
    outer.Add inner, "in"
    inner.Add 5
    inner.Add 6, "six"
    s = CStr(outer("in")(1)) & CStr(outer(1)(2)) & CStr(outer!in!six) & CStr(outer(1).Count) & " "
    shelf.Books.Add "x"
    shelf.Books.Add "y", "why"
    shelf.Notes.Add "z"
    Set late = shelf
    s = s & shelf.Books(1) & shelf.Books("why") & shelf.Notes(1) & " " & late.Books(2) & late.Notes(1) & " "
    With shelf.Books
        .Add "w"
        s = s & .Item(3) & !why & CStr(.Count)
    End With
    Probe = CStr(VarType(s)) & "|" & s
End Function
