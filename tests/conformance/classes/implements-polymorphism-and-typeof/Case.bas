Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As New Rect500
    Dim t As New Tri500
    Dim s1 As IShape500: Set s1 = r
    Dim s2 As IShape500: Set s2 = t
    Dim n As IShape500: Set n = Nothing
    Dim out As String
    out = s1.Tag & ":" & s1.Area(3, 4) & "|" & s2.Tag & ":" & s2.Area(3, 4)
    Dim tNothing As Boolean, eNothing As Long
    On Error Resume Next
    Err.Clear
    tNothing = (TypeOf n Is IShape500)
    eNothing = Err.Number
    On Error GoTo 0
    out = out & "|" & (TypeOf s1 Is IShape500) & "," & (TypeOf s1 Is Rect500) & "," & (TypeOf s1 Is Tri500) & "," & tNothing & ":E" & eNothing
    out = out & "|" & TypeName(s1) & "," & TypeName(s2) & "," & TypeName(n)
    Probe = "8|" & out
End Function
