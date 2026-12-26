Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As Object
    Set c = New Collection
    c.Add Key:="first", Item:="one"
    c.Add After:=1, Item:="two", Key:="second"
    c.Add Before:=1, Item:="zero"
    Dim early As New NamedCalcB10
    early.Tag(suffix:="!") = "hi"
    Dim lateObj As Object
    Set lateObj = early
    Dim errNo As Long
    On Error Resume Next
    Dim junk As Variant
    junk = lateObj.Calc(nope:=1)
    errNo = Err.Number
    Err.Clear
    Probe = "8|" & c(1) & "," & c("first") & "," & c(3) & "|" & early.Calc(b:=20, a:=5) & "|" & lateObj.Calc(b:=30, a:=4) & "|" & lateObj.Tag(suffix:="?") & "|" & errNo
End Function
