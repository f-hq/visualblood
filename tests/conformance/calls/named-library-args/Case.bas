Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r2 As String
    Dim r3 As String
    Dim r4 As String
    Dim r5 As String
    Dim e As String
    Dim arr As Variant
    Dim filtered As Variant
    r2 = Replace(Replace:="X", Expression:="a-b-a", Find:="a", Count:=1)
    r3 = Mid$(Length:=5, Start:=7, String:="VisualBlood")
    r4 = Format$(Format:="0.00", Expression:=3.5)
    r5 = Format$(DateAdd(Number:=5, Interval:="d", Date:=DateSerial(2026, 1, 10)), "yyyy-mm-dd")
    arr = Array("apple", "banana", "apricot")
    filtered = Filter(SourceArray:=arr, Match:="ap", Include:=False, Compare:=vbTextCompare)
    On Error Resume Next
    Err.Raise Description:="boom", Number:=1234
    e = Err.Number & ":" & Err.Description
    Err.Clear
    Probe = "8|" & r2 & "|" & r3 & "|" & r4 & "|" & r5 & "|" & filtered(0) & "|" & e
End Function
