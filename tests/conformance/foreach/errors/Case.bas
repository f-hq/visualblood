Attribute VB_Name = "Case"
Option Explicit

Private Function Try(ByVal source As Variant) As String
    Dim x As Variant
    On Error GoTo Failed
    For Each x In source
        Try = Try & "in"
    Next x
    Exit Function
Failed:
    Try = Try & CStr(Err.Number) & " "
End Function

Public Function Probe() As String
    Dim c As New Collection
    Dim none As Collection
    Dim item As EachItem
    Dim a() As Long
    Dim x As Variant
    Dim s As String
    s = Try(5) & Try(Empty) & Try(Nothing) & Try(New EachItem)
    c.Add New EachItem
    c.Add 5
    On Error Resume Next
    For Each item In c
        s = s & "item" & CStr(Err.Number) & " "
    Next item
    s = s & CStr(Err.Number) & CStr(item Is Nothing) & " "
    Err.Clear
    For Each x In none
        s = s & "body" & CStr(Err.Number) & " "
    Next x
    s = s & CStr(Err.Number) & " "
    Err.Clear
    For Each x In a
        s = s & "body" & CStr(Err.Number) & " "
    Next x
    s = s & CStr(Err.Number)
    Probe = CStr(VarType(s)) & "|" & s
End Function
