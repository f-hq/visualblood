Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim s1 As String, s2 As String
    Select Case "B"
        Case "a" To "c"
            s1 = "range"
        Case Else
            s1 = "miss"
    End Select
    Select Case "HELLO"
        Case "world", "hello"
            s2 = "hit"
        Case Else
            s2 = "miss"
    End Select
    Dim l1 As Boolean, l2 As Boolean, l3 As Boolean
    l1 = ("Beta" Like "[a-c]*")
    l2 = ("ALPHA" Like "a?p*")
    l3 = ("delta" Like "[!A-C]*")
    Dim r1 As Long, r2 As Long, r3 As String, arr As Variant
    r1 = InStr(1, "AbCdEf", "cde")
    r2 = InStrRev("AbCdEfCd", "cd")
    r3 = Replace("Foo bar FOO", "foo", "baz")
    arr = Filter(Array("Apple", "banana", "APRICOT"), "ap")
    Probe = "8|" & s1 & "," & s2 & "|" & CStr(l1) & "," & CStr(l2) & "," & CStr(l3) & "|" & r1 & "," & r2 & "," & r3 & "|" & Join(arr, ";")
End Function
