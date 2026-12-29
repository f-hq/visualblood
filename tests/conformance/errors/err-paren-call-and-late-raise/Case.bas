Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n1 As Long, n2 As Long, n3 As Long, n4 As Long, n5 As Long
    Dim d1 As String, s1 As String
    Dim e As Object
    On Error Resume Next
    Err().Raise 13, "SrcA", "BadVal"
    n1 = Err().Number
    s1 = Err().Source
    d1 = Err().Description
    n2 = Err()
    Err().Number = 7
    n3 = Err().Number
    Set e = Err()
    e.Raise 11, "SrcB", "DivZero"
    n4 = Err().Number
    Err().Clear
    n5 = Err().Number
    Probe = "8|" & n1 & "," & s1 & "," & d1 & "|" & n2 & "," & n3 & "|" & n4 & "," & n5
End Function
