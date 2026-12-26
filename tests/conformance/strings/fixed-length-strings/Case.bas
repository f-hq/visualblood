Attribute VB_Name = "Case"
Option Explicit

Private Type FixedRec
    Code As String * 4
    Num As Long
End Type

Public Function Probe() As String
    Dim s As String * 5
    Dim initLen As Long, initIsSpaces As Boolean
    initLen = Len(s)
    initIsSpaces = (s = "     ")
    s = "ab"
    Dim padded As String
    padded = s
    s = "abcdefg"
    Dim trunc As String
    trunc = s
    Dim r As FixedRec
    Dim rInit As Boolean
    rInit = (r.Code = "    ")
    r.Code = "X"
    Dim rPad As String
    rPad = r.Code
    r.Code = "WXYZQ"
    Probe = "8|" & initLen & "," & initIsSpaces & ",[" & padded & "]," & Len(padded) & ",[" & trunc & "]," & Len(trunc) & "," & rInit & ",[" & rPad & "],[" & r.Code & "]"
End Function
