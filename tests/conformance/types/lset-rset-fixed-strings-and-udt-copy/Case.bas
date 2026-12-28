Attribute VB_Name = "Case"
Option Explicit

Private Type BoxRec
    tag As String * 4
    val As Long
End Type

Public Function Probe() As String
    Dim f6 As String * 6
    LSet f6 = "hi"
    Dim a As String: a = "[" & f6 & "]"
    RSet f6 = "hi"
    Dim b As String: b = "[" & f6 & "]"
    LSet f6 = "abcdefgh"
    Dim c As String: c = "[" & f6 & "]"

    Dim v As String: v = "12345"
    LSet v = "xy"
    Dim d As String: d = "[" & v & "]"
    RSet v = "z"
    Dim e As String: e = "[" & v & "]"

    Dim u1 As BoxRec, u2 As BoxRec
    u1.tag = "AB": u1.val = 77
    LSet u2 = u1
    Probe = "8|" & a & b & c & "|" & d & e & "|[" & u2.tag & "]:" & u2.val
End Function
