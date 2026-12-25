Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a%
    Dim b&
    Dim c!
    Dim d#
    Dim e@
    Dim s$
    Dim f^
    a% = 7
    b& = 100000
    c! = 2.5
    d# = 3.25
    e@ = 12.3456
    s$ = "ok"
    f^ = 5000000000^
    Probe = "8|" & TypeName(a%) & ":" & a% & "," & TypeName(b&) & ":" & b& & "," & TypeName(c!) & ":" & c! & "," & TypeName(d#) & ":" & d# & "," & TypeName(e@) & ":" & e@ & "," & TypeName(s$) & ":" & s$ & "," & TypeName(f^) & ":" & f^
End Function
