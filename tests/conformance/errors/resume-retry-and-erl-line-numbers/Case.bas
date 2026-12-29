Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim tries As Long, d As Long, log As String
    On Error GoTo Handler
10  d = 0
20  tries = tries + 1
30  Dim q As Long: q = 100 \ d
40  log = log & "ok=" & q & ",erl=" & Erl
    Probe = "8|" & log
    Exit Function
Handler:
    log = log & "err" & Err.Number & "@" & Erl & ";"
    d = 4
    Resume
End Function
