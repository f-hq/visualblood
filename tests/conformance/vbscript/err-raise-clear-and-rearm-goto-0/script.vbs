Option Explicit
Sub Boom()
    On Error Resume Next
    Dim z
    z = 1 / 0
    WScript.Echo "in1=" & Err.Number
    Err.Clear
    On Error GoTo 0
    Err.Raise 1001, "BoomSrc", "BoomDesc"
End Sub
On Error Resume Next
Boom
WScript.Echo "out=" & Err.Number & "|" & Err.Source & "|" & Err.Description
Err.Clear
WScript.Echo "cleared=" & Err.Number
