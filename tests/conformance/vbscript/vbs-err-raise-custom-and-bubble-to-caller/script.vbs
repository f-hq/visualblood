Option Explicit
Sub Boom()
    Err.Raise vbObjectError + 77, "MyMod", "custom-boom"
End Sub
Sub CallIt()
    On Error Resume Next
    Err.Clear
    Boom
    WScript.Echo (Err.Number - vbObjectError) & "|" & Err.Source & "|" & Err.Description
    Err.Clear
    WScript.Echo Err.Number & "|" & Len(Err.Description)
    On Error GoTo 0
End Sub
CallIt
