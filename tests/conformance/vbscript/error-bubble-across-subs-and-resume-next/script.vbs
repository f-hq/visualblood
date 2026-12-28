Option Explicit
Sub FailDeep()
    Err.Raise 4201, "DeepSrc", "boom"
End Sub
Sub CallIt()
    FailDeep
End Sub
On Error Resume Next
Err.Clear
CallIt
WScript.Echo Err.Number & "|" & Err.Source & "|" & Err.Description
Err.Clear
WScript.Echo Err.Number & "|" & Len(Err.Source) & "|" & Len(Err.Description)
