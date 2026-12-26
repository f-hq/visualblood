Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    On Error Resume Next
    Err.Raise vbObjectError + 77, "MySrc", "MyDesc", "myhelp.chm", 4242
    Probe = "8|" & CStr(Err.Number - vbObjectError) & "|" & Err.Source & "|" & Err.Description & "|" & Err.HelpFile & "|" & CStr(Err.HelpContext)
    Err.Clear
    On Error GoTo 0
End Function
