Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim fmt As String: fmt = "+0;-0;zero;nil"
    Probe = "8|" & Format(7, fmt) & "|" & Format(-7, fmt) & "|" & Format(0, fmt) & "|" & _
        Format(Null, fmt) & "|" & Format(Empty, fmt) & "|" & Format("abc", "@;none")
End Function
