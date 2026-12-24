Attribute VB_Name = "Money"
Option Explicit

' The sign below is one byte in the code page of the file.
Public Function Shown(ByVal cents As Long) As String
    Shown = "€" & CStr(cents / 100)
End Function
