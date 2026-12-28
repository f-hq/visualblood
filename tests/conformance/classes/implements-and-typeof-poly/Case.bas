Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Dim lg As New LoudGreeter
    lg.Init "HI"
    Dim g As IGreeter
    Set g = lg
    Probe = "8|" & g.Prefix & "|" & g.Say("vba") & "|" & _
            CStr(TypeOf g Is IGreeter) & "|" & CStr(TypeOf g Is LoudGreeter) & "|" & _
            CStr(TypeOf lg Is IGreeter)
End Function
