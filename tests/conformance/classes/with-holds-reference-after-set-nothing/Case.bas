Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As New WithRef590
    o.Name = "alive"
    Dim seen As String
    With o
        Set o = Nothing
        seen = .Name & "|" & (o Is Nothing)
        .Name = "mutated"
        seen = seen & "|" & .Name
    End With
    Probe = "8|" & seen
End Function
