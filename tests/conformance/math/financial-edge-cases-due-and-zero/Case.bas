Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Round(PV(0, 10, -100, 0, 0), 2) & "|" & _
            Round(FV(0, 10, -100, -500, 0), 2) & "|" & _
            Round(Pmt(0, 10, 1000, 0, 0), 2) & "|" & _
            Round(PV(0.05, 10, -100, 0, 1), 4) & "|" & _
            Round(FV(0.05, 10, -100, 0, 1), 4) & "|" & _
            Round(Pmt(0.05, 10, 1000, 0, 1), 4) & "|" & _
            Round(NPer(0, -100, 1000, 0, 0), 2)
End Function
