Attribute VB_Name = "Case"
Option Explicit

Private gTicks As Long

Private Function Tick(ByVal v As Long) As Long
    gTicks = gTicks + 1
    Tick = v
End Function

Public Function Probe() As String
    gTicks = 0
    Dim rIif As Long: rIif = IIf(True, Tick(10), Tick(20))
    Dim tIif As Long: tIif = gTicks
    gTicks = 0
    Dim rCh As Variant: rCh = Choose(2, Tick(1), Tick(2), Tick(3))
    Dim tCh As Long: tCh = gTicks
    Dim ch0 As Variant: ch0 = Choose(0, "a", "b")
    Dim sw1 As Variant: sw1 = Switch(False, "a", True, "b", True, "c")
    Dim sw0 As Variant: sw0 = Switch(False, "a")
    Dim p1 As String: p1 = Partition(0, 0, 99, 10)
    Dim p2 As String: p2 = Partition(25, 0, 99, 10)
    Dim p3 As String: p3 = Partition(-5, 0, 99, 10)
    Dim p4 As String: p4 = Partition(100, 0, 99, 10)
    Probe = "8|" & rIif & ":" & tIif & "|" & rCh & ":" & tCh & "," & IsNull(ch0) & "|" & sw1 & "," & IsNull(sw0) & "|[" & p1 & "][" & p2 & "][" & p3 & "][" & p4 & "]"
End Function
