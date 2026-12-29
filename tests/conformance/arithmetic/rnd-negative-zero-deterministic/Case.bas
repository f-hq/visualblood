Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r1 As Single, r2 As Single, r3 As Single, r4 As Single
    r1 = Rnd(-1)
    r2 = Rnd(0)
    r3 = Rnd(-1)
    r4 = Rnd(1)
    Dim eq12 As Boolean: eq12 = (r1 = r2)
    Dim eq13 As Boolean: eq13 = (r1 = r3)
    Dim r5 As Single: r5 = Rnd(-1)
    Dim r6 As Single: r6 = Rnd(1)
    Dim eq46 As Boolean: eq46 = (r4 = r6)
    Probe = "8|" & eq12 & "|" & eq13 & "|" & eq46 & "|" & (r1 > 0 And r1 < 1) & "|" & (r4 > 0 And r4 < 1)
End Function
