Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim e As Variant
    Probe = "8|" & (e = 0) & "," & (e = "") & "," & (e = False) & "|" & (e & "x") & "," & (Null & "x") & "|" & IsNull(Null + 1) & "," & IsNull(Null = Null) & "," & IsNull(Null <> 1) & "|" & CBool(0) & "," & CBool(-5) & "," & CBool("True")
End Function
