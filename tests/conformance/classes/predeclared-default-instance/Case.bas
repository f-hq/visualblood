Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim other As New PredeclaredB7
    Dim same As PredeclaredB7
    PredeclaredB7.Count = 10
    Set same = PredeclaredB7
    other.Count = 50
    Probe = "8|" & PredeclaredB7.Inc(5) & "," & same.Count & "," & other.Count & "," & (same Is PredeclaredB7) & "," & (other Is PredeclaredB7) & "," & TypeName(PredeclaredB7)
End Function
