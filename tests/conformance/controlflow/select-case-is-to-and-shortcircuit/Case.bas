Attribute VB_Name = "Case"
Option Explicit

Private hits As Long

Private Function Tick(ByVal v As Long) As Long
    hits = hits + 1
    Tick = v
End Function

Private Function Classify(ByVal x As Long) As String
    Select Case Tick(x)
        Case Is < 0
            Classify = "neg"
        Case 0, 1 To 5
            Classify = "low"
        Case Tick(6), 7 To 10
            Classify = "mid"
        Case Else
            Classify = "hi"
    End Select
End Function

Public Function Probe() As String
    hits = 0
    Dim r1 As String: r1 = Classify(-3) & "," & hits
    hits = 0
    Dim r2 As String: r2 = Classify(3) & "," & hits
    hits = 0
    Dim r3 As String: r3 = Classify(6) & "," & hits
    hits = 0
    Dim r4 As String: r4 = Classify(20) & "," & hits
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4
End Function
