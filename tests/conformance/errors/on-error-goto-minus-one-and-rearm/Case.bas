Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim log As String, tries As Long
    On Error GoTo FirstH
    Err.Raise vbObjectError + 512, "S1", "D1"
    GoTo Done
FirstH:
    log = log & "H1:" & (Err.Number - vbObjectError) & ","
    On Error GoTo -1
    log = log & "afterM1:" & Err.Number & ","
    On Error GoTo SecondH
    Err.Raise 42, "S2", "D2"
    GoTo Done
SecondH:
    log = log & "H2:" & Err.Number & ","
    tries = tries + 1
    If tries = 1 Then Resume RetryLbl
    GoTo Done
RetryLbl:
    log = log & "retried:" & Err.Number
Done:
    Probe = "8|" & log
End Function
