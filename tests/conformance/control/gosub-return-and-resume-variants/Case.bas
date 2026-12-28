Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim log As String: log = ""
    Dim x As Long: x = 1
    GoSub StepA
    log = log & "afterA;"

    Dim d As Long: d = 0
    Dim q As Long: q = 0
    On Error GoTo FixDiv
    q = 10 \ d
    log = log & "q=" & q & ";"
    On Error GoTo JumpLbl
    q = 10 \ 0
    log = log & "never;"
AfterJump:
    On Error GoTo 0
    Probe = "8|" & log
    Exit Function

StepA:
    log = log & "A1;"
    GoSub StepB
    log = log & "A2;"
    Return

StepB:
    log = log & "B;"
    Return

FixDiv:
    d = 2
    log = log & "fix;"
    Resume

JumpLbl:
    log = log & "jmp;"
    Resume AfterJump
End Function
