Attribute VB_Name = "Case"
Option Explicit

Private Function StepCount(ByVal addVal As Long) As String
    Static total As Long
    Static hist() As Long
    Static count As Long
    count = count + 1
    total = total + addVal
    ReDim Preserve hist(1 To count)
    hist(count) = total
    StepCount = count & ":" & total & ":" & hist(count)
End Function

Private Static Function AllStatic(ByVal x As Long) As Long
    Dim acc As Long
    acc = acc + x
    AllStatic = acc
End Function

Public Function Probe() As String
    Probe = "8|" & StepCount(5) & "|" & StepCount(7) & "|" & StepCount(3) & "|" & _
            AllStatic(10) & "," & AllStatic(20) & "," & AllStatic(5)
End Function
