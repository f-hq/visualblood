Attribute VB_Name = "Case"
Option Explicit

Private Static Function AllStatic(ByVal stepVal As Long) As String
    Dim acc As Long
    Dim tag As String
    acc = acc + stepVal
    tag = tag & CStr(stepVal)
    AllStatic = acc & ":" & tag
End Function

Public Function Probe() As String
    Dim a As New CStatInst
    Dim b As New CStatInst
    Dim r As String
    r = a.Bump() & "," & a.Bump() & "," & b.Bump() & "," & a.Bump()
    r = r & "|" & AllStatic(2) & "|" & AllStatic(5)
    Probe = r
End Function
