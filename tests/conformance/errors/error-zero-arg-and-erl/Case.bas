Attribute VB_Name = "Case"
Option Explicit

Private Sub Boom200()
200 Err.Raise 11
End Sub

Public Function Probe() As String
    Dim e0 As String, e11 As String, ecust As String, ecustD As String
    Dim erl100 As Long, erlClr As Long, erlBubble As Long
    Dim z As Long
    e0 = Error
    On Local Error Resume Next
100 z = 1 / 0
    e11 = Error
    erl100 = Erl
    Err.Clear
    erlClr = Erl
    Err.Raise 1001, "MySrc", "CustomMsg"
    ecust = Error
    ecustD = Error$
    Err.Clear
150 Boom200
    erlBubble = Erl
    Err.Clear
    On Local Error GoTo 0
    Probe = "8|" & e0 & "|" & e11 & "|" & ecust & "|" & ecustD & "|" & CStr(erl100) & "," & CStr(erlClr) & "," & CStr(erlBubble)
End Function
