Attribute VB_Name = "Case"
Option Explicit

Private Sub Boom()
    Err.Raise 1234
End Sub

Private Function RecoverWithGotoMinus1() As String
    Dim stage As Long
    On Error GoTo Handler
    stage = 1
    Err.Raise 11
    stage = 2
    Err.Raise 13
    RecoverWithGotoMinus1 = "done"
    Exit Function
Handler:
    Dim n As Long: n = Err.Number
    If stage = 1 Then
        stage = 2
        On Error GoTo -1
        On Error GoTo Handler2
        Err.Raise 13
    End If
    RecoverWithGotoMinus1 = "h1:" & n
    Exit Function
Handler2:
    RecoverWithGotoMinus1 = "h2:" & Err.Number
End Function

Public Function Probe() As String
    On Error Resume Next
    Boom
    Dim e1 As Long: e1 = Err.Number
    Err.Clear
    Dim e2 As Long: e2 = Err.Number
    On Error GoTo 0
    Probe = "8|bubble=" & e1 & ",clr=" & e2 & "|rec=" & RecoverWithGotoMinus1()
End Function
