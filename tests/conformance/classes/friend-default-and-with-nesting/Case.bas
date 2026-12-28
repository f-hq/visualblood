Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim outer As New NodeBox, mid As New NodeBox
    outer.Tag = "A"
    mid.Tag = "B"
    With outer
        With mid
            With New NodeBox
                .Tag = "T"
                Set .LogOwner = outer
                outer.LogBuf = outer.LogBuf & .Tag & ","
            End With
            outer.LogBuf = outer.LogBuf & .Tag & ","
        End With
        outer.LogBuf = outer.LogBuf & .Tag & "," & .Secret
    End With
    Probe = "8|" & outer.LogBuf
End Function
