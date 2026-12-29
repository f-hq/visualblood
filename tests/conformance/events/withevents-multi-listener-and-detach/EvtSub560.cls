Attribute VB_Name = "EvtSub560"
Option Explicit
Public WithEvents Src As EvtSrc560
Public Log As String
Public Delta As Long
Private Sub Src_Ping(ByVal tag As String, ByRef total As Long)
    Log = Log & tag & ";"
    total = total + Delta
End Sub
