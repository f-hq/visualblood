Attribute VB_Name = "EvtSrc560"
Option Explicit
Public Event Ping(ByVal tag As String, ByRef total As Long)
Public Sub Fire(ByVal tag As String, ByRef total As Long)
    RaiseEvent Ping(tag, total)
End Sub
