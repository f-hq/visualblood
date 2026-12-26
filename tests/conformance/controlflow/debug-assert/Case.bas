Attribute VB_Name = "Case"
Option Explicit

Private mHits As Long

Private Function Hit(ByVal ok As Boolean) As Boolean
    mHits = mHits + 1
    Hit = ok
End Function

Public Function Probe() As String
    mHits = 0
    Debug.Assert True
    Debug.Assert Hit(True)
    Probe = "8|" & mHits
End Function
