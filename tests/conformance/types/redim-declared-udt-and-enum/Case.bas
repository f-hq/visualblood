Attribute VB_Name = "Case"
Option Explicit

Private Type RecW5
    N As Long
    Tag As String
End Type

Private Enum KindW5
    KAlpha = 10
    KBeta = 20
End Enum

Private mRecs() As RecW5
Private mKinds() As KindW5

Public Function Probe() As String
    ReDim mRecs(1 To 2) As RecW5
    mRecs(1).N = 7
    mRecs(1).Tag = "a"
    mRecs(2).N = 9
    mRecs(2).Tag = "b"
    ReDim Preserve mRecs(1 To 3) As RecW5
    mRecs(3).N = 11
    mRecs(3).Tag = "c"

    ReDim mKinds(1 To 2) As KindW5
    mKinds(1) = KAlpha
    mKinds(2) = KBeta
    ReDim Preserve mKinds(1 To 3) As KindW5
    mKinds(3) = KAlpha + KBeta

    Probe = "8|" & mRecs(1).N & ":" & mRecs(1).Tag & "," & mRecs(2).N & ":" & mRecs(2).Tag & "," & mRecs(3).N & ":" & mRecs(3).Tag & "|" & mKinds(1) & "," & mKinds(2) & "," & mKinds(3)
End Function
