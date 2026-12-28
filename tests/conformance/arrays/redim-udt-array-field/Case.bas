Attribute VB_Name = "Case"
Option Explicit

Private Type ClusterRec
    Dimension() As Double
End Type

Public Function Probe() As String
    Dim recs(1 To 2) As ClusterRec
    ReDim recs(1).Dimension(2 To 3)
    recs(1).Dimension(2) = 1.5
    recs(1).Dimension(3) = 2.5
    ReDim Preserve recs(1).Dimension(2 To 4)
    recs(1).Dimension(4) = 3.5
    Probe = "8|" & CStr(LBound(recs(1).Dimension)) & ":" & CStr(UBound(recs(1).Dimension)) & "|" & _
        CStr(recs(1).Dimension(2)) & "," & CStr(recs(1).Dimension(3)) & "," & CStr(recs(1).Dimension(4))
End Function
