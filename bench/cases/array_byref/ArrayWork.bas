Attribute VB_Name = "ArrayWork"
Option Explicit

' Arrays with a negative lower bound, updates through ByRef, ReDim Preserve, and an index that is out
' of range once in each round, which On Error Resume Next steps over.
Private cells(-500 To 500) As Long

Private Sub Bump(ByRef cell As Long, ByVal by As Long)
    cell = (cell * 3 + by) Mod 65521
End Sub

Private Sub Reverse()
    Dim low As Long
    Dim high As Long
    Dim kept As Long
    low = LBound(cells)
    high = UBound(cells)
    Do While low < high
        kept = cells(low)
        cells(low) = cells(high)
        cells(high) = kept
        low = low + 1
        high = high - 1
    Loop
End Sub

Private Function MissedWrites(ByVal index As Long) As Long
    On Error Resume Next
    cells(index) = 1
    If Err.Number = 9 Then MissedWrites = 1
    Err.Clear
End Function

Public Function ArrayRounds(ByVal rounds As Long) As Long
    Dim grown() As Long
    Dim r As Long
    Dim i As Long
    Dim missed As Long
    For i = LBound(cells) To UBound(cells)
        cells(i) = 0
    Next i
    For r = 1 To rounds
        For i = LBound(cells) To UBound(cells)
            Bump cells(i), i + 500 + r
        Next i
        Reverse
        ReDim grown(1 To 1)
        For i = 1 To 50
            ReDim Preserve grown(1 To i)
            grown(i) = cells(i - 25)
        Next i
        missed = missed + MissedWrites(500 + r)
        For i = LBound(grown) To UBound(grown)
            ArrayRounds = (ArrayRounds + grown(i)) Mod 1000003
        Next i
    Next r
    ArrayRounds = ArrayRounds + missed
End Function
