VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FieldItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Num As Long
Private mList() As String
Private mGrid(0 To 1) As Long

Private Sub Bump(n As Long)
    n = n + 10
End Sub

Public Function ChangeOwn() As Long
    Bump Num
    Bump mGrid(1)
    Bump mGrid(1)
    ChangeOwn = Num + mGrid(1)
End Function

Public Function Fill(ByVal n As Long) As String
    Dim i As Long
    ReDim mList(1 To n)
    For i = 1 To n
        mList(i) = CStr(i)
        Fill = Fill & mList(i)
    Next
    ReDim Preserve mList(1 To n + 1)
    Fill = Fill & "[" & mList(n + 1) & mList(1) & "]" & CStr(UBound(mList))
End Function
