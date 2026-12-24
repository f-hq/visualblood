Attribute VB_Name = "Case"
Option Explicit

Private mCount As Long
Private mText As String
Private mAny As Variant
Private mItems(1 To 3) As Integer
Private mList() As Long
Public mTotal As Double

Private Function Tick() As Long
    mCount = mCount + 1
    mText = mText & CStr(mCount)
    mItems(2) = mItems(2) + 10
    mTotal = mTotal + 0.5
    Tick = mCount
End Function

Private Sub Grow(n As Long)
    n = n + 5
End Sub

Public Function Probe() As String
    Dim s As String
    s = CStr(mCount) & "[" & mText & "]" & CStr(IsEmpty(mAny)) & " "
    s = s & CStr(Tick()) & CStr(Tick()) & CStr(Tick()) & " "
    Grow mCount
    ReDim mList(2 To 4)
    mList(3) = mCount
    Grow mList(3)
    mAny = mList(3)
    s = s & mText & " " & CStr(mCount) & " " & CStr(mItems(2)) & " " & CStr(mTotal) & " " & CStr(mAny)
    mCount = 0
    mText = ""
    mAny = Empty
    mItems(2) = 0
    mTotal = 0
    Probe = CStr(VarType(s)) & "|" & s
End Function
