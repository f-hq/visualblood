VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Item"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Title As String
Private mCount As Long
Private mEach As Double

Public Sub Fill(ByVal text As String, ByVal count As Long, ByVal each_ As Double)
    Title = text
    mCount = count
    mEach = each_
End Sub

' Ten or more of a thing are 10% cheaper.
Public Property Get Price() As Double
    Price = mCount * mEach
    If mCount >= 10 Then Price = Cents(Price * 0.9)
End Property
