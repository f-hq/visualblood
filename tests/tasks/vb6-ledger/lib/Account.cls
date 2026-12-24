VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Account"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mName As String
Private mBalance As Double

Public Property Get Name() As String
    Name = mName
End Property

Public Property Let Name(ByVal value As String)
    mName = value
End Property

Public Property Get Balance() As Double
    Balance = mBalance
End Property

Public Sub Add(ByVal amount As Double)
    If mBalance + amount < 0 Then Err.Raise vbObjectError + 100, "Account", mName & " has only " & mBalance
    mBalance = mBalance + amount
End Sub
