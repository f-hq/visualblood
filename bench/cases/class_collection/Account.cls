VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Account"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mBalance As Long
Private mName As String

Public Property Get Balance() As Long
    Balance = mBalance
End Property

Public Property Let Balance(ByVal amount As Long)
    mBalance = amount Mod 65521
End Property

Public Property Get Name() As String
    Name = mName
End Property

Public Property Let Name(ByVal text As String)
    mName = text
End Property

Public Sub Deposit(ByVal amount As Long)
    Balance = Balance + amount
End Sub

Private Sub Class_Terminate()
    ClosedAccounts = ClosedAccounts + 1
End Sub
