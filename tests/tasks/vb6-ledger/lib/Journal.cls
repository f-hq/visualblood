VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Journal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mAccounts As Collection
Private mBookings As Long

Private Sub Class_Initialize()
    Set mAccounts = New Collection
End Sub

Private Sub Class_Terminate()
    Debug.Print "journal closed"
End Sub

Public Sub OpenAccount(ByVal name As String, ByVal balance As Double)
    Dim one As New Account
    one.Name = name
    one.Add balance
    mAccounts.Add one, name
End Sub

Public Sub Transfer(ByVal from As String, ByVal target As String, ByVal amount As Double)
    Dim source As Account
    Dim goal As Account
    Set source = mAccounts(from)
    Set goal = mAccounts(target)
    source.Add -amount
    goal.Add amount
    mBookings = mBookings + 1
End Sub

Public Property Get Bookings() As Long
    Bookings = mBookings
End Property

Public Property Get Total() As Double
    Dim one As Account
    For Each one In mAccounts
        Total = Total + one.Balance
    Next one
End Property

Public Sub PrintAll()
    Dim i As Long
    For i = 1 To mAccounts.Count
        Debug.Print i & ". " & mAccounts(i).Name & " " & mAccounts(i).Balance
    Next i
End Sub
