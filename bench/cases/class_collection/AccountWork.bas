Attribute VB_Name = "AccountWork"
Option Explicit

' Objects of a class in a Collection: New, Property Let and Get, methods, Add with a key, Item by key,
' Item by number and For Each. Class_Terminate counts the objects that are gone.
Public ClosedAccounts As Long

Private Function RunBank(ByVal round As Long) As Long
    Dim bank As Collection
    Dim one As Account
    Dim i As Long
    Set bank = New Collection
    For i = 1 To 100
        Set one = New Account
        one.Name = "A" & CStr(i)
        one.Balance = i * round
        bank.Add one, one.Name
    Next i
    For i = 1 To 100
        bank.Item("A" & CStr(i)).Deposit i
        RunBank = RunBank + bank.Item(i).Balance
    Next i
    For Each one In bank
        one.Balance = one.Balance * 2
        RunBank = (RunBank + one.Balance + Len(one.Name)) Mod 1000003
    Next one
End Function

Public Function AccountRounds(ByVal rounds As Long) As Long
    Dim r As Long
    ClosedAccounts = 0
    For r = 1 To rounds
        AccountRounds = (AccountRounds * 3 + RunBank(r)) Mod 1000003
    Next r
    AccountRounds = AccountRounds + ClosedAccounts
End Function
