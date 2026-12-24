Attribute VB_Name = "LedgerMain"
Option Explicit

Public Sub Main()
    Dim a As New Account
    a.Owner = "Ann"
    a.Add 1250
    a.Add -200
    #If TRACE Then
        Debug.Print "trace: " & a.Owner & " has " & CStr(a.Count) & " entries"
    #End If
    Debug.Print Shown(a.Cents)
End Sub
