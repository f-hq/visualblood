Attribute VB_Name = "LedgerMain"
Option Explicit

' Books a few payments between accounts. One of them would overdraw an account and is refused.
Sub Main()
    Dim book As New Journal
    book.OpenAccount "cash", 1000
    book.OpenAccount "rent", 0
    book.OpenAccount "savings", 250

    Pay book, "cash", "rent", 650
    Pay book, "cash", "savings", 125.5
    Pay book, "cash", "rent", 650
    Pay book, "cash", "nobody", 1

    book.PrintAll
    #If AUDIT Then
        Debug.Print "audit: " & book.Total & " in " & book.Bookings & " bookings"
    #End If
End Sub

Private Sub Pay(ByVal book As Journal, ByVal from As String, ByVal target As String, ByVal amount As Double)
    On Error GoTo Refused
    book.Transfer from, target, amount
    Debug.Print "paid " & amount & " from " & from & " to " & target
    Exit Sub
Refused:
    Debug.Print "refused " & amount & " to " & target & ": " & Err.Description
End Sub
