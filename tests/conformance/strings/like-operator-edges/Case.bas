Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b1 As Boolean: b1 = ("5" Like "[!a-z]")
    Dim b2 As Boolean: b2 = ("k" Like "[!a-z]")
    Dim b3 As Boolean: b3 = ("#" Like "[#]")
    Dim b4 As Boolean: b4 = ("7" Like "[#]")
    Dim b5 As Boolean: b5 = ("?" Like "[?]")
    Dim b6 As Boolean: b6 = ("*" Like "[*]")
    Dim b7 As Boolean: b7 = ("-" Like "[-a]")
    Dim b8 As Boolean: b8 = ("-" Like "[a-]")
    Dim b9 As Boolean: b9 = ("" Like "*")
    Dim b10 As Boolean: b10 = ("" Like "?")
    Dim n1 As Variant: n1 = (Null Like "*")
    Probe = "8|" & b1 & "," & b2 & "," & b3 & "," & b4 & "," & b5 & "," & b6 & "," & _
        b7 & "," & b8 & "," & b9 & "," & b10 & "," & CStr(IsNull(n1))
End Function
