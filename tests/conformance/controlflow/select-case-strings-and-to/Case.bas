Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Private Function Bucket(ByVal s As String) As String
    Select Case s
        Case "alpha", "BETA"
            Bucket = "special"
        Case "a" To "m"
            Bucket = "first"
        Case Is >= "n"
            Bucket = "second"
        Case Else
            Bucket = "other"
    End Select
End Function

Public Function Probe() As String
    Probe = "8|" & Bucket("beta") & "|" & Bucket("ALPHA") & "|" & _
            Bucket("Delta") & "|" & Bucket("Zebra") & "|" & Bucket("0")
End Function
