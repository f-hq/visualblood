Attribute VB_Name = "Case"
Option Explicit

#Const CA = True
#Const CB = True
#Const CC = True
#Const CN = 1 + 2 + 3

Public Function Probe() As String
    Dim condHit As String
#If CA And CB And CC And CN = 6 Then
    condHit = "ok6"
#Else
    condHit = "no"
#End If
    Dim r1 As Boolean, r2 As Boolean, r3 As Boolean, r4 As Boolean, r5 As Boolean
    r1 = (3 =< 3)
    r2 = (2 =< 3)
    r3 = (4 =< 3)
    r4 = (4 => 3)
    r5 = (2 => 3)
    Probe = "8|" & condHit & "|" & r1 & "," & r2 & "," & r3 & "," & r4 & "," & r5
End Function
