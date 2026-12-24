Attribute VB_Name = "Case"
Option Explicit

#Const LEVEL = 3
#Const WIDE = LEVEL * 2 + 1
#Const LABEL = "x"
#If VBA7 Then
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Private mHandle As LongPtr
#Else
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private mHandle As Long
#End If

Public Function Probe() As String
    Dim s As String
    #If VBA7 And VBA6 Then
        s = s & "both "
    #End If
    #If Win64 Then
        s = s & "64 "
    #ElseIf Win32 Then
        s = s & "32 "
    #End If
    #If Win32 Then
        s = s & "win "
    #End If
    #If Mac Or Win16 Then
        s = s & "old "
    #Else
        s = s & "new "
    #End If
    #If Win64 = 1 Then
        s = s & "one "
    #End If
    #If WIDE = 7 And Not (LEVEL > 5) Then
        #If LABEL = "x" Then
            s = s & "nested "
        #Else
            this is no code at all ? !
        #End If
    #ElseIf LEVEL = 3 Then
        s = s & "never "
    #End If
    #If UNKNOWN = 0 Then
        s = s & "zero "
    #End If
    #If UNKNOWN = "" Then
        s = s & "empty "
    #End If
    #If LEVEL Mod 2 = 1 Or UNKNOWN Then
        s = s & "odd "
    #End If
    s = s & TypeName(mHandle)
    Probe = CStr(VarType(s)) & "|" & s
End Function
