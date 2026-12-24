Attribute VB_Name = "Portable"
Option Explicit

' Written the way that code for Office 2000 to today is written. It reports the profile.
#If VBA7 Then
Private Declare PtrSafe Function OpenThing Lib "example" Alias "OpenThingA" (ByVal name As String, data As Any) As LongPtr
Private mHandle As LongPtr
#Else
Private Declare Function OpenThing Lib "example" Alias "OpenThingA" (ByVal name As String, data As Any) As Long
Private mHandle As Long
#End If

#If Win64 Then
Private Const POINTER_BYTES As Long = 8
#Else
Private Const POINTER_BYTES As Long = 4
#End If

Private Function Largest() As String
    #If Win64 Then
        Dim n As LongLong
        n = 2147483647
        n = n + 1
        Largest = CStr(n)
    #Else
        Dim n As Long
        n = 2147483647
        On Error Resume Next
        n = n + 1
        Largest = "Error " & CStr(Err.Number)
    #End If
End Function

Public Sub Main()
    #If VBA7 Then
        Debug.Print "VBA7 yes"
    #Else
        Debug.Print "VBA7 no"
    #End If
    #If VBA6 And Win32 Then
        Debug.Print "VBA6 and Win32 yes"
    #End If
    mHandle = 5
    Debug.Print "pointer " & CStr(VarType(mHandle)) & " " & TypeName(mHandle) & " " & CStr(POINTER_BYTES)
    Debug.Print "largest + 1: " & Largest()
End Sub
