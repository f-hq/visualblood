Option Explicit

Private Const A = 8
Public Const B = 9

Class Device
  Public Sub Open(x)
    WScript.Echo "OPEN:" & x
  End Sub
  Public Sub Print(x)
    WScript.Echo "PRINT:" & x
  End Sub
End Class

Dim o, arr, s, label
Set o = New Device
o.Open A
o.Print B

arr = Array(_
  10,_
  20)
s = "hi" &_
  "!"

Select Case 1
  Case 0 label = "zero"
  Case 1 label = "one"
  Case Else label = "other"
End Select

WScript.Echo arr(0) & "," & arr(1) & "," & s & "," & label & "," & LenB("abc") & "," & LenB(123) & "," & LenB(True) & "," & IsNull(LenB(Null))
