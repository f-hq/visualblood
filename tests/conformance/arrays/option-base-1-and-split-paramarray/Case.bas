Attribute VB_Name = "Case"
Option Explicit
Option Base 1

Private Function PaBounds(ParamArray items() As Variant) As String
    PaBounds = CStr(LBound(items)) & ":" & CStr(UBound(items)) & ":" & CStr(items(0))
End Function

Public Function Probe() As String
    Dim fixedArr(3) As Long
    Dim bareArr As Variant: bareArr = Array(10, 20)
    Dim vbaArr As Variant: vbaArr = VBA.Array(10, 20)
    Dim sp As Variant: sp = Split("a,b", ",")
    Probe = "8|f=" & CStr(LBound(fixedArr)) & ":" & CStr(UBound(fixedArr)) & _
        "|a=" & CStr(LBound(bareArr)) & ":" & CStr(UBound(bareArr)) & ":" & CStr(bareArr(1)) & _
        "|va=" & CStr(LBound(vbaArr)) & ":" & CStr(UBound(vbaArr)) & ":" & CStr(vbaArr(0)) & _
        "|sp=" & CStr(LBound(sp)) & ":" & CStr(UBound(sp)) & ":" & CStr(sp(0)) & _
        "|pa=" & PaBounds(7, 8)
End Function
