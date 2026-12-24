Attribute VB_Name = "Case"
Option Explicit

Private Function Item(ByVal n As Long) As SequenceItem
    SequenceText = SequenceText & "object "
    Set Item = New SequenceItem
End Function

Private Function Late() As Object
    Set Late = Item(1)
End Function

Private Function Value(ByVal n As Long) As Long
    SequenceText = SequenceText & CStr(n) & " "
    Value = n
End Function

Public Function Probe() As String
    Dim n As Long
    Dim s As String
    SequenceText = ""
    Item(1).At(Value(1)) = Value(2)
    SequenceText = SequenceText & "| "
    Late().At(Value(1)) = Value(2)
    SequenceText = SequenceText & "| "
    n = Item(1).Add(Value(1), Value(2))
    SequenceText = SequenceText & "| "
    n = Late().Add(Value(1), Value(2))
    s = SequenceText
    Probe = CStr(VarType(s)) & "|" & s
End Function
