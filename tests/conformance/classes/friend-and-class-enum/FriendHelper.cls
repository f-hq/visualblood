Attribute VB_Name = "FriendHelper"
Option Explicit

Private Enum CmpMode
    BinaryCompare = VBA.vbBinaryCompare
    TextCompare = VBA.vbTextCompare
End Enum

Friend Function Add(ByVal a As Long, Optional ByVal b As Long = 5) As Long
    Add = a + b
End Function

Friend Property Get BinVal() As Long
    BinVal = CmpMode.BinaryCompare + CmpMode.TextCompare
End Property
