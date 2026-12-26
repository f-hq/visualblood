Attribute VB_Name = "Case"
Option Explicit

Private Const C1 As Long = VBA.vbBinaryCompare

Private Enum MyCmp
    cmpBin = VBA.vbBinaryCompare
    cmpTxt = VBA.vbTextCompare
End Enum

Private Function OptObjIsNothing(Optional ByVal o As Object = Nothing) As Boolean
    OptObjIsNothing = (o Is Nothing)
End Function

Private Function OptEnumDefault(Optional ByVal c As MyCmp = cmpTxt) As Long
    OptEnumDefault = c
End Function

Public Function Probe() As String
    Probe = "8|" & C1 & "," & cmpBin & "," & cmpTxt & "," & OptObjIsNothing() & "," & OptEnumDefault() & "," & OptEnumDefault(cmpBin)
End Function
