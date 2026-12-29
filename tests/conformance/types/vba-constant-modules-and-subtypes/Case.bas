Attribute VB_Name = "Case"
Option Explicit

Const K_RED = ColorConstants.vbRed
Const K_RET = KeyCodeConstants.vbKeyReturn
Const K_NL = Constants.vbCrLf
Const K_MOD = VBA.FormShowConstants.vbModal

Public Function Probe() As String
    Dim a As String, b As String
    a = K_RED & ":" & VarType(ColorConstants.vbWhite) & ":" & VBA.ColorConstants.vbCyan & "|" & K_RET & ":" & VarType(KeyCodeConstants.vbKeyA) & ":" & VBA.KeyCodeConstants.vbKeyEscape
    b = Len(K_NL) & ":" & VarType(Constants.vbTab) & ":" & VarType(Constants.vbNullString) & ":" & VBA.Constants.vbObjectError & "|" & K_MOD & ":" & FormShowConstants.vbModeless & ":" & SystemColorConstants.vbWindowText
    Probe = "8|" & a & "||" & b
End Function
