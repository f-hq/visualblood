Attribute VB_Name = "Case"
Option Explicit

Private Function T(ByVal v As Variant) As String
    T = CStr(VarType(v)) & ":" & CStr(v) & " "
End Function

Private Function Keys1() As String
    Dim s As String
    s = s & T(vbKeyLButton) & T(vbKeyRButton) & T(vbKeyCancel) & T(vbKeyMButton) & T(vbKeyBack) & T(vbKeyTab)
    s = s & T(vbKeyClear) & T(vbKeyReturn) & T(vbKeyShift) & T(vbKeyControl) & T(vbKeyMenu) & T(vbKeyPause)
    s = s & T(vbKeyCapital) & T(vbKeyEscape) & T(vbKeySpace) & T(vbKeyPageUp) & T(vbKeyPageDown) & T(vbKeyEnd)
    s = s & T(vbKeyHome) & T(vbKeyLeft) & T(vbKeyUp) & T(vbKeyRight) & T(vbKeyDown) & T(vbKeySelect)
    s = s & T(vbKeyPrint) & T(vbKeyExecute) & T(vbKeySnapshot) & T(vbKeyInsert) & T(vbKeyDelete) & T(vbKeyHelp)
    s = s & T(vbKeyNumlock) & T(vbKeyA) & T(vbKeyB) & T(vbKeyC) & T(vbKeyD) & T(vbKeyE)
    s = s & T(vbKeyF) & T(vbKeyG) & T(vbKeyH) & T(vbKeyI) & T(vbKeyJ) & T(vbKeyK)
    s = s & T(vbKeyL) & T(vbKeyM) & T(vbKeyN) & T(vbKeyO) & T(vbKeyP) & T(vbKeyQ)
    s = s & T(vbKeyR) & T(vbKeyS)
    Keys1 = s
End Function

Private Function Keys2() As String
    Dim s As String
    s = s & T(vbKeyT) & T(vbKeyU) & T(vbKeyV) & T(vbKeyW) & T(vbKeyX) & T(vbKeyY)
    s = s & T(vbKeyZ) & T(vbKey0) & T(vbKey1) & T(vbKey2) & T(vbKey3) & T(vbKey4)
    s = s & T(vbKey5) & T(vbKey6) & T(vbKey7) & T(vbKey8) & T(vbKey9) & T(vbKeyNumpad0)
    s = s & T(vbKeyNumpad1) & T(vbKeyNumpad2) & T(vbKeyNumpad3) & T(vbKeyNumpad4) & T(vbKeyNumpad5) & T(vbKeyNumpad6)
    s = s & T(vbKeyNumpad7) & T(vbKeyNumpad8) & T(vbKeyNumpad9) & T(vbKeyMultiply) & T(vbKeyAdd) & T(vbKeySeparator)
    s = s & T(vbKeySubtract) & T(vbKeyDecimal) & T(vbKeyDivide) & T(vbKeyF1) & T(vbKeyF2) & T(vbKeyF3)
    s = s & T(vbKeyF4) & T(vbKeyF5) & T(vbKeyF6) & T(vbKeyF7) & T(vbKeyF8) & T(vbKeyF9)
    s = s & T(vbKeyF10) & T(vbKeyF11) & T(vbKeyF12) & T(vbKeyF13) & T(vbKeyF14) & T(vbKeyF15)
    s = s & T(vbKeyF16)
    Keys2 = s
End Function

Private Function Texts() As String
    Dim s As String
    Dim all As String
    all = vbNullChar & vbBack & vbTab & vbLf & vbVerticalTab & vbFormFeed & vbCr & vbCrLf & vbNewLine
    s = CStr(Len(all)) & CStr(VarType(vbNullChar)) & CStr(VarType(vbBack)) & " "
    s = s & CStr(vbNullChar < vbBack And vbBack < vbTab And vbTab < vbLf)
    s = s & CStr(vbLf < vbVerticalTab And vbVerticalTab < vbFormFeed And vbFormFeed < vbCr)
    Texts = s & " " & CStr(Len("a" & vbNullChar & "b")) & CStr(vbNullChar = "")
End Function

Public Function Probe() As String
    Dim s As String
    s = Keys1() & Keys2() & Texts()
    Probe = CStr(VarType(s)) & "|" & s
End Function
