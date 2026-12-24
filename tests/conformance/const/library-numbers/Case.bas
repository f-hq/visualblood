Attribute VB_Name = "Case"
Option Explicit

Private Function T(ByVal v As Variant) As String
    T = CStr(VarType(v)) & ":" & CStr(v) & " "
End Function

Private Function Shared1() As String
    Dim s As String
    s = s & T(vbEmpty) & T(vbNull) & T(vbInteger) & T(vbLong) & T(vbSingle) & T(vbDouble)
    s = s & T(vbCurrency) & T(vbDate) & T(vbString) & T(vbObject) & T(vbError) & T(vbBoolean)
    s = s & T(vbVariant) & T(vbDataObject) & T(vbDecimal) & T(vbByte) & T(vbArray) & T(vbOKOnly)
    s = s & T(vbOKCancel) & T(vbAbortRetryIgnore) & T(vbYesNoCancel) & T(vbYesNo) & T(vbRetryCancel) & T(vbCritical)
    s = s & T(vbQuestion) & T(vbExclamation) & T(vbInformation) & T(vbDefaultButton1) & T(vbDefaultButton2) & T(vbDefaultButton3)
    s = s & T(vbDefaultButton4) & T(vbApplicationModal) & T(vbSystemModal) & T(vbOK) & T(vbCancel) & T(vbAbort)
    Shared1 = s
End Function

Private Function Shared2() As String
    Dim s As String
    s = s & T(vbRetry) & T(vbIgnore) & T(vbYes) & T(vbNo) & T(vbUseSystemDayOfWeek) & T(vbSunday)
    s = s & T(vbMonday) & T(vbTuesday) & T(vbWednesday) & T(vbThursday) & T(vbFriday) & T(vbSaturday)
    s = s & T(vbUseSystem) & T(vbFirstJan1) & T(vbFirstFourDays) & T(vbFirstFullWeek) & T(vbBinaryCompare) & T(vbTextCompare)
    s = s & T(vbDatabaseCompare) & T(vbGeneralDate) & T(vbLongDate) & T(vbShortDate) & T(vbLongTime) & T(vbShortTime)
    s = s & T(vbUseDefault) & T(vbTrue) & T(vbFalse)
    Shared2 = s
End Function

Private Function Wide() As String
    Dim s As String
    s = s & T(vbMsgBoxHelpButton) & T(vbMsgBoxRight) & T(vbMsgBoxRtlReading) & T(vbMsgBoxSetForeground) & T(vbObjectError) & T(vbBlack)
    s = s & T(vbRed) & T(vbGreen) & T(vbYellow) & T(vbBlue) & T(vbMagenta) & T(vbCyan)
    s = s & T(vbWhite)
    Wide = s
End Function

Private Function VbaOnly1() As String
    Dim s As String
    s = s & T(vbLongLong) & T(vbUserDefinedType) & T(vbNormal) & T(vbReadOnly) & T(vbHidden) & T(vbSystem)
    s = s & T(vbVolume) & T(vbDirectory) & T(vbArchive) & T(vbAlias) & T(vbUpperCase) & T(vbLowerCase)
    s = s & T(vbProperCase) & T(vbWide) & T(vbNarrow) & T(vbKatakana) & T(vbHiragana) & T(vbUnicode)
    s = s & T(vbFromUnicode) & T(vbIMENoOp) & T(vbIMEModeNoControl) & T(vbIMEOn) & T(vbIMEModeOn) & T(vbIMEOff)
    s = s & T(vbIMEModeOff) & T(vbIMEDisable) & T(vbIMEModeDisable) & T(vbIMEHiragana) & T(vbIMEModeHiragana) & T(vbIMEKatakanaDbl)
    s = s & T(vbIMEModeKatakana) & T(vbIMEKatakanaSng) & T(vbIMEModeKatakanaHalf) & T(vbIMEAlphaDbl) & T(vbIMEModeAlphaFull) & T(vbIMEAlphaSng)
    s = s & T(vbIMEModeAlpha) & T(vbIMEModeHangulFull) & T(vbIMEModeHangul) & T(vbHide) & T(vbNormalFocus) & T(vbMinimizedFocus)
    s = s & T(vbMaximizedFocus) & T(vbNormalNoFocus)
    VbaOnly1 = s
End Function

Private Function VbaOnly2() As String
    Dim s As String
    s = s & T(vbMinimizedNoFocus) & T(vbCalGreg) & T(vbCalHijri) & T(VbMethod) & T(VbGet) & T(VbLet)
    s = s & T(VbSet) & T(vbAppWindows) & T(vbFormMDIForm) & T(vbFormCode) & T(vbFormControlMenu) & T(vbAppTaskManager)
    s = s & T(vbScrollBars) & T(vbDesktop) & T(vbActiveTitleBar) & T(vbInactiveTitleBar) & T(vbMenuBar) & T(vbWindowBackground)
    s = s & T(vbWindowFrame) & T(vbMenuText) & T(vbWindowText) & T(vbTitleBarText) & T(vbActiveBorder) & T(vbInactiveBorder)
    s = s & T(vbApplicationWorkspace) & T(vbHighlight) & T(vbHighlightText) & T(vbButtonFace) & T(vbButtonShadow) & T(vbGrayText)
    s = s & T(vbButtonText) & T(vbInactiveCaptionText) & T(vb3DHighlight) & T(vb3DFace) & T(vbMsgBox) & T(vbMsgBoxText)
    s = s & T(vb3DShadow) & T(vb3DDKShadow) & T(vb3DLight) & T(vbInfoText) & T(vbInfoBackground) & T(vbModeless)
    s = s & T(vbModal)
    VbaOnly2 = s
End Function

Public Function Probe() As String
    Dim s As String
    s = Shared1() & Shared2() & Wide() & VbaOnly1() & VbaOnly2()
    Probe = CStr(VarType(s)) & "|" & s
End Function
