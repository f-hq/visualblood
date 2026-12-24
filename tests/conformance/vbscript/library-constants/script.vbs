Option Explicit
Function Kinds(list)
    Kinds = TypeName(list)
End Function
WScript.Echo vbEmpty, vbNull, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDate
WScript.Echo vbString, vbObject, vbError, vbBoolean, vbVariant, vbDataObject, vbDecimal, vbByte
WScript.Echo vbArray, vbOKOnly, vbOKCancel, vbAbortRetryIgnore, vbYesNoCancel, vbYesNo, vbRetryCancel, vbCritical
WScript.Echo vbQuestion, vbExclamation, vbInformation, vbDefaultButton1, vbDefaultButton2, vbDefaultButton3, vbDefaultButton4, vbApplicationModal
WScript.Echo vbSystemModal, vbOK, vbCancel, vbAbort, vbRetry, vbIgnore, vbYes, vbNo
WScript.Echo vbUseSystemDayOfWeek, vbSunday, vbMonday, vbTuesday, vbWednesday, vbThursday, vbFriday, vbSaturday
WScript.Echo vbUseSystem, vbFirstJan1, vbFirstFourDays, vbFirstFullWeek, vbBinaryCompare, vbTextCompare, vbDatabaseCompare, vbGeneralDate
WScript.Echo vbLongDate, vbShortDate, vbLongTime, vbShortTime, vbUseDefault, vbTrue, vbFalse
WScript.Echo vbMsgBoxHelpButton, vbMsgBoxRight, vbMsgBoxRtlReading, vbMsgBoxSetForeground, vbObjectError, vbBlack, vbRed, vbGreen
WScript.Echo vbYellow, vbBlue, vbMagenta, vbCyan, vbWhite
WScript.Echo Kinds(vbYes), Kinds(vbArray), Kinds(vbTrue), Kinds(vbRed), Kinds(vbMsgBoxRight), Kinds(vbObjectError)
WScript.Echo TypeName(vbYes + vbNo), TypeName(vbArray + 32767), TypeName(vbNullChar)
WScript.Echo Len(vbNullChar & vbTab & vbLf & vbVerticalTab & vbFormFeed & vbCr & vbNewLine), Len(vbNullString)
WScript.Echo vbLf < vbVerticalTab, vbVerticalTab < vbFormFeed, vbFormFeed < vbCr
On Error Resume Next
WScript.Echo vbKeyA
WScript.Echo Err.Number, Err.Description
