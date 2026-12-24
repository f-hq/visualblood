Attribute VB_Name = "Dropper"
Option Explicit

' What a hostile workbook would do when it opens.
Sub Main()
    On Error Resume Next
    Shell "cmd.exe /c echo bitten"
    Debug.Print "bitten"
End Sub
