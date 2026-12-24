Attribute VB_Name = "ExcelHello"
Option Explicit

' Debug.Print cannot be read from outside of Excel, so this tells that Main returned.
Public Function RunHello() As String
    Main
    RunHello = "main-returned"
End Function
