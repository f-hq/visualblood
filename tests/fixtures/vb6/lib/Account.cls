VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Account"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Owner As String
Private mEntries As New Collection

Public Sub Add(ByVal cents As Long)
    mEntries.Add cents
End Sub

Public Property Get Count() As Long
    Count = mEntries.Count
End Property

Public Property Get Cents() As Long
    Dim entry As Variant
    For Each entry In mEntries
        Cents = Cents + entry
    Next entry
End Property
