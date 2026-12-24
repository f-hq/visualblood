VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TeamList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mNames As New Collection
Public Asked As Long

Public Sub Add(ByVal n As String)
    mNames.Add n
End Sub

Public Property Get Count() As Long
    Count = mNames.Count
End Property

Public Property Get Item(ByVal i As Long) As String
Attribute Item.VB_UserMemId = 0
    Item = mNames(i)
End Property

Public Property Get NewEnum() As Variant
Attribute NewEnum.VB_UserMemId = -4
    Asked = Asked + 1
    Set NewEnum = mNames.[_NewEnum]
End Property
