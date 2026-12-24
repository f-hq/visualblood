VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Service"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public Hits As Long
Public Failures As Long
Public Slow As Long
Public Worst As Long
Private mTotal As Long

Public Sub Count(ByVal status As Long, ByVal ms As Long, ByVal slowFrom As Long)
    Hits = Hits + 1
    If status >= 500 Then Failures = Failures + 1
    If ms >= slowFrom Then Slow = Slow + 1
    If ms > Worst Then Worst = ms
    mTotal = mTotal + ms
End Sub

Public Property Get MeanTime() As Long
    MeanTime = mTotal \ Hits
End Property
