VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Teller"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function D(ByVal v As Long) As Double
    callOrder = callOrder & v
    D = v
End Function

Public Function L(ByVal v As Long) As Long
    callOrder = callOrder & v
    L = v
End Function
