Attribute VB_Name = "Invoice"
Option Explicit

' Prints an invoice with a discount for each line and rounds as a bank does.
Public Sub Main()
    Dim goods(1 To 3) As Item
    Dim i As Integer
    Dim net As Double
    For i = LBound(goods) To UBound(goods)
        Set goods(i) = New Item
    Next i
    goods(1).Fill "Fangs, polished", 4, 12.5
    goods(2).Fill "Cape, black", 1, 89.99
    goods(3).Fill "Garlic remover", 12, 3.05
    For i = LBound(goods) To UBound(goods)
        Debug.Print PadRight(goods(i).Title, 18) & PadLeft(CStr(goods(i).Price), 8)
        net = net + goods(i).Price
    Next i
    Debug.Print PadRight("Net", 18) & PadLeft(CStr(Cents(net)), 8)
    Debug.Print PadRight("Tax", 18) & PadLeft(CStr(Cents(net * 0.09)), 8)
    Debug.Print PadRight("Coins", 18) & PadLeft(CStr(CLng(net * 1.09 / 0.05)), 8)
End Sub

' Two decimals. CLng sends a half to the even neighbour.
Public Function Cents(ByVal amount As Double) As Double
    Cents = CLng(amount * 100) / 100
End Function

Private Function PadRight(ByVal text As String, ByVal width As Long) As String
    PadRight = Left$(text & Space$(width), width)
End Function

Private Function PadLeft(ByVal text As String, ByVal width As Long) As String
    PadLeft = Right$(Space$(width) & text, width)
End Function
