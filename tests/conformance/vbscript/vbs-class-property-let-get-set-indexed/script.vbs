Option Explicit
Class Grid
    Private mVals(2)
    Private mPeer
    Public Property Let Cell(i, v)
        mVals(i) = v
    End Property
    Public Property Get Cell(i)
        Cell = mVals(i)
    End Property
    Public Property Set Peer(o)
        Set mPeer = o
    End Property
    Public Property Get Peer()
        Set Peer = mPeer
    End Property
    Public Function Summary()
        Summary = Me.Cell(0) & "-" & Me.Cell(1) & "/" & mPeer.Cell(0)
    End Function
End Class

Dim g1, g2
Set g1 = New Grid
Set g2 = New Grid
g1.Cell(0) = "hi": g1.Cell(1) = 42
g2.Cell(0) = "peer"
Set g1.Peer = g2
WScript.Echo g1.Summary() & "|" & g1.Peer.Cell(0)
