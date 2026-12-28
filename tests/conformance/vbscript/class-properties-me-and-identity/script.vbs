Option Explicit
Class Holder
    Private mVal
    Private mPeer
    Private Sub Class_Initialize()
        Set mPeer = Nothing
    End Sub
    Public Property Get Value()
        Value = mVal
    End Property
    Public Property Let Value(ByVal v)
        mVal = v * 2
    End Property
    Public Property Get Peer()
        Set Peer = mPeer
    End Property
    Public Property Set Peer(ByVal o)
        Set mPeer = o
    End Property
    Public Function Self()
        Set Self = Me
    End Function
End Class
Dim a, b
Set a = New Holder
Set b = New Holder
a.Value = 7
Set a.Peer = b
WScript.Echo a.Value & "|" & (a.Self Is a) & "|" & (a.Peer Is b) & "|" & (b.Peer Is Nothing)
