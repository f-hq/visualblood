Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim impl As New ImplProbe333
    Dim iface As IfaceProbe333
    Set iface = impl
    Dim emptyIface As IfaceProbe333
    Dim t1 As Boolean, t2 As Boolean, t3 As Boolean, t4 As Boolean
    Dim e3 As Long
    If TypeOf impl Is IfaceProbe333 Then t1 = True
    If TypeOf iface Is ImplProbe333 Then t2 = True
    On Error Resume Next
    Err.Clear
    If TypeOf emptyIface Is IfaceProbe333 Then t3 = True
    e3 = Err.Number
    Err.Clear
    On Error GoTo 0
    If TypeOf impl Is Object Then t4 = True
    CallByName impl, "Label", VbLet, "hello"
    Dim v1 As String: v1 = CallByName(impl, "Label", VbGet)
    Dim child As New ImplProbe333
    child.Label = "nested"
    CallByName impl, "Peer", VbSet, child
    Dim v2 As String: v2 = impl.Peer.Label
    Probe = "8|" & t1 & "," & t2 & "," & t3 & ",E" & CStr(e3) & "," & t4 & "|" & iface.Describe() & "|" & v1 & "|" & v2
End Function
