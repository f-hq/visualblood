Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim e As New CMultiEmit
    Dim l1 As New CMultiSub
    Dim l2 As New CMultiSub
    l1.Name = "L1": l1.Delta = 10: l1.SetCancel = True
    l2.Name = "L2": l2.Delta = 5: l2.SetCancel = False
    l1.Attach e
    l2.Attach e
    Dim r1 As String
    r1 = e.Fire("first", 100)
    l1.Detach
    Dim r2 As String
    r2 = e.Fire("second", 200)
    Probe = r1 & "|" & r2 & "|" & l1.Seen & "|" & l2.Seen
End Function
