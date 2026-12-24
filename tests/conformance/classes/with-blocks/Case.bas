Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As WithItem
    Dim b As WithItem
    Dim s As String
    Set a = New WithItem
    Set b = New WithItem
    With a
        .Num = 1
        .Name = "a"
        With b
            .Num = 2
            .Name = "b"
            .Add .Num
            s = s & CStr(.Num) & .Name & " "
        End With
        Set .Child = b
        .Child.Num = .Child.Num + .Num
        s = s & CStr(.Num) & .Name & CStr(.Child.Num) & " "
        With .Child
            s = s & .Name & " "
        End With
        Set a = Nothing
        s = s & .Name & CStr(a Is Nothing)
    End With
    Probe = CStr(VarType(s)) & "|" & s
End Function
