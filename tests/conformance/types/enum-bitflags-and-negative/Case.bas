Attribute VB_Name = "Case"
Option Explicit
Private Enum MyFlags
    NegBase = -5
    NegNext
    ZeroVal = 0
    ReadBit = &H1
    WriteBit = &H2
    ExecBit = &H4
    AllBits = ReadBit Or WriteBit Or ExecBit
End Enum

Public Function Probe() As String
    Dim f As MyFlags
    f = MyFlags.AllBits
    Probe = "8|" & CStr(NegBase) & "," & CStr(NegNext) & "," & CStr(ZeroVal) & "|" & _
            CStr(f) & "|" & CStr(VarType(f)) & "|" & CStr((f And WriteBit) <> 0)
End Function
