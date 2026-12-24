Attribute VB_Name = "ExcelTimer"
Option Explicit

' Runs in Excel only. It times one batch with the Windows performance counter.
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef ticks As LongLong) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As LongLong) As Long

Private logText As String

Public Function Frequency() As String
    Dim ticks As LongLong
    QueryPerformanceFrequency ticks
    Frequency = CStr(ticks)
End Function

' Reads the log before anything is timed. The file is ASCII. Returns its length.
Public Function LoadLog(ByVal path As String) As Long
    Dim bytes() As Byte
    Dim file As Integer
    file = FreeFile
    Open path For Binary Access Read As #file
    ReDim bytes(0 To LOF(file) - 1)
    Get #file, , bytes
    Close #file
    logText = StrConv(bytes, vbUnicode)
    LoadLog = Len(logText)
End Function

' start|stop|type|value
Public Function TimeBatch(ByVal workload As String) As String
    Dim t0 As LongLong
    Dim t1 As LongLong
    Dim value As Variant
    Select Case workload
        Case "fib_recursive"
            QueryPerformanceCounter t0
            value = FibBatch()
            QueryPerformanceCounter t1
        Case "long_loop_sum"
            QueryPerformanceCounter t0
            value = LoopBatch()
            QueryPerformanceCounter t1
        Case "vbgrep"
            QueryPerformanceCounter t0
            value = GrepBatch(logText, "NEEDLE_A")
            QueryPerformanceCounter t1
    End Select
    TimeBatch = CStr(t0) & "|" & CStr(t1) & "|" & TypeName(value) & "|" & CStr(value)
End Function
