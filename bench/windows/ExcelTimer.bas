Attribute VB_Name = "ExcelTimer"
Option Explicit

' Runs in Excel only. It times one batch with the Windows performance counter.
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef ticks As LongLong) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As LongLong) As Long

Private logText As String
Private sourceText As String

Public Function Frequency() As String
    Dim ticks As LongLong
    QueryPerformanceFrequency ticks
    Frequency = CStr(ticks)
End Function

' Reads the texts before anything is timed. Returns their length together.
Public Function LoadTexts(ByVal logPath As String, ByVal sourcePath As String) As Long
    logText = ReadAscii(logPath)
    sourceText = ReadAscii(sourcePath)
    LoadTexts = Len(logText) + Len(sourceText)
End Function

Private Function ReadAscii(ByVal path As String) As String
    Dim bytes() As Byte
    Dim file As Integer
    file = FreeFile
    Open path For Binary Access Read As #file
    ReDim bytes(0 To LOF(file) - 1)
    Get #file, , bytes
    Close #file
    ReadAscii = StrConv(bytes, vbUnicode)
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
        Case "source_search"
            QueryPerformanceCounter t0
            value = SourceBatch(sourceText, "pub fn")
            QueryPerformanceCounter t1
        Case "text_transforms"
            QueryPerformanceCounter t0
            value = TextBatch()
            QueryPerformanceCounter t1
        Case "array_byref"
            QueryPerformanceCounter t0
            value = ArrayBatch()
            QueryPerformanceCounter t1
        Case "class_collection"
            QueryPerformanceCounter t0
            value = ClassBatch()
            QueryPerformanceCounter t1
    End Select
    TimeBatch = CStr(t0) & "|" & CStr(t1) & "|" & TypeName(value) & "|" & CStr(value)
End Function
