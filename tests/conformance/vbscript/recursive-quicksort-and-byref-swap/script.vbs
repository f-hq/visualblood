Option Explicit
Sub Swap(ByRef a, ByRef b)
    Dim t: t = a: a = b: b = t
End Sub
Sub QSort(arr, lo, hi)
    If lo >= hi Then Exit Sub
    Dim pivot, i, j
    pivot = arr((lo + hi) \ 2)
    i = lo: j = hi
    Do While i <= j
        Do While arr(i) < pivot: i = i + 1: Loop
        Do While arr(j) > pivot: j = j - 1: Loop
        If i <= j Then
            Swap arr(i), arr(j)
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QSort arr, lo, j
    If i < hi Then QSort arr, i, hi
End Sub
Dim a
a = Array(42, 7, 19, 3, 99, 15, 7, 0, -4, 28)
QSort a, LBound(a), UBound(a)
Dim out, k
out = ""
For k = LBound(a) To UBound(a)
    If k > LBound(a) Then out = out & ","
    out = out & a(k)
Next
WScript.Echo out
