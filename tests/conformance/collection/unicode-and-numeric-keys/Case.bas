Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim col As New Collection
    col.Add "val-cafe", "caf" & ChrW$(&HE9)
    col.Add "first", "2"
    col.Add "second", "1"
    col.Add "mid", Before:="1"
    col.Add "after2", After:="2"
    Dim u As String
    u = col("CAF" & ChrW$(&HC9))
    Probe = "8|" & u & "|" & col(1) & "|" & col("1") & "|" & col(2) & "|" & col("2") & "|" & col(3) & "|" & col(4) & "|" & col(5)
End Function
