Sub Main()
    Dim i As Long, total As Long
    For i = 1 To 5
        Cells(i, 1).Value = i * 10
        total = total + Cells(i, 1).Value
    Next i
    Range("B1").Value = "合計"
    Range("C1").Formula = "=SUM(A1:A5)"
    Debug.Print "合計 = " & total & " / 式 = " & Range("C1").Value
    MsgBox "完了しました", vbOKOnly
End Sub
