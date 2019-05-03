’変数Maxを使った場合

 For i = 2 To Max
Dim i As Integer, Max As Double
Max = Worksheets("2_準備シート").Range("D37").Value
Worksheets(“2_準備シート”).Range(“A35:C35”).Value = Worksheets(“2_準備シート”).Range(Cells(i, 1), Cells(i, 3)).Value

 For i = 2 To Max
 
  Next i

