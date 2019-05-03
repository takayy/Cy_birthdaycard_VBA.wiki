Welcome to the Cy_birthdaycard_VBA wiki!


'sheets_1からSheets_2の最終行にデータ貼付


   Dim LastRow1 As Long
   Dim LastRow2 As Long

   LastRow1 = Worksheets("sheets_1").Cells(Rows.Count, 1).End(xlUp).Row
   LastRow2 = Worksheets("sheets_2").Cells(Rows.Count, 1).End(xlUp).Row
  
   Worksheets("sheets_1").Range("A2:D2" & LastRow1).copy
    

    Worksheets("sheets_2").Range("A" & LastRow2).Offset(1, 0).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
     :=False, Transpose:=False
