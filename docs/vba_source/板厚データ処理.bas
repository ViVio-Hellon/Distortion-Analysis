Attribute VB_Name = "板厚データ処理"

Sub ITA()
Attribute ITA.VB_ProcData.VB_Invoke_Func = " \n14"

Application.ScreenUpdating = False '処理高速化のための画面更新停止

SheetsName = "ITAATSU"
Call シートの存在チェック

Sheets(SheetsName).Cells(7, 2) = Sheets("DATA").Cells(3, 7)
Sheets(SheetsName).Cells(8, 2) = Sheets("DATA").Cells(4, 7)
Sheets(SheetsName).Cells(9, 2) = Sheets("DATA").Cells(5, 7)
Sheets(SheetsName).Cells(6, 3) = Sheets("DATA").Cells(3, 6)
Sheets(SheetsName).Cells(6, 4) = Sheets("DATA").Cells(6, 6)
Sheets(SheetsName).Cells(6, 5) = Sheets("DATA").Cells(9, 6)

Sheets(SheetsName).Cells(7, 3) = Sheets("DATA").Cells(3, 8) / 1000
Sheets(SheetsName).Cells(8, 3) = Sheets("DATA").Cells(4, 8) / 1000
Sheets(SheetsName).Cells(9, 3) = Sheets("DATA").Cells(5, 8) / 1000
Sheets(SheetsName).Cells(7, 4) = Sheets("DATA").Cells(6, 8) / 1000
Sheets(SheetsName).Cells(8, 4) = Sheets("DATA").Cells(7, 8) / 1000
Sheets(SheetsName).Cells(9, 4) = Sheets("DATA").Cells(8, 8) / 1000
Sheets(SheetsName).Cells(7, 5) = Sheets("DATA").Cells(9, 8) / 1000
Sheets(SheetsName).Cells(8, 5) = Sheets("DATA").Cells(10, 8) / 1000
Sheets(SheetsName).Cells(9, 5) = Sheets("DATA").Cells(11, 8) / 1000


'初期値
Dim b As Double
b = 0
For a = 3 To 11 '平均値計算
b = b + Sheets("DATA").Cells(a, 8)
Next a

c = b / 9 '平均値
maxE = c
minE = c

For a = 3 To 11 'min,max計算
D(a) = Sheets("DATA").Cells(a, 8)
If D(a) > maxE Then
maxE = D(a)
ElseIf D(a) < minE Then
minE = D(a)
End If
Next a


Sheets("ITAATSU").Cells(2, 2) = "平均値"
Sheets("ITAATSU").Cells(2, 3) = Format$(c, 0#) / 1000

Sheets("ITAATSU").Cells(3, 2) = "最大値"
Sheets("ITAATSU").Cells(3, 3) = Format$(maxE, 0#) / 1000
Sheets("ITAATSU").Cells(3, 4) = Format$(maxE - c, 0#) / 1000

Sheets("ITAATSU").Cells(4, 2) = "最小値"
Sheets("ITAATSU").Cells(4, 3) = Format$(minE, 0#) / 1000
Sheets("ITAATSU").Cells(4, 4) = Format$(minE - c, 0#) / 1000


    Cells(7, 3).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.NumberFormatLocal = "0.000_ ;[赤]-0.000 "
    Selection.FormatConditions.AddColorScale ColorScaleType:=3
    Selection.FormatConditions(Selection.FormatConditions.count).SetFirstPriority
    Selection.FormatConditions(1).ColorScaleCriteria(1).Type = _
        xlConditionValueLowestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor
        .Color = 13011546
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(2).Type = _
        xlConditionValuePercentile
    Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 0.005
    With Selection.FormatConditions(1).ColorScaleCriteria(2).FormatColor
        .Color = 16776444
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(3).Type = _
        xlConditionValueHighestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(3).FormatColor
        .Color = 7039480
        .TintAndShade = 0
    End With

    Cells.Font.Size = 8
    Cells.EntireColumn.AutoFit

    Application.ScreenUpdating = True '画面更新再開

End Sub
Sub 板厚解析()

Application.ScreenUpdating = False '処理高速化のための画面更新停止

SheetsName = "ITAATSU"
Call シートの存在チェック

'座標データ転記
Sheets(SheetsName).Cells(7, 2) = ITAATSU(2, 3)
Sheets(SheetsName).Cells(8, 2) = ITAATSU(3, 3)
Sheets(SheetsName).Cells(9, 2) = ITAATSU(4, 3)
Sheets(SheetsName).Cells(6, 3) = ITAATSU(2, 2)
Sheets(SheetsName).Cells(6, 4) = ITAATSU(5, 2)
Sheets(SheetsName).Cells(6, 5) = ITAATSU(8, 2)

Sheets(SheetsName).Cells(7, 3) = ITAATSU(2, 4) / 1000
Sheets(SheetsName).Cells(8, 3) = ITAATSU(3, 4) / 1000
Sheets(SheetsName).Cells(9, 3) = ITAATSU(4, 4) / 1000
Sheets(SheetsName).Cells(7, 4) = ITAATSU(5, 4) / 1000
Sheets(SheetsName).Cells(8, 4) = ITAATSU(6, 4) / 1000
Sheets(SheetsName).Cells(9, 4) = ITAATSU(7, 4) / 1000
Sheets(SheetsName).Cells(7, 5) = ITAATSU(8, 4) / 1000
Sheets(SheetsName).Cells(8, 5) = ITAATSU(9, 4) / 1000
Sheets(SheetsName).Cells(9, 5) = ITAATSU(10, 4) / 1000


'初期値
Dim b As Double
b = 0
For a = 2 To 10 '平均値計算
b = b + ITAATSU(a, 4)
Next a

c = b / 9 '平均値
maxE = c
minE = c

For a = 2 To 10 'min,max計算
D(a) = ITAATSU(a, 4)
If D(a) > maxE Then
maxE = D(a)
ElseIf D(a) < minE Then
minE = D(a)
End If
Next a


Sheets("ITAATSU").Cells(2, 2) = "平均値"
Sheets("ITAATSU").Cells(2, 3) = Format$(c, 0#) / 1000

Sheets("ITAATSU").Cells(3, 2) = "最大値"
Sheets("ITAATSU").Cells(3, 3) = Format$(maxE, 0#) / 1000
Sheets("ITAATSU").Cells(3, 4) = Format$(maxE - c, 0#) / 1000

Sheets("ITAATSU").Cells(4, 2) = "最小値"
Sheets("ITAATSU").Cells(4, 3) = Format$(minE, 0#) / 1000
Sheets("ITAATSU").Cells(4, 4) = Format$(minE - c, 0#) / 1000


    Cells(7, 3).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.NumberFormatLocal = "0.000_ ;[赤]-0.000 "
    Selection.FormatConditions.AddColorScale ColorScaleType:=3
    Selection.FormatConditions(Selection.FormatConditions.count).SetFirstPriority
    Selection.FormatConditions(1).ColorScaleCriteria(1).Type = _
        xlConditionValueLowestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor
        .Color = 13011546
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(2).Type = _
        xlConditionValuePercentile
    Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 0.005
    With Selection.FormatConditions(1).ColorScaleCriteria(2).FormatColor
        .Color = 16776444
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(3).Type = _
        xlConditionValueHighestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(3).FormatColor
        .Color = 7039480
        .TintAndShade = 0
    End With

    Cells.Font.Size = 8
    Cells.EntireColumn.AutoFit

    Application.ScreenUpdating = True '画面更新再開

End Sub


Sub 各梱包に罫線()
Dim i, s, z, y, x, aaa, bbb, ccc, ddd, fff, ggg, hhh



aa = UserForm4.ComboBox1
bb = UserForm4.ComboBox2
cc = UserForm4.ComboBox3
dd = UserForm4.ComboBox4
ee = UserForm4.ComboBox5
ff = UserForm4.ComboBox6
gg = UserForm4.ComboBox7
hh = UserForm4.ComboBox8
jj = UserForm4.ComboBox9
kk = UserForm4.ComboBox10

 Application.ScreenUpdating = False

Sheets("帳票").Select
Cells.Font.Bold = False
Cells.Select
Selection.Borders.LineStyle = False
 y = 0
 
 If ee > 0 Then
 y = 4
 ElseIf dd > 0 Then
 y = 3
 ElseIf cc > 0 Then
 y = 2
 ElseIf bb > 0 Then
 y = 1
 ElseIf aa > 0 Then
 y = 0
 End If
 
 Range(Cells(1, 1), Cells(1, 28)).Select
 Selection.Borders.LineStyle = True
 Selection.BorderAround Weight:=xlThick
  Range(Cells(高精度 + 1, 1), Cells(2, 28)).Select
 Selection.Borders.LineStyle = True
  Selection.BorderAround Weight:=xlThick
 Range(Cells(高精度 + 中精度 + 1, 1), Cells(2, 28)).Select
 Selection.Borders.LineStyle = True
  Selection.BorderAround Weight:=xlThick
   
If aa > 0 Then
hhh = 0
ggg = 0
aaa = 0
bbb = 0

For z = 0 To 3
For i = 0 To y
If i = 0 Then
aaa = 高精度 - aa + 2
bbb = 高精度 + 1
hhh = 1
ElseIf i = 1 Then
aaa = aaa - bb
bbb = bbb - aa
hhh = 2
ElseIf i = 2 Then
aaa = aaa - cc
bbb = bbb - bb
hhh = 3
ElseIf i = 3 Then
aaa = aaa - dd
bbb = bbb - cc
hhh = 4
 ElseIf i = 4 Then
aaa = aaa - ee
bbb = bbb - dd
hhh = 5
End If
 
Range(Cells(aaa, 1), Cells(bbb, 28)).Select
Selection.Borders.LineStyle = True
Selection.BorderAround Weight:=xlThick
 If z <> 1 Then
Cells(hhh, 31 + ggg) = WorksheetFunction.Min(Range(Cells(aaa, 12 + ggg), Cells(bbb, 12 + ggg)))
Cells(hhh, 32 + ggg) = WorksheetFunction.Max(Range(Cells(aaa, 13 + ggg), Cells(bbb, 13 + ggg)))
 
 
 
 End If



Next i
ggg = ggg + 2

 'If z = 1 Then
'With Range(Cells(aaa, 29), Cells(bbb, 29))
'ActiveSheet.Shapes.AddShape(Type:=msoShapeRightBrace, Left:=.Left, Top:=.Top, Width:=.Width, Height:=.Height).Select
'End With
'Range(Cells(aaa, 30), Cells(bbb, 30)).Select
'With Selection
'.HorizontalAlignment = xlCenter
'.VerticalAlignment = xlCenter
'End With
'Selection.Merge
'ActiveCell.FormulaR1C1 = i + 1
'Columns("AD:AD").ColumnWidth = 2.5
'Columns("AC:AC").ColumnWidth = 1
'End If

Next z

aaa = 0
bbb = 0
i = 0
s = 0
z = 0


'''''''''
For s = 0 To 7
For i = 0 To y
fff = 0
If i = 0 Then
aaa = 高精度 - aa + 1
bbb = aa
ElseIf i = 1 Then
aaa = aaa - bb
bbb = bb
ElseIf i = 2 Then
aaa = aaa - cc
bbb = cc
ElseIf i = 3 Then
aaa = aaa - dd
bbb = dd
ElseIf i = 4 Then
aaa = aaa - ee
bbb = ee
End If

For z = 1 To bbb

 

If fff = 0 Then
If Cells(aaa + z, 12 + s) = Cells(i + 1, 31 + s) Then
 'Cells(aaa + z, 12 + s).Font.Bold = True
 Cells(aaa + z, 12 + s).Font.Underline = xlUnderlineStyleSingle
 

 
 fff = 1
 End If
 End If
 
 
 
 Next z
 Next i
 Next s
 Else
 Range(Cells(1, 1), Cells(高精度 + 1, 28)).Select
 Selection.BorderAround Weight:=xlThick
 
End If
'ここから下は中精度
y = 0
If kk > 0 Then
y = 4
ElseIf jj > 0 Then
y = 3
ElseIf hh > 0 Then
y = 2
ElseIf gg > 0 Then
y = 1
ElseIf ff > 0 Then
y = 0
ElseIf ff = 0 Then

End If
If ff > 0 Then
Range(Cells(高精度 + 中精度 + 1, 1), Cells(2, 28)).Select
Selection.BorderAround Weight:=xlThick

hhh = 0
ggg = 0
aaa = 0
bbb = 0
For z = 0 To 3
For i = 0 To y
If i = 0 Then
aaa = 高精度 + 中精度 - ff + 2
bbb = 高精度 + 中精度 + 1
hhh = 1
ElseIf i = 1 Then
aaa = aaa - gg
bbb = bbb - ff
hhh = 2
ElseIf i = 2 Then
aaa = aaa - hh
bbb = bbb - gg
hhh = 3
ElseIf i = 3 Then
aaa = aaa - jj
bbb = bbb - hh
hhh = 4
ElseIf i = 4 Then
aaa = aaa - kk
bbb = bbb - jj
hhh = 5
End If
 Range(Cells(aaa, 1), Cells(bbb, 28)).Select
Selection.BorderAround Weight:=xlThick
If z <> 1 Then
Cells(hhh + 5, 31 + ggg) = WorksheetFunction.Min(Range(Cells(aaa, 12 + ggg), Cells(bbb, 12 + ggg)))
Cells(hhh + 5, 32 + ggg) = WorksheetFunction.Max(Range(Cells(aaa, 13 + ggg), Cells(bbb, 13 + ggg)))
 End If
 Next i
 ggg = ggg + 2
 Next z
 aaa = 0
bbb = 0
i = 0
s = 0
z = 0
For s = 0 To 7
For i = 0 To y
fff = 0
If i = 0 Then
aaa = 高精度 + 中精度 - ff + 1
bbb = ff

ElseIf i = 1 Then
aaa = aaa - gg
bbb = gg
ElseIf i = 2 Then
aaa = aaa - hh
bbb = hh
ElseIf i = 3 Then
aaa = aaa - jj
bbb = jj
ElseIf i = 4 Then
aaa = aaa - kk
bbb = kk
End If
For z = 1 To bbb
If fff = 0 Then
If Cells(aaa + z, 12 + s) = Cells(i + 6, 31 + s) Then
'Cells(aaa + z, 12 + s).Font.Bold = True
Cells(aaa + z, 12 + s).Font.Underline = xlUnderlineStyleSingle
fff = 1
End If
End If
Next z
Next i
Next s
Else: Range(Cells(1, 1), Cells(高精度 + 中精度 + 1, 28)).Select
Selection.BorderAround Weight:=xlThick
End If
If 廃棄 > 0 Then
Range(Cells(高精度 + 中精度 + 2, 1), Cells(高精度 + 中精度 + 廃棄 + 1, 28)).Select
Selection.Borders.LineStyle = True
Selection.BorderAround Weight:=xlThick

End If
  
 Range("AE1:AL10").Clear
 Application.ScreenUpdating = True

End Sub
Sub 自動印刷1()
  Selection.AutoFilter
    ActiveSheet.Range("$A$1:$AB$50").AutoFilter Field:=28, Criteria1:="=中精度", _
        Operator:=xlOr, Criteria2:="=廃棄"
   
    Call 帳票印刷設定
     ActiveWindow.SelectedSheets.PrintOut Copies:=1, Collate:=True, _
        IgnorePrintAreas:=False
    ActiveSheet.Range("$A$1:$AB$50").AutoFilter Field:=28
    Selection.AutoFilter
Selection.AutoFilter
    ActiveSheet.Range("$A$1:$AB$50").AutoFilter Field:=28, Criteria1:="=高精度"
   
   
    Call 帳票印刷設定
     ActiveWindow.SelectedSheets.PrintOut Copies:=1, Collate:=True, _
        IgnorePrintAreas:=False
    ActiveSheet.Range("$A$1:$AB$50").AutoFilter Field:=28
    Selection.AutoFilter

End Sub
Sub 自動印刷2()
 Call 帳票印刷設定
     ActiveWindow.SelectedSheets.PrintOut Copies:=1, Collate:=True, _
        IgnorePrintAreas:=False
End Sub
