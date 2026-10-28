Attribute VB_Name = "定盤データ処理"
Option Explicit

Sub 歪解析()

Application.ScreenUpdating = False '処理高速化のための画面更新停止

'歪データ開始場所の特定
Dim temp As Range: Set temp = Cells.Find("HIZUMI", LookAt:=xlWhole)
If temp Is Nothing Then Exit Sub
stData = Cells.Find("HIZUMI", LookAt:=xlWhole).row + 2
endData = Cells(stData - 1, 1) * Cells(stData - 1, 2) 'ﾃﾞｰﾀ総数

For a = 1 To 9 '旧歪データ収集
OldHIZUMI(a) = Cells(Cells.Find("OBLIQUEHIZUMI", LookAt:=xlWhole).row + a, 2)
Next a

'X・Y軸データ収集
For a = 1 To 21
X_axis(22 - a) = Cells(stData + a - 1, 2) 'X軸
Y_axis(42 - a) = Cells(stData + (a - 1) * 21, 3) 'Y軸（0～20）
Y_axis(21 - a) = Cells(stData + (a + 20) * 21, 3) 'Y軸（21～41）
Next a

'データ読み取り
okFlag = 0 'フラグ初期化
For a = 1 To endData
  Xnum(a) = Cells(stData + a - 1, 2)
  Ynum(a) = Cells(stData + a - 1, 3)
  BaseDATA(a) = Cells(stData + a - 1, 4)
  
  If UserForm1.OptionButton1 = True Then
  '測定対象範囲は4mm～50mmまでの為、3.5mm以下及び100mm以上は異常値とする
    If BaseDATA(a) >= 100000 Or BaseDATA(a) <= 3500 Then  '異常値回避
        BaseDATA(a) = 0
    End If
  End If

Next a

Call 位置決め

SheetsName = "HIZUMI"
Call シートの存在チェック
Cells.ColumnWidth = 2

Cells(A1 - 2, B1).Select
Call 異常値マーキング
Range(Cells(A1 - 2, B1 + 1), Cells(A1 - 2, 28)).Merge
Cells(A1 - 2, B1 + 1) = "異常値発生場所（データ置き換え済み）"
Range(Cells(A1 - 1, B1 + 1), Cells(A1 - 1, 28)).Merge
Cells(A1 - 1, B1 + 1) = "LOT情報 " & UserForm1.ComboBox2 & " " & UserForm1.ComboBox3

Cells(11, 2) = "歪算出"
For a = 1 To 9 '旧歪データ収集
Cells(a + 11, 3) = OldHIZUMI(a)
Next a

'軸目盛記入
For a = 1 To 21  '横軸
  Cells(A1, B1 + a) = X_axis(a)
Next a
  
For a = 1 To 41  '縦軸
  Cells(A1 + a, B1) = Y_axis(a)
Next a

'データ記入
a = 1
 For i = 0 To 40
  For j = 0 To 20
  
   If UserForm1.OptionButton1 = True Then
   'データが異常値の時の処理**************************************************************
   If BaseDATA(a) = 0 Then
     BaseDATA(a) = BaseDATA(a - 1) '異常値を１つ前の座標データに置き換え
     
     If BaseDATA(a - 1) = 0 Then '１つ前のデータが0の場合、１つ後のデータと置き換え
      BaseDATA(a) = BaseDATA(a + 1)
     End If
     
     Cells(A1 + 41 - i, B1 + 21 - j).Select
     Call 異常値マーキング
   End If
   '**************************************************************************************
   End If
   
   Cells(A1 + 41 - i, B1 + 21 - j) = BaseDATA(a)
   a = a + 1
   
  Next j
 Next i
 
Cells.EntireColumn.AutoFit
    
   RYOIKI = "R" & A1 + 1 & "C" & B1 + 1 & ":" & "R" & A1 + 41 & "C" & B1 + 21
   Cells(3, 3).FormulaR1C1 = "=AVERAGE(" & RYOIKI & ")"
   Cells(4, 3).FormulaR1C1 = "=MAX(" & RYOIKI & ")"
   Cells(5, 3).FormulaR1C1 = "=MIN(" & RYOIKI & ")"
   Cells(6, 3).FormulaR1C1 = "=MAX(" & RYOIKI & ")" & "-MIN(" & RYOIKI & ")"
   Cells(3, 3).NumberFormatLocal = "0"
   Cells(4, 3).NumberFormatLocal = "0"
   Cells(5, 3).NumberFormatLocal = "0"
   Cells(6, 3).NumberFormatLocal = "0"


'幅反り最大値算出
HABAmax = 0
For a = 1 To 41
  Set RYOIKI_X = Range(Cells(A1 + a, B1 + 1), Cells(A1 + a, B1 + 21))
  HABA(a) = Application.WorksheetFunction.Max(RYOIKI_X) - Application.WorksheetFunction.Min(RYOIKI_X)
  If HABA(a) > HABAmax Then
  HABAmax = HABA(a)
  End If
Next a
Cells(8, 3) = HABAmax


'丈反り最大値算出
TAKEmax = 0
For a = 1 To 21
  Set RYOIKI_Y = Range(Cells(A1 + 1, B1 + a), Cells(A1 + 41, B1 + a))
  TAKE(a) = Application.WorksheetFunction.Max(RYOIKI_Y) - Application.WorksheetFunction.Min(RYOIKI_Y)
  If TAKE(a) > TAKEmax Then
  TAKEmax = TAKE(a)
  End If
Next a
Cells(9, 3) = TAKEmax

Call ラベル設定1
    
Call 色付け 'グラフィカル表示
    
Call グラフ処理
    
Cells(A1, B1) = "座標(mm)"

Call 旧方式歪値算出

Range(Cells(A1, B1), Cells(A1 + 41, B1)).Select
Call 座標表示部書式設定
Range(Cells(A1, B1), Cells(A1, B1 + 21)).Select
Call 座標表示部書式設定

    Range("B47:AA59").Merge
    Cells(47, 2) = _
    "歪算出計算式について。左上を(0,0)とし、" & Chr(10) & "下記座標データの最大-最小を各ポイントの歪としています。" & Chr(10) & _
    "2D対象座標LT=39,3 39,4 39,5 39,6 39,7 39,8 39,9 39,10 39,11 39,12 39,13 39,14 39,15 39,16 39,17" & Chr(10) & _
    "2D対象座標LU=23,8 25,7 27,6 29,5 31,4 33,3 35,2" & Chr(10) & _
    "2D対象座標LD=23,12 25,13 27,14 29,15 31,16 33,17 35,18" & Chr(10) & _
    "2D対象座標UP=13,19 14,19 15,19 16,19 17,19 18,19 19,19 20,19 21,19 22,19 23,19 24,19 25,19 26,19 27,19" & Chr(10) & _
    "2D対象座標CT=20,3 20,4 20,5 20,6 20,7 20,8 20,9 20,10 20,11 20,12 20,13 20,14 20,15 20,16 20,17" & Chr(10) & _
    "2D対象座標DW=13,1 14,1 15,1 16,1 17,1 18,1 19,1 20,1 21,1 22,1 23,1 24,1 25,1 26,1 27,1" & Chr(10) & _
    "2D対象座標RU=5,2 7,3 9,4 11,5 13,6 15,7 17,8" & Chr(10) & _
    "2D対象座標RT=1,3 1,4 1,5 1,6 1,7 1,8 1,9 1,10 1,11 1,12 1,13 1,14 1,15 1,16 1,17" & Chr(10) & _
    "2D対象座標RD=5,18 7,17 9,16 11,15 13,14 15,13 17,12"

    
    
Cells.EntireColumn.AutoFit

Application.ScreenUpdating = True '画面更新再開
    
    
    
End Sub

Sub 座標表示部書式設定()

    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorLight1
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    With Selection.Font
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
    End With
    Selection.NumberFormatLocal = "0_ "

End Sub

Sub code()

AC(1) = "A"
AC(2) = "B"
AC(3) = "C"
AC(4) = "D"
AC(5) = "E"
AC(6) = "F"
AC(7) = "G"
AC(8) = "H"
AC(9) = "I"
AC(10) = "J"
AC(11) = "K"
AC(12) = "L"
AC(13) = "M"
AC(14) = "N"
AC(15) = "O"
AC(16) = "P"
AC(17) = "Q"
AC(18) = "R"
AC(19) = "S"
AC(20) = "T"
AC(21) = "U"
AC(22) = "V"
AC(23) = "W"
AC(24) = "X"
AC(25) = "Y"
AC(26) = "Z"
AC(0) = "Z"

End Sub

Function FuncALF(Ain As Integer) As String

Call code
  
If Ain <= 26 Then
  Ans = AC(Ain)
Else

  i = 1
  Do Until Ain = 0
      Aout(i) = AC(Ain Mod 26) '余り
  
      If Ain \ 26 = 1 And (Ain Mod 26) = 0 Then
          Ain = 0
      End If
      
      Ain = Ain \ 26 '商
      i = i + 1
      
  Loop
  
  Ans = Aout(1)
  
  If i >= 2 Then
      For j = 2 To i
      Ans = Aout(j) & Ans
      Next j
  End If

End If

FuncALF = Ans

End Function


Sub 旧方式歪値算出()

    '初期化
    LT = 0
    CT = 0
    RT = 0
    UP = 0
    DW = 0
    LU = 0
    LD = 0
    RU = 0
    RD = 0
    '初期化
    LTmax = 0
    CTmax = 0
    RTmax = 0
    UPmax = 0
    DWmax = 0
    LUmax = 0
    LDmax = 0
    RUmax = 0
    RDmax = 0
    '初期化
    LTmin = 10 ^ 10
    CTmin = 10 ^ 10
    RTmin = 10 ^ 10
    UPmin = 10 ^ 10
    DWmin = 10 ^ 10
    LUmin = 10 ^ 10
    LDmin = 10 ^ 10
    RUmin = 10 ^ 10
    RDmin = 10 ^ 10
    
    
    'データ読み込み(左上が原点（0,0）)
    For a = 0 To 40
      For b = 0 To 20
        HIZUMI(a, b) = Cells(A1 + 1 + a, B1 + 1 + b)
      Next b
    Next a
    
    
    'LT=39,3 39,4 39,5 39,6 39,7 39,8 39,9 39,10 39,11 39,12 39,13 39,14 39,15 39,16 39,17"
    For j = 3 To 17
    LT = HIZUMI(39, j)
      If LT >= LTmax Then
        LTmax = HIZUMI(39, j)
      End If
      If LT <= LTmin Then
        LTmin = HIZUMI(39, j)
      End If
    Next j
    
    
    'LU=23,12 25,13 27,14 29,15 31,16 33,17 35,18"
    k = 12
    For i = 23 To 35 Step 2
    LU = HIZUMI(i, k)
      If LU >= LUmax Then
        LUmax = HIZUMI(i, k)
      End If
      If LU <= LUmin Then
        LUmin = HIZUMI(i, k)
      End If
    k = k + 1
    Next i
    
    
    'LD=23,8 25,7 27,6 29,5 31,4 33,3 35,2"
    k = 8
    For i = 23 To 35 Step 2
    LD = HIZUMI(i, k)
      If LD >= LDmax Then
        LDmax = HIZUMI(i, k)
      End If
      If LD <= LDmin Then
        LDmin = HIZUMI(i, k)
      End If
    k = k - 1
    Next i
    
    
    'UP=13,19 14,19 15,19 16,19 17,19 18,19 19,19 20,19 21,19 22,19 23,19 24,19 25,19 26,19 27,19"
    For i = 13 To 27
    UP = HIZUMI(i, 19)
      If UP >= UPmax Then
        UPmax = HIZUMI(i, 19)
      End If
      If UP <= UPmin Then
        UPmin = HIZUMI(i, 19)
      End If
    Next i


    'CT=20,3 20,4 20,5 20,6 20,7 20,8 20,9 20,10 20,11 20,12 20,13 20,14 20,15 20,16 20,17"
    For j = 3 To 17
    CT = HIZUMI(20, j)
      If CT >= CTmax Then
        CTmax = HIZUMI(20, j)
      End If
      If CT <= CTmin Then
        CTmin = HIZUMI(20, j)
      End If
    Next j

    
    'DW=13,1 14,1 15,1 16,1 17,1 18,1 19,1 20,1 21,1 22,1 23,1 24,1 25,1 26,1 27,1"
    For i = 13 To 27
    DW = HIZUMI(i, 1)
      If DW >= DWmax Then
        DWmax = HIZUMI(i, 1)
      End If
      If DW <= DWmin Then
        DWmin = HIZUMI(i, 1)
      End If
    Next i
    
    
    'RU=5,18 7,17 9,16 11,15 13,14 15,13 17,12"
    k = 18
    For i = 5 To 17 Step 2
    RU = HIZUMI(i, k)
      If RU >= RUmax Then
        RUmax = HIZUMI(i, k)
      End If
      If RU <= RUmin Then
        RUmin = HIZUMI(i, k)
      End If
    k = k - 1
    Next i
  
  
    'RD=5,2 7,3 9,4 11,5 13,6 15,7 17,8"
    k = 2
    For i = 5 To 17 Step 2
    RD = HIZUMI(i, k)
      If RD >= RDmax Then
        RDmax = HIZUMI(i, k)
      End If
      If RD <= RDmin Then
        RDmin = HIZUMI(i, k)
      End If
    k = k + 1
    Next i
    
    
    'RT=1,3 1,4 1,5 1,6 1,7 1,8 1,9 1,10 1,11 1,12 1,13 1,14 1,15 1,16 1,17"
    For j = 3 To 17
    RT = HIZUMI(1, j)
      If RT >= RTmax Then
        RTmax = HIZUMI(1, j)
      End If
      If RT <= RTmin Then
        RTmin = HIZUMI(1, j)
      End If
    Next j

    '旧歪計算値
    'Cells(21, 2) = "LT"
    'Cells(22, 2) = "LU"
    'Cells(23, 2) = "LD"
    'Cells(24, 2) = "UP"
    'Cells(25, 2) = "CT"
    'Cells(26, 2) = "DW"
    'Cells(27, 2) = "RU"
    'Cells(28, 2) = "RD"
    'Cells(29, 2) = "RT"
    
    'Cells(21, 3) = LTmax - LTmin
    'Cells(22, 3) = LUmax - LUmin
    'Cells(23, 3) = LDmax - LDmin
    'Cells(24, 3) = UPmax - UPmin
    'Cells(25, 3) = CTmax - CTmin
    'Cells(26, 3) = DWmax - DWmin
    'Cells(27, 3) = RUmax - RUmin
    'Cells(28, 3) = RDmax - RDmin
    'Cells(29, 3) = RTmax - RTmin
    
End Sub


Sub 色付け()

    '2色　色付け範囲設定
    Cells(A1 + 1, B1 + 1).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
        
    Selection.NumberFormatLocal = "0_ ;[赤]-0 "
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
    Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 50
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

End Sub
Sub ラベル設定1()

      Cells(3, 2) = "平均値"
      Cells(4, 2) = "最大値"
      Cells(5, 2) = "最小値"
      Cells(6, 2) = "差"
      
      Cells(3, 4) = "μm"
      Cells(4, 4) = "μm"
      Cells(5, 4) = "μm"
      Cells(6, 4) = "μm"
      
      Cells(8, 2) = "幅反り"
      Cells(9, 2) = "丈反り"
      
      Cells(8, 4) = "μm"
      Cells(9, 4) = "μm"
      
      Cells(12, 2) = "LT"
      Cells(13, 2) = "LU"
      Cells(14, 2) = "LD"
      Cells(15, 2) = "UP"
      Cells(16, 2) = "CT"
      Cells(17, 2) = "DW"
      Cells(18, 2) = "RU"
      Cells(19, 2) = "RD"
      Cells(20, 2) = "RT"
      
      For a = 12 To 20
      Cells(a, 4) = "μm"
      Next a
      
End Sub

Sub ラベル設定2()

      Cells(7, 2) = "計算箇所"
      Cells(8, 2) = "LT"
      Cells(9, 2) = "LU"
      Cells(10, 2) = "LD"
      Cells(11, 2) = "UP"
      Cells(12, 2) = "CT"
      Cells(13, 2) = "DW"
      Cells(14, 2) = "RU"
      Cells(15, 2) = "RD"
      Cells(16, 2) = "RT"
      
      Cells(7, 3) = "補正前"

      
      Cells(7, 4) = "補正後"

End Sub


Sub グラフ処理()

    graf = "" '初期化
    ActiveSheet.Shapes.AddChart.Select
    ActiveChart.ChartType = xlSurfaceWireframe
    graf = "HIZUMI!" & FuncALF(CInt(B1)) & A1 & ":" & FuncALF(CInt(B1 + 21)) & A1 + 41
    ActiveChart.SetSourceData Source:=Range(graf)
    ActiveSheet.Shapes("グラフ 1").IncrementLeft -250 '310 '表からの相対位置
    ActiveSheet.Shapes("グラフ 1").IncrementTop -150 '-160 '表からの相対位置
    
    ActiveSheet.Shapes("グラフ 1").ScaleWidth 1.68, msoFalse, msoScaleFromTopLeft
    ActiveSheet.Shapes("グラフ 1").ScaleHeight 1.66, msoFalse, msoScaleFromTopLeft
    ActiveChart.ClearToMatchStyle
    ActiveChart.ChartStyle = 48
    ActiveChart.ClearToMatchStyle
    
    ActiveSheet.Shapes("グラフ 1").ThreeD.RotationY = 0 '120
    ActiveSheet.Shapes("グラフ 1").ThreeD.RotationX = 0 '-30
    
    ActiveChart.ApplyLayout (1)
    ActiveSheet.ChartObjects("グラフ 1").Activate
    ActiveChart.ChartTitle.text = "定盤歪グラフ"
    ActiveChart.Axes(xlValue, xlPrimary).AxisTitle.text = "定盤から板上部までの距離（μm）"
    ActiveChart.Axes(xlCategory, xlPrimary).AxisTitle.text = "定盤位置座標（mm）　中心を（0,0）"


End Sub
Sub 異常値マーキング()

    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Color = -16776961
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Color = -16776961
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = -16776961
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Color = -16776961
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    
End Sub

Sub マーキング()

    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Color = RGB(0, 255, 0)
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Color = RGB(0, 255, 0)
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(0, 255, 0)
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Color = RGB(0, 255, 0)
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    
End Sub

Public Sub Kousei() '2022.02.09_校正値保存
If Not WsCheck("校正記録") Then Exit Sub
If Not WsCheck("DATA") Then Exit Sub
If Not WsCheck("KouseiData") Then Exit Sub
Dim ws As Worksheet:   Set ws = ThisWorkbook.Sheets("DATA")
Dim Kou As Worksheet:  Set Kou = ThisWorkbook.Sheets("校正記録")
Dim Defa As Worksheet: Set Defa = ThisWorkbook.Sheets("KouseiData")
If Not ws.Cells(1, 1) = "HABA" Then Exit Sub
Dim ER As Long:            ER = UR(Kou, 3) + 1
'転記
'--寸法
Kou.Cells(ER, 3) = ws.Cells(9, 2) '巾1
Kou.Cells(ER, 5) = ws.Cells(10, 2) '巾2
Kou.Cells(ER, 7) = ws.Cells(11, 2) '巾3
Kou.Cells(ER, 9) = ws.Cells(18, 2) '丈1
Kou.Cells(ER, 11) = ws.Cells(19, 2) '丈2
Kou.Cells(ER, 13) = ws.Cells(23, 1) '対角線
'--ﾃﾞﾌｫﾙﾄﾃﾞｰﾀ
Kou.Cells(ER, 15) = Defa.Cells(4, 2) '北10
Kou.Cells(ER, 17) = Defa.Cells(4, 3) '北15
Kou.Cells(ER, 19) = Defa.Cells(3, 2) '南10
Kou.Cells(ER, 21) = Defa.Cells(3, 3) '南15

Kou.Activate
End Sub
Public Sub 履歴保存() 'Format$(Now, "yyyy/mm/dd"))
Dim ws As Worksheet, flag As Boolean
Dim Lotname As String, MonthName As String, DayLotName As String
Dim SetPath As String, MonthPath As String
Application.DisplayAlerts = False
Dim wkArray()
Dim idx, Cnt As Long, fCount As Long

Dim KouPath As String: KouPath = "C:\校正履歴"
Dim BacPath As String: BacPath = "\\NLM-LANDISK\disk1\PC3\校正履歴"
Dim LN As String
Dim SaveSh As Worksheet: Set SaveSh = ThisWorkbook.Sheets("校正記録")
Dim CountWS As Worksheet
'原本(Excelﾌｧｲﾙ)保存
With ThisWorkbook
  For idx = 1 To .Worksheets.count
    Set CountWS = .Worksheets(idx)
    If CountWS.Name = "校正記録" Then
      Cnt = Cnt + 1
      ReDim Preserve wkArray(1 To Cnt)
      wkArray(Cnt) = CountWS.Name
    End If
  Next idx
End With

On Error GoTo CopyError '2025.7.1

If Cnt = 0 Then '保存シートがないとエラーになる
  Exit Sub
Else
  ThisWorkbook.Worksheets(wkArray).Copy
End If

Dim BK As Workbook: Set BK = ActiveWorkbook '新規ブック側
'************************************月毎にﾌｫﾙﾀﾞを作成してその中に格納する
  MonthName = Format(Date, "yyyy.mm")
  MonthPath = KouPath & "\" & MonthName
  If Dir(MonthPath, vbDirectory) = "" Then 'vbDirectory必要　指定すると引数setPathで指定したﾌｫﾙﾀﾞがあればﾌｫﾙﾀﾞ名を返し,なければ長さ0の文字列「""」を返します。
      MkDir MonthPath 'ﾌｫﾙﾀﾞを作成
  End If
'************************************名前を付けて保存
  DayLotName = Format(Date, "yyyymm")
  SetPath = MonthPath & "\" & DayLotName
  BK.SaveAs (SetPath & "校正記録" & ".xlsx")
 '************************************
'バックアップ用
  MonthPath = BacPath & "\" & MonthName
  If Dir(MonthPath, vbDirectory) = "" Then 'vbDirectory必要　指定すると引数setPathで指定したﾌｫﾙﾀﾞがあればﾌｫﾙﾀﾞ名を返し,なければ長さ0の文字列「""」を返します。
      MkDir MonthPath 'ﾌｫﾙﾀﾞを作成
  End If
  SetPath = MonthPath & "\" & DayLotName
  BK.SaveAs (SetPath & "校正記録" & ".xlsx")
BK.Close
ThisWorkbook.Activate
Application.DisplayAlerts = True

Exit Sub

'エラーが出た場合のみ
CopyError:
MsgBox "これたまに出るエラーなんだわ" & vbCrLf & "保存してエクセルを閉じてからやり直すと解消します"
End
End Sub

Public Sub Hantei() '2022.02.22_校正値判定****許容値計算追加2022.03.01
'5*10
If Not WsCheck("校正記録") Then Exit Sub
Dim Kou As Worksheet: Set Kou = ThisWorkbook.Sheets("校正記録")
Dim ER As Long:           ER = UR(Kou, 3)
Dim i As Long, a As Long
'クリア
For i = 9 To ER
  For a = 4 To 22 Step 2
    Kou.Cells(i, a) = ""
    Kou.Cells(i, a).Font.Color = RGB(0, 0, 0)
     Kou.Cells(i, 16).Font.Size = 11
  Next a
Next i
For i = 10 To 14
  For a = 27 To 28
    Kou.Cells(i, a) = ""
    Kou.Cells(i, 29) = ""
  Next a
Next i
'レーザー
Dim L北10 As Double:   L北10 = Format(Val(Kou.Cells(2, 28)), "0.00")
Dim L北15 As Double:   L北15 = Format(Val(Kou.Cells(2, 29)), "0.00")
Dim L南10 As Double:   L南10 = Format(Val(Kou.Cells(3, 28)), "0.00")
Dim L南15 As Double:   L南15 = Format(Val(Kou.Cells(3, 29)), "0.00")
Dim L許容北 As Double: L許容北 = Format(Val(Kou.Cells(2, 30)), "0.00")
Dim L許容南 As Double: L許容南 = Format(Val(Kou.Cells(3, 30)), "0.00")

For i = 9 To ER
  If Kou.Cells(i, 15) <> "" And IsNumeric(Kou.Cells(i, 15)) Then
    If Abs(L北10 - Val(Kou.Cells(i, 15))) > (L許容北) Then
      Kou.Cells(i, 16) = Abs(L北10 - Val(Kou.Cells(i, 15)))
    Else
      Kou.Cells(i, 16) = "○"
      Kou.Cells(i, 16).Font.Size = 18
    End If
  End If
  If Kou.Cells(i, 17) <> "" And IsNumeric(Kou.Cells(i, 17)) Then
    If Abs(L北15 - Val(Kou.Cells(i, 17))) > (L許容北) Then
      Kou.Cells(i, 18) = Abs(L北15 - Val(Kou.Cells(i, 17)))
    Else
      Kou.Cells(i, 18) = "○"
      Kou.Cells(i, 18).Font.Size = 18
    End If
  End If
  If Kou.Cells(i, 19) <> "" And IsNumeric(Kou.Cells(i, 19)) Then '2023.2.7_計算結果表示がL北10だったL南10に修正
    If Abs(L南10 - Val(Kou.Cells(i, 19))) > (L許容南) Then
      Kou.Cells(i, 20) = Abs(L南10 - Val(Kou.Cells(i, 19)))
    Else
      Kou.Cells(i, 20) = "○"
      Kou.Cells(i, 20).Font.Size = 18
    End If
  End If
  If Kou.Cells(i, 21) <> "" And IsNumeric(Kou.Cells(i, 21)) Then
    If Abs(L南15 - Val(Kou.Cells(i, 21))) > (L許容南) Then
      Kou.Cells(i, 22) = Abs(L南15 - Val(Kou.Cells(i, 21)))
    Else
      Kou.Cells(i, 22) = "○"
      Kou.Cells(i, 22).Font.Size = 18
    End If
  End If
Next i
For i = 9 To ER
  If IsNumeric(Kou.Cells(i, 16)) Then
    If (Kou.Cells(i, 15)) > L北10 Then Kou.Cells(i, 16).Font.Color = RGB(0, 0, 255) '正
    If (Kou.Cells(i, 15)) < L北10 Then
      Kou.Cells(i, 16) = "-" & Kou.Cells(i, 16)
      Kou.Cells(i, 16).Font.Color = RGB(255, 0, 0) '負
    End If
  End If
  If IsNumeric(Kou.Cells(i, 18)) Then
    If (Kou.Cells(i, 17)) > L北15 Then Kou.Cells(i, 18).Font.Color = RGB(0, 0, 255) '正
    If (Kou.Cells(i, 17)) < L北15 Then
      Kou.Cells(i, 18) = "-" & Kou.Cells(i, 18)
      Kou.Cells(i, 18).Font.Color = RGB(255, 0, 0) '負
    End If
  End If
  
  If IsNumeric(Kou.Cells(i, 20)) Then
    If (Kou.Cells(i, 19)) > L南10 Then Kou.Cells(i, 20).Font.Color = RGB(0, 0, 255) '正
    If (Kou.Cells(i, 19)) < L南10 Then '2023.2.7_計算結果表示がL北10だったL南10に修正
      Kou.Cells(i, 20) = "-" & Kou.Cells(i, 20)
      Kou.Cells(i, 20).Font.Color = RGB(255, 0, 0) '負
    End If
  End If
  If IsNumeric(Kou.Cells(i, 22)) Then
    If (Kou.Cells(i, 21)) > L南15 Then Kou.Cells(i, 22).Font.Color = RGB(0, 0, 255) '正
    If (Kou.Cells(i, 21)) < L南15 Then
      Kou.Cells(i, 22) = "-" & Kou.Cells(i, 22)
      Kou.Cells(i, 22).Font.Color = RGB(255, 0, 0) '負
    End If
  End If
Next i
'タッチセンサー
Dim 現温度 As Double
Dim 過温度 As Double: 過温度 = Val(Kou.Cells(8, 23)) '基準温度20℃
Dim 係数 As Double:   係数 = 0.23
'許容公差=絶対値((20-測定時温度)/10)*0.23*(基準板寸法/1000)
'*JIS H4000　6.4　6.6 板　板厚及び合せ板の長さの許容差:20℃の基準温度に対し、10℃辺り1000mmにつき0.23mmの寸法変化が許容される
Dim 校正C As Double: 校正C = Format(Val(Kou.Cells(10, 26)), "0.0")
Dim 校正D As Double: 校正D = Format(Val(Kou.Cells(11, 26)), "0.0")
Dim 校正E As Double: 校正E = Format(Val(Kou.Cells(12, 26)), "0.0")
Dim 校正A As Double: 校正A = Format(Val(Kou.Cells(13, 26)), "0.0")
Dim 校正B As Double: 校正B = Format(Val(Kou.Cells(14, 26)), "0.0")
Dim 校正G As Double: 校正G = Format(Val(Kou.Cells(15, 26)), "0.0")
Dim countA As Long
For countA = 9 To 39
'If (IsNumeric(Kou.Cells(CountA, 1)) = False Or Kou.Cells(CountA, 1) = "") Then GoTo SkipLine   '各温度で計算する
'現温度 = (Kou.Cells(CountA, 1))
'2022.03.02_現状の仕組みではどうやっても外れる
'    Dim 許容値C As Double: 許容値C = Format(Abs(((Val(過温度) - Val(現温度)) / 10) * 係数 * (校正C / 1000)), "0.00")
'    Dim 許容値D As Double: 許容値D = Format(Abs(((Val(過温度) - Val(現温度)) / 10) * 係数 * (校正D / 1000)), "0.00")
'    Dim 許容値E As Double: 許容値E = Format(Abs(((Val(過温度) - Val(現温度)) / 10) * 係数 * (校正E / 1000)), "0.00")
'    Dim 許容値A As Double: 許容値A = Format(Abs(((Val(過温度) - Val(現温度)) / 10) * 係数 * (校正A / 1000)), "0.00")
'    Dim 許容値B As Double: 許容値B = Format(Abs(((Val(過温度) - Val(現温度)) / 10) * 係数 * (校正B / 1000)), "0.00")
 '5*10
If (IsNumeric(Kou.Cells(countA, 3)) = False Or Kou.Cells(countA, 3) = "" Or Kou.Cells(countA, 24) <> "") Then GoTo SkipLine
    Dim 許容値C As Double: 許容値C = 0.5
    Dim 許容値D As Double: 許容値D = 0.5
    Dim 許容値E As Double: 許容値E = 0.5
    Dim 許容値A As Double: 許容値A = 0.5
    Dim 許容値B As Double: 許容値B = 0.5
    Dim 許容値G As Double: 許容値G = 1#
    '<<<<<<<<<<<<<デバック用
    Kou.Cells(10, 29) = 許容値C
    Kou.Cells(11, 29) = 許容値D
    Kou.Cells(12, 29) = 許容値E
    Kou.Cells(13, 29) = 許容値A
    Kou.Cells(14, 29) = 許容値B
    Kou.Cells(15, 29) = 許容値G
    
    Dim CP As Double: CP = Format(校正C + 許容値C, "0.0")
    Dim CM As Double: CM = Format(校正C - 許容値C, "0.0")
    Dim DP As Double: DP = Format(校正D + 許容値D, "0.0")
    Dim DM As Double: DM = Format(校正D - 許容値D, "0.0")
    Dim EP As Double: EP = Format(校正E + 許容値E, "0.0")
    Dim EM As Double: EM = Format(校正E - 許容値E, "0.0")
    Dim AP As Double: AP = Format(校正A + 許容値A, "0.0")
    Dim AM As Double: AM = Format(校正A - 許容値A, "0.0")
    Dim BP As Double: BP = Format(校正B + 許容値B, "0.0")
    Dim BM As Double: BM = Format(校正B - 許容値B, "0.0")
    Dim GP As Double: GP = Format(校正G + 許容値G, "0.0")
    Dim GM As Double: GM = Format(校正G - 許容値G, "0.0")
    Kou.Cells(10, 27) = CM
    Kou.Cells(10, 28) = CP
    Kou.Cells(11, 27) = DM
    Kou.Cells(11, 28) = DP
    Kou.Cells(12, 27) = EM
    Kou.Cells(12, 28) = EP
    Kou.Cells(13, 27) = AM
    Kou.Cells(13, 28) = AP
    Kou.Cells(14, 27) = BM
    Kou.Cells(14, 28) = BP
    Kou.Cells(15, 27) = GM
    Kou.Cells(15, 28) = GP
    '<<<<<<<<<<<<<
      If Kou.Cells(countA, 3) <> "" And IsNumeric(Kou.Cells(countA, 3)) Then '巾C
        If Kou.Cells(countA, 3) < CM Or Kou.Cells(countA, 3) > CP Then
          If Sgn(Kou.Cells(countA, 3) - CM) = -1 Then Kou.Cells(countA, 4) = Kou.Cells(countA, 3) - CM
          If Sgn(CP - Kou.Cells(countA, 3)) = -1 Then Kou.Cells(countA, 4) = Abs(CP - Kou.Cells(countA, 3))
          If Sgn(Kou.Cells(countA, 4)) = 1 Then Kou.Cells(countA, 4).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 4)) = -1 Then Kou.Cells(countA, 4).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 4) = "○"
          Kou.Cells(countA, 4).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 5) <> "" And IsNumeric(Kou.Cells(countA, 5)) Then '巾D
        If Kou.Cells(countA, 5) < DM Or Kou.Cells(countA, 5) > DP Then
          If Sgn(Kou.Cells(countA, 5) - DM) = -1 Then Kou.Cells(countA, 6) = Kou.Cells(countA, 5) - DM
          If Sgn(DP - Kou.Cells(countA, 3)) = -1 Then Kou.Cells(countA, 6) = Abs(DP - Kou.Cells(countA, 5))
          If Sgn(Kou.Cells(countA, 6)) = 1 Then Kou.Cells(countA, 6).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 6)) = -1 Then Kou.Cells(countA, 6).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 6) = "○"
          Kou.Cells(countA, 6).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 7) <> "" And IsNumeric(Kou.Cells(countA, 7)) Then '巾E
        If Kou.Cells(countA, 7) < EM Or Kou.Cells(countA, 7) > EP Then
          If Sgn(Kou.Cells(countA, 7) - EM) = -1 Then Kou.Cells(countA, 8) = Kou.Cells(countA, 7) - EM
          If Sgn(EP - Kou.Cells(countA, 7)) = -1 Then Kou.Cells(countA, 8) = Abs(EP - Kou.Cells(countA, 7))
          If Sgn(Kou.Cells(countA, 8)) = 1 Then Kou.Cells(countA, 8).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 8)) = -1 Then Kou.Cells(countA, 8).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 8) = "○"
          Kou.Cells(countA, 8).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 9) <> "" And IsNumeric(Kou.Cells(countA, 9)) Then '丈A
        If Kou.Cells(countA, 9) < AM Or Kou.Cells(countA, 9) > AP Then
          If Sgn(Kou.Cells(countA, 9) - AM) = -1 Then Kou.Cells(countA, 10) = Kou.Cells(countA, 9) - AM
          If Sgn(AP - Kou.Cells(countA, 9)) = -1 Then Kou.Cells(countA, 10) = Abs(AP - Kou.Cells(countA, 9))
          If Sgn(Kou.Cells(countA, 10)) = 1 Then Kou.Cells(countA, 10).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 10)) = -1 Then Kou.Cells(countA, 10).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 10) = "○"
          Kou.Cells(countA, 10).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 11) <> "" And IsNumeric(Kou.Cells(countA, 11)) Then '丈B
        If Kou.Cells(countA, 11) < BM Or Kou.Cells(countA, 11) > BP Then
          If Sgn(Kou.Cells(countA, 11) - BM) = -1 Then Kou.Cells(countA, 12) = Kou.Cells(countA, 11) - BM
          If Sgn(BP - Kou.Cells(countA, 11)) = -1 Then Kou.Cells(countA, 12) = Abs(BP - Kou.Cells(countA, 11))
          If Sgn(Kou.Cells(countA, 12)) = 1 Then Kou.Cells(countA, 12).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 12)) = -1 Then Kou.Cells(countA, 12).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 12) = "○"
          Kou.Cells(countA, 12).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 13) <> "" And IsNumeric(Kou.Cells(countA, 13)) Then '丈B
        If Kou.Cells(countA, 13) < GM Or Kou.Cells(countA, 13) > GP Then
          If Sgn(Kou.Cells(countA, 13) - GM) = -1 Then Kou.Cells(countA, 14) = Kou.Cells(countA, 13) - GM
          If Sgn(GP - Kou.Cells(countA, 11)) = -1 Then Kou.Cells(countA, 14) = Abs(GP - Kou.Cells(countA, 13))
          If Sgn(Kou.Cells(countA, 14)) = 1 Then Kou.Cells(countA, 14).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 14)) = -1 Then Kou.Cells(countA, 14).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 14) = "○"
          Kou.Cells(countA, 14).Font.Size = 18
        End If
      End If
SkipLine:
Next countA
End Sub
Public Sub Hantei1_2()
'1*2
If Not WsCheck("校正記録") Then Exit Sub
Dim Kou As Worksheet: Set Kou = ThisWorkbook.Sheets("校正記録")
Dim ER As Long:           ER = UR(Kou, 3)
Dim i As Long, a As Long
'クリア
For i = 18 To 23
  For a = 27 To 28
    Kou.Cells(i, a) = ""
    Kou.Cells(i, 29) = ""
  Next a
Next i
'タッチセンサー
Dim 校正C As Double: 校正C = Format(Val(Kou.Cells(18, 26)), "0.0")
Dim 校正D As Double: 校正D = Format(Val(Kou.Cells(19, 26)), "0.0")
Dim 校正E As Double: 校正E = Format(Val(Kou.Cells(20, 26)), "0.0")
Dim 校正A As Double: 校正A = Format(Val(Kou.Cells(21, 26)), "0.0")
Dim 校正B As Double: 校正B = Format(Val(Kou.Cells(22, 26)), "0.0")
Dim 校正G As Double: 校正G = Format(Val(Kou.Cells(23, 26)), "0.0")
Dim countA As Long
For countA = 9 To 39
 '1*2
If Kou.Cells(countA, 24) = "" Then GoTo SkipLine
    Dim 許容値C As Double: 許容値C = 0.5
    Dim 許容値D As Double: 許容値D = 0.5
    Dim 許容値E As Double: 許容値E = 0.5
    Dim 許容値A As Double: 許容値A = 0.5
    Dim 許容値B As Double: 許容値B = 0.5
    Dim 許容値G As Double: 許容値G = 1#
    '<<<<<<<<<<<<<デバック用
    Kou.Cells(18, 29) = 許容値C
    Kou.Cells(19, 29) = 許容値D
    Kou.Cells(20, 29) = 許容値E
    Kou.Cells(21, 29) = 許容値A
    Kou.Cells(22, 29) = 許容値B
    Kou.Cells(23, 29) = 許容値G
    
    Dim CP As Double: CP = Format(校正C + 許容値C, "0.0")
    Dim CM As Double: CM = Format(校正C - 許容値C, "0.0")
    Dim DP As Double: DP = Format(校正D + 許容値D, "0.0")
    Dim DM As Double: DM = Format(校正D - 許容値D, "0.0")
    Dim EP As Double: EP = Format(校正E + 許容値E, "0.0")
    Dim EM As Double: EM = Format(校正E - 許容値E, "0.0")
    Dim AP As Double: AP = Format(校正A + 許容値A, "0.0")
    Dim AM As Double: AM = Format(校正A - 許容値A, "0.0")
    Dim BP As Double: BP = Format(校正B + 許容値B, "0.0")
    Dim BM As Double: BM = Format(校正B - 許容値B, "0.0")
    Dim GP As Double: GP = Format(校正G + 許容値G, "0.0")
    Dim GM As Double: GM = Format(校正G - 許容値G, "0.0")
    Kou.Cells(18, 27) = CM
    Kou.Cells(18, 28) = CP
    Kou.Cells(19, 27) = DM
    Kou.Cells(19, 28) = DP
    Kou.Cells(20, 27) = EM
    Kou.Cells(20, 28) = EP
    Kou.Cells(21, 27) = AM
    Kou.Cells(21, 28) = AP
    Kou.Cells(22, 27) = BM
    Kou.Cells(22, 28) = BP
    Kou.Cells(23, 27) = GM
    Kou.Cells(23, 28) = GP
    '<<<<<<<<<<<<<
      If Kou.Cells(countA, 3) <> "" And IsNumeric(Kou.Cells(countA, 3)) Then '巾C
        If Kou.Cells(countA, 3) < CM Or Kou.Cells(countA, 3) > CP Then
          If Sgn(Kou.Cells(countA, 3) - CM) = -1 Then Kou.Cells(countA, 4) = Kou.Cells(countA, 3) - CM
          If Sgn(CP - Kou.Cells(countA, 3)) = -1 Then Kou.Cells(countA, 4) = Abs(CP - Kou.Cells(countA, 3))
          If Sgn(Kou.Cells(countA, 4)) = 1 Then Kou.Cells(countA, 4).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 4)) = -1 Then Kou.Cells(countA, 4).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 4) = "○"
          Kou.Cells(countA, 4).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 5) <> "" And IsNumeric(Kou.Cells(countA, 5)) Then '巾D
        If Kou.Cells(countA, 5) < DM Or Kou.Cells(countA, 5) > DP Then
          If Sgn(Kou.Cells(countA, 5) - DM) = -1 Then Kou.Cells(countA, 6) = Kou.Cells(countA, 5) - DM
          If Sgn(DP - Kou.Cells(countA, 3)) = -1 Then Kou.Cells(countA, 6) = Abs(DP - Kou.Cells(countA, 5))
          If Sgn(Kou.Cells(countA, 6)) = 1 Then Kou.Cells(countA, 6).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 6)) = -1 Then Kou.Cells(countA, 6).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 6) = "○"
          Kou.Cells(countA, 6).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 7) <> "" And IsNumeric(Kou.Cells(countA, 7)) Then '巾E
        If Kou.Cells(countA, 7) < EM Or Kou.Cells(countA, 7) > EP Then
          If Sgn(Kou.Cells(countA, 7) - EM) = -1 Then Kou.Cells(countA, 8) = Kou.Cells(countA, 7) - EM
          If Sgn(EP - Kou.Cells(countA, 7)) = -1 Then Kou.Cells(countA, 8) = Abs(EP - Kou.Cells(countA, 7))
          If Sgn(Kou.Cells(countA, 8)) = 1 Then Kou.Cells(countA, 8).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 8)) = -1 Then Kou.Cells(countA, 8).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 8) = "○"
          Kou.Cells(countA, 8).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 9) <> "" And IsNumeric(Kou.Cells(countA, 9)) Then '丈A
        If Kou.Cells(countA, 9) < AM Or Kou.Cells(countA, 9) > AP Then
          If Sgn(Kou.Cells(countA, 9) - AM) = -1 Then Kou.Cells(countA, 10) = Kou.Cells(countA, 9) - AM
          If Sgn(AP - Kou.Cells(countA, 9)) = -1 Then Kou.Cells(countA, 10) = Abs(AP - Kou.Cells(countA, 9))
          If Sgn(Kou.Cells(countA, 10)) = 1 Then Kou.Cells(countA, 10).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 10)) = -1 Then Kou.Cells(countA, 10).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 10) = "○"
          Kou.Cells(countA, 10).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 11) <> "" And IsNumeric(Kou.Cells(countA, 11)) Then '丈B
        If Kou.Cells(countA, 11) < BM Or Kou.Cells(countA, 11) > BP Then
          If Sgn(Kou.Cells(countA, 11) - BM) = -1 Then Kou.Cells(countA, 12) = Kou.Cells(countA, 11) - BM
          If Sgn(BP - Kou.Cells(countA, 11)) = -1 Then Kou.Cells(countA, 12) = Abs(BP - Kou.Cells(countA, 11))
          If Sgn(Kou.Cells(countA, 12)) = 1 Then Kou.Cells(countA, 12).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 12)) = -1 Then Kou.Cells(countA, 12).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 12) = "○"
          Kou.Cells(countA, 12).Font.Size = 18
        End If
      End If
      If Kou.Cells(countA, 13) <> "" And IsNumeric(Kou.Cells(countA, 13)) Then '丈B
        If Kou.Cells(countA, 13) < GM Or Kou.Cells(countA, 13) > GP Then
          If Sgn(Kou.Cells(countA, 13) - GM) = -1 Then Kou.Cells(countA, 14) = Kou.Cells(countA, 13) - GM
          If Sgn(GP - Kou.Cells(countA, 11)) = -1 Then Kou.Cells(countA, 14) = Abs(GP - Kou.Cells(countA, 13))
          If Sgn(Kou.Cells(countA, 14)) = 1 Then Kou.Cells(countA, 14).Font.Color = RGB(0, 0, 255) '正'
          If Sgn(Kou.Cells(countA, 14)) = -1 Then Kou.Cells(countA, 14).Font.Color = RGB(255, 0, 0) '負'
        Else
          Kou.Cells(countA, 14) = "○"
          Kou.Cells(countA, 14).Font.Size = 18
        End If
      End If
SkipLine:
Next countA
End Sub


Public Function IsBookOpened(filePath) As Boolean
On Error Resume Next
Open filePath For Append As #1 '保存済みのブックか判定
Close #1

  If Err.Number > 0 Then '既に開かれている場合
    IsBookOpened = True
  Else ' 開かれていない場合
    IsBookOpened = False
  End If
End Function
Public Function GetLatestModifiedFilePath(folderPath As String) As String ''最新校正ファイルを探す_2022.02.28
Dim FSO As FileSystemObject
Set FSO = New FileSystemObject

Dim LatestFilePath As String
Dim LatestModified As Date
Dim File As File
Dim FilesCollection As Files
Set FilesCollection = FSO.GetFolder(folderPath).Files

' 指定フォルダ内のファイル一つ一つについて、
' 更新日付を比較する。
For Each File In FilesCollection
    If LatestModified < File.DateLastModified Then
        LatestModified = File.DateLastModified
        LatestFilePath = File.path
    End If
Next

' 一番最後に更新されたファイルパスを取得。
GetLatestModifiedFilePath = LatestFilePath
End Function
'_2022.03.24***停止<<<<<<<<<<<1つしかなければよいが何個も当日作成した場合拾えない>>>>>>>>>>>>>
Public Function GetKouseiFolder(n As String) As String  '最新校正フォルダを探す_2022.02.28
Dim buffer As String
buffer = Dir(n & "*.*", vbNormal Or vbDirectory)  'ファイル抽出
Dim FileT As String: FileT = Format(Now, "yyyymmdd") '当日日付
Do While buffer <> ""
'  Debug.Print buffer
  buffer = Dir()
  If buffer Like "*" & FileT & "*" Then '当日日付が含まれるフォルダを探す
    GetKouseiFolder = buffer '当日出力されたファイルがあるフォルダ名
    Exit Do
  End If
Loop
If GetKouseiFolder = "" Then
 MsgBox "操作盤で校正を行い、データ出力後にLoadしてください。", vbExclamation
 UserForm1.Tag = "Stop"
End If
End Function

Public Function FolderDateCreate(SetPath As String) As String '最新フォルダ名を取得_2022.03.24
Dim FSO As FileSystemObject
Set FSO = New FileSystemObject

Dim pfl As Folder
Set pfl = FSO.GetFolder(SetPath) ' フォルダを取得

Dim folderName As String
Dim Fl As Folder
Dim myFile As Object 'File
Dim myDate As Date '更新日時の最新値
Dim FileT As String: FileT = Format(Now, "yyyymmdd") '当日日付

For Each Fl In pfl.SubFolders ' サブフォルダの一覧を取得
'    If fl.Name = "TipsFolder" Then  ' 日時を取得したいフォルダ
'        Dim d As Date
'        d = Fl.DateCreated      ' 作成日時を取得
'        d = Fl.DateLastModified ' 更新日時を取得
'        d = Fl.DateLastAccessed ' アクセス日時を取得
'    End If

'更新日が最新のフォルダを抽出
    If myFile Is Nothing Then
      Set myFile = Fl
      myDate = myFile.DateLastModified
    ElseIf Fl.DateLastModified > myDate Then
      Set myFile = Fl
      myDate = myFile.DateLastModified
    End If
Next
If Not myFile Is Nothing Then
  FolderDateCreate = myFile.Name
Else
  FolderDateCreate = ""
End If
'フォルダ作成日が当日かチェック
Dim SetTime As String: SetTime = Mid(FolderDateCreate, 1, 8)
If Not SetTime = FileT Then
 MsgBox "操作盤で校正を行い、データ出力後にLoadしてください。", vbExclamation
 UserForm1.Tag = "Stop"
End If
' 後始末
Set FSO = Nothing

End Function
