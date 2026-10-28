Attribute VB_Name = "補助_宣言"
'不必要なﾃﾞｰﾀ処理を飛ばす
Public skipflag As Byte
Public listflag As Byte
'ﾌｫﾙﾀﾞ名（日付index用）
Public date1 As Variant
Public date2(500) As String, Ldate(1000) As String
'ﾌｫﾙﾀﾞ名（ﾛｯﾄindex用）
Public D(1000) As String
Public Lot(300, 10) As String

'ﾌｫﾙﾀﾞ名（板番号用）
Public Qua(300, 10) As String
Public ita3(300, 10) As String

'ﾌｧｲﾙ名（LOTINFO.csv,ITAINFO.csvﾒﾓﾘ用）
Public CSVfile As String
Public path As String
Public L1 As String
Public M1 As String
Public T1 As String
Public Y1 As String
Public Y2 As String
Public S1 As String
Public S2 As String
Public S3 As String
Public folderName(300) As String

'ｼｰﾄ名管理用
Public SheetsName As String

'ﾃﾞｰﾀ格納用
Public A0(120) As Single
Public B0(120) As Single
Public C0(120) As Single
Public I0(120) As Single
Public J0(120) As Single
Public K0(120) As Single
Public L0(120) As Single
Public M0(120) As Single
Public N0(120) As Single
Public O0(120) As Single
Public P0(120) As Single
Public Q0(120) As Single
Public R0(120) As Single
Public S0(120) As Single
Public T0(120) As Single
Public U0(120) As Single
Public maxE As Single
Public minE As Single
Public BaseDATA(1000) As Single
Public SabunDATA(1000)  As Single
Public Xnum(1000) As Single
Public Ynum(1000) As Single
Public HIZUMI(100, 100) As Single
Public HizumiHosei(100, 100) As Single
Public ITAATSU(20, 10) As Single
Public Com(5000, 10) As String
Public LT As Single
Public CT As Single
Public RT As Single
Public UP As Single
Public DW As Single
Public LU As Single
Public LD As Single
Public RU As Single
Public RD As Single
'現行歪算出用
Public LTmax As Single
Public CTmax As Single
Public RTmax As Single
Public UPmax As Single
Public DWmax As Single
Public LUmax As Single
Public LDmax As Single
Public RUmax As Single
Public RDmax As Single
Public LTmin As Single
Public CTmin As Single
Public RTmin As Single
Public UPmin As Single
Public DWmin As Single
Public LUmin As Single
Public LDmin As Single
Public RUmin As Single
Public RDmin As Single

'一般ｶｳﾝﾀ用
Public y As Integer
Public x As Integer
Public a As Integer
Public b As Integer
Public A1 As Integer
Public B1 As Integer
Public C1 As Integer
Public D1 As Integer
Public E1 As Integer
Public F1 As Integer
Public G1 As Integer
Public H1 As Integer
Public i1 As Integer
Public stDate As Integer
Public StLot As Integer
Public i As Integer
Public j As Integer
Public k As Integer
Public graf As String
Public Mj As Integer
Public Mk As Integer
Public Num As Integer
Public MaxRow As Integer
Public MaxCol As Integer
Public Findi As Integer
Public Findj As Integer
Public TargetX As Range
Public TargetY As Range
Public Xrange
Public Yrange
Public okFlag As Integer
Public X_axis(50)
Public Y_axis(50)
Public HABA(50) As Single
Public TAKE(50) As Single
Public HABAmax As Single
'表記     意味                型宣言文字  データ範囲 Byte数
'=====================================================================================================================================================
'Byte     バイト型                        0～255 1
'Boolean  ブール型                        TrueまたはFalse 2
'Integer  整数型              %           -32,768　～　32,767 2
'Long     長整数型            &           -2,147,483,648 ～ 2,147,483,647 4
'Currency 通貨型              @           -922,337,203,685,477.5808～　922,337,203,685,477.5807 8
'Single   単精度浮動小数点型  !           -3.402823E38～-1.401298E-45(負の値)1.401298E-45～3.402823E38(正の値) 4
'Double   倍精度浮動小数点型  #           -1.79769313486232E308～-4.94065645841247E-324(負の値)4.94065645841247E-324～1.79769313486232E308(正の値) 8
'Date     日付型                          西暦1900年1月1日～西暦9999年12月31日 8
'String   固定長文字列型      $           0～約64KB 1L+2L可変長文字列型  0～2GB 10+L
'Variant  バリアント型                    数値(Double)文字列(可変長文字列) 1622+L
'Object   オブジェクト型                  オブジェクトを参照する 4
'Decimal                                  10進   14
'=====================================================================================================================================================

Public TAKEmax As Single
Public OldHIZUMI(20)

'GOT設定値記憶用
Public SetGOT(10, 5) As Single

Public AC(1000)
Public BuffX(50)
Public BuffY(50)
Public Ain As Integer
Public Ans As String
Public Aout(1000) As String

'ファイル有無判定用
Public Flag1 As Integer 'ITAINFO
Public flag2 As Integer 'LOTINFO
Public flag3 As Integer 'JYOUBAN
Public flag4 As Integer 'ITAATSU
Public Flag5 As Integer 'FREESORI
'実行ボタン管理用
Public Flag6 As Integer '帳票単位

Public RYOIKI As String
Public RYOIKI_X As Range
Public RYOIKI_Y As Range
Public stData As Integer
Public endData As Integer
Public itaMai As Integer '板枚数記憶用
Public LOTINFO(1000) As String 'LOTINFO記憶用
Public LOTINFO2(1000, 1000) As String 'LOTINFO LIST記憶用
Public ITAINFO(1000, 1000) As String 'ITAINFO LIST記憶用
Public MMBuf(6) As Variant    'MIN,MAX値
Public ColBuf(6) As Variant  '列番号
Public RowBuf(6) As Variant  '行番号

'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'よく使う記述
'EndRow = Cells(Rows.Count, 1).End(xlUp).Row　’最終行判断
'Application.ScreenUpdating = false　’画面更新停止
'Application.StatusBar = ""　’ステータスバー
'Application.Calculation = xlCalculationManual
'Application.Calculation = xlCalculationAutomatic
'Sub Auto_Open()
'UserForm.Show vbModeless
'FileName = "\\NLMFANAGO02D\仕掛ﾃﾞｰﾀ\sikalot.txt"
'filetime = FileDateTime(Filename) 'ファイル更新日の取得

