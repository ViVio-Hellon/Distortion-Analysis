Attribute VB_Name = "AIM_引当転記"
Option Explicit
Option Base 1 '0配列じゃなくなる注意
Dim i As Long, t As Long
Dim Ar_i As Long
Dim Ar_i2 As Long
Dim ENOKIymdt As Date
Dim MyPass As String
Dim fileName As String
'[展開HIKI]
Public mySHHIK As String, mySHHIK2 As String
Public Const mydata3_j = 137
Public mydata3(1 To 20000, 1 To 137) As Variant
Public mydata3_i As Long
Public LabelHK(1 To 1, 1 To 300)
'[ﾗﾍﾞﾙHK]
Public Const CB_HKNO = 1                    '引当NO        1,10
Public Const CB_JUNO = CB_HKNO + 1          'ｵｰﾀﾞｰ番号     11,10
Public Const CB_LTNO = CB_JUNO + 1          'ﾛｯﾄ番号       21,10
Public Const CB_KNNO = CB_LTNO + 1          '検査番号      31,10
Public Const CB_CYNO = CB_KNNO + 1          '鋳造番号      41,10
Public Const CB_YOTOC = CB_CYNO + 1         '用途ｺｰﾄﾞ      152,8
Public Const CB_YOTONA = CB_YOTOC + 1       '用途名        321,20
Public Const CB_JUA = CB_YOTONA + 1         '受注材質      71,5
Public Const CB_JUB = CB_JUA + 1            '受注調質      76,6
Public Const CB_JUX = CB_JUB + 1            '受注板厚      82,8
Public Const CB_JUY = CB_JUX + 1            '受注板幅      90,8
Public Const CB_JUZ = CB_JUY + 1            '受注板丈      98,8
Public Const CB_JUM = CB_JUZ + 1            '受注枚数   353,7
Public Const CB_JUW = CB_JUM + 1            '受注重量   360,8
Public Const CB_ENOKI = CB_JUW + 1          '営業納期   380,6
'<引当指示>
Public Const CB_HIKKRAKBN = CB_ENOKI + 1    '引当倉入区分   646,1
Public Const CB_HIKSEQ = CB_HIKKRAKBN + 1   '引当SEQ        5276,1
Public Const CB_HIKTOTAL = CB_HIKSEQ + 1    '引当TOTAL      5277,1
Public Const CB_HIKKB = CB_HIKTOTAL + 1     '引当区分       3692,1
Public Const CB_HIKMW = CB_HIKKB + 1        '引当数量       3696,8
Public Const CB_HIKCY = CB_HIKMW + 1        '調整NO         3693,3
Public Const CB_HIKNP = CB_HIKCY + 1        '納入ｱﾛｰｱﾝｽ+    3704,8
Public Const CB_HIKNM = CB_HIKNP + 1        '納入ｱﾛｰｱﾝｽ-    3712,8
Public Const CB_HIKIYOKB = CB_HIKNM + 1 '余剰区分           6038,1
Public Const CB_HIKYO = CB_HIKIYOKB + 1        '余剰量         3720,8
Public Const CB_HIKAS = CB_HIKYO + 1        'ｱｽX            3691,1
Public Const CB_HIKKY = CB_HIKAS + 1        '強制           3690,1
Public Const CB_HIKJM = CB_HIKKY + 1        '実質引当枚数（計算）
Public Const CB_HIKJW = CB_HIKJM + 1        '実質引当重量（計算）
Public Const CB_HIKJTM = CB_HIKJW + 1       '実質引当TOTAL枚数（計算）
Public Const CB_HIKJTW = CB_HIKJTM + 1      '実質引当TOTAL重量（計算）
Public Const CB_JM = CB_HIKJTW + 1          '計算予定枚数
Public Const CB_JW = CB_JM + 1              '計算予定量
Public Const CB_NETHIKM = CB_JW + 1         '有効引当枚数
Public Const CB_NETHIKW = CB_NETHIKM + 1    '有効引当重量
Public Const CB_ACUMM = CB_NETHIKW + 1      '累積引当済枚数
Public Const CB_ACUMW = CB_ACUMM + 1        '累積引当済重量
Public Const CB_TANW = CB_ACUMW + 1         '単重  941,10
Public Const CB_HIKDEAD = CB_TANW + 1       '引当割れFLG
Public Const CB_BIKO1 = CB_HIKDEAD + 1      '備考1
Public Const CB_BIKO2 = CB_BIKO1 + 1        '備考2
Public Const CB_BIKO3 = CB_BIKO2 + 1        '備考3
Public Const CB_CTINYMDHMS = CB_BIKO3 + 1       '管理_引当ﾌｧｲﾙ登録日    6252,14
Public Const CB_CTAIYMDHMS = CB_CTINYMDHMS + 1  '管理_Aｲﾝﾌﾟｯﾄ           6266,14
Public Const CB_CTBIYMDHMS = CB_CTAIYMDHMS + 1  '管理_Bｲﾝﾌﾟｯﾄ           6280,14
Public Const CB_CTKRYMDHMS = CB_CTBIYMDHMS + 1  '管理_倉入日            6294,14
Public Const CB_CTSHYMDHMS = CB_CTKRYMDHMS + 1  '管理_出荷指示          6308,14
Public Const CB_CTSFKMDHMS = CB_CTSHYMDHMS + 1  '管理_振替加工          6322,14
Public Const CB_CTSOTMDHMS = CB_CTSFKMDHMS + 1  '管理_引当ﾌｧｲﾙ完了日    6364,14
Public Const CB_JRYM = CB_CTSOTMDHMS + 1           'A_良品枚数             3287,8
Public Const CB_JRYW = CB_JRYM + 1       'A_良品重量    3294,8
Public Const CB_MODM = CB_JRYW + 1       'A_製品戻枚数  3302,8
Public Const CB_MODW = CB_MODM + 1       'A_製品戻重量  3309,8
Public Const CB_NYUM = CB_MODW + 1       'A_入庫枚数    3317,8
Public Const CB_NYUW = CB_NYUM + 1       'A_入庫重量    3324.8
Public Const CB_NOHM = CB_NYUW + 1       'A_納品枚数    3332,8
Public Const CB_NOHW = CB_NOHM + 1       'A_納品重量    3339,8
Public Const CB_STRM = CB_NOHW + 1       'A_ｽﾄｱ枚数     3347,8
Public Const CB_STRW = CB_STRM + 1       'A_ｽﾄｱ重量     3354,8
Public Const CB_KFW = CB_STRW + 1        '総不良重量    3362,8
Public Const CB_LKRAM = CB_KFW + 1       'ﾛｯﾄ倉入枚数    5283,6
Public Const CB_LKRAW = CB_LKRAM + 1     'ﾛｯﾄ倉入重量    5290,8
Public Const CB_LTOUT = CB_LKRAW + 1     'ﾛｯﾄｱｳﾄｺｰﾄﾞ    3481,4
Public Const CB_HIKCD = CB_LTOUT + 1     '倉入ｺｰﾄﾞ       3685,2
Public Const CB_OKPNO = CB_HIKCD + 1     '第2仕掛旧梱包NO    6001,10
Public Const CB_OLTNO = CB_OKPNO + 1     '第2仕掛旧LOTNO     6010,10
Public Const CB_OKPW = CB_OLTNO + 1      '第2仕掛払出重量    6020,8
Public Const CB_EXCAS = CB_OKPW + 1      'ｹｰｽNO              6127,5
Public Const CB_EXSTA = CB_EXCAS + 1     'ｹｰｽNO開始   6132,3
Public Const CB_EXEND = CB_EXSTA + 1     'ｹｰｽNO終了   6135,3
Public Const CB_SHUKEI = CB_EXEND + 1    '倉入集計           6030,3
Public Const CB_HIKI2WT = CB_SHUKEI + 1  '引当2重量          6033,5
Public Const CB_LTA = CB_HIKI2WT + 1        '製造材質   584,5
Public Const CB_LTB = CB_LTA + 1        '製造調質   589,6
Public Const CB_LTX = CB_LTB + 1        '製造板厚   595,8
Public Const CB_LTY = CB_LTX + 1        '製造板幅   603,8
Public Const CB_LTZ = CB_LTY + 1        '製造板丈   611,8
Public Const CB_PRYOTO = CB_LTZ + 1     '製造用途ｺｰﾄﾞ   619,8
Public Const CB_SCRS = CB_PRYOTO + 1       '設計設備ｺｰｽ
Public Const CB_ALNO = CB_SCRS + 1       ' 総工程数      1151,2
Public Const CB_SJSBN = CB_ALNO + 1       '最終実績工程_設計設備名
Public Const CB_SJSBCW = CB_SJSBN + 1       '最終実績工程CW
Public Const CB_SJSBAW = CB_SJSBCW + 1       '最終実績工程AW
Public Const CB_SJSBymd = CB_SJSBAW + 1     '最終実績工程_実績作業年月日
Public Const CB_TW = CB_SJSBymd + 1         '投入量                 3165,8
Public Const CB_DEKIS = CB_TW + 1       '出来高枚数
Public Const CB_DEKIW = CB_DEKIS + 1      '出来高重量             3173,8
Public Const CB_RYOS = CB_DEKIW + 1       '検査良品予定枚数
Public Const CB_RYOW = CB_RYOS + 1       '検査良品予定重量       3189,8
Public Const CB_G1 = CB_RYOW + 1             '受注見通   386,1
Public Const CB_G2 = CB_G1 + 1              '納期符号   387,1
Public Const CB_K = CB_G2 + 1               '形状          106,2
Public Const CB_R = CB_K + 1                'ﾛｰﾙ           108,2
Public Const CB_K2 = CB_R + 1               '加工          110,2
Public Const CB_HYOM = CB_K2 + 1       '表面       650,1
Public Const CB_HYOMK = CB_HYOM + 1      '表面加工   653,2
Public Const CB_ODR = CB_HYOMK + 1        'ｵｰﾀﾞｰﾛｰﾙ   666,1
Public Const CB_USRNO = CB_ODR + 1        '貴注NO        112,16
Public Const CB_ODKBN = CB_USRNO + 1        'ｵｰﾀﾞｰ区分
Public Const CB_CHOFLG = CB_ODKBN + 1        '調整ﾌﾗｸﾞ
Public Const CB_KPNO1 = CB_CHOFLG + 1        '梱包NO1        3759,10
Public Const CB_KPM1 = CB_KPNO1 + 1         '梱包枚数1      3769,8
Public Const CB_KPW1 = CB_KPM1 + 1          '梱包重量1      3777,8
Public Const CB_KPCD1 = CB_KPW1 + 1         '梱包ｺｰﾄﾞ1      3785,6

Public Const CB_TOKUI = CB_KPCD1 + 1         '得意先
Public Const CB_NOUNYU = CB_TOKUI + 1         '納入先
Public Const CB_OKURI = CB_NOUNYU + 1         '送り先
Public Const CB_OKURIZYU = CB_OKURI + 1         '送り先住所

Public Const CB_VC = CB_OKURIZYU + 1         'VC
Public Const CB_kome = CB_VC + 1         'コメント
Public Const CB_kome2 = CB_kome + 1         'コメント
Public Const CB_kome3 = CB_kome2 + 1         'コメント

Public Const CB_kome4 = CB_kome3 + 1         'コメント
Public Const CB_kome5 = CB_kome4 + 1         'コメント
Public Const CB_kome6 = CB_kome5 + 1         'コメント

Public Const CB_rabeA = CB_kome6 + 1    '大A
Public Const CB_rabeB = CB_rabeA + 1        '大B
Public Const CB_rabeC = CB_rabeB + 1     '大C
Public Const CB_rabeD = CB_rabeC + 1    '大D

Public Const CB_rabe1 = CB_rabeD + 1     '小A
Public Const CB_rabe2 = CB_rabe1 + 1         '小B
Public Const CB_rabe3 = CB_rabe2 + 1      '小C
Public Const CB_rabe4 = CB_rabe3 + 1     '小D

Public Const CB_rabeme = CB_rabe4 + 1     '小D

Public Const CB_atu1 = CB_rabeme + 1         '
Public Const CB_atu2 = CB_atu1 + 1         '
Public Const CB_atu3 = CB_atu2 + 1         '
Public Const CB_atu4 = CB_atu3 + 1         '

Public Const CB_haba1 = CB_atu4 + 1         '
Public Const CB_haba2 = CB_haba1 + 1         '
Public Const CB_haba3 = CB_haba2 + 1         '
Public Const CB_haba4 = CB_haba3 + 1         '

Public Const CB_take1 = CB_haba4 + 1         '
Public Const CB_take2 = CB_take1 + 1         '
Public Const CB_take3 = CB_take2 + 1         '
Public Const CB_take4 = CB_take3 + 1         '

'＜設定＞
'[展開]
Public SJSBNO As Integer            '最終実績工程BOX番号　　Mid(mybuf, 9720, 2)
Public GSSBNO As Integer            '実績未使用BOX番号        Mid(mybuf, 9709, 2)
Public JJSBNO As Integer            '次々工程BOX番号      Mid(mybuf, 9718, 2)
Public GJSBW As Single              '実績未使用工程設計重量 (1228,9)
Public KNSBW As Single
Public SJSBW               '最終実績工程設計重量  (1228,9)
Public SJSBJW As Single             '最終実績工程実績重量 (1302,9)
Public GRYOW As Single              '良品予定計算重量
Public GRYOM As Single              '良品予定計算重量
Public SJSBJymdt             '最終実績工程作業日  （1334,9）
Public HTSBJymdt As Date            'HOT作業日  （1334,9）
Public PTSBJymdt As Date            '実績PIT作業日
Public P2SBJymdt As Date            '設計PIT作業日
Public SKURAymdt As Variant         '最終倉入
Public SHUYMD As Date               '修正年月日
Public DAymdt As Date               '受注年月日
Public ZNSBNO As Integer            '残工程数
Public ALSBNO As Integer            '総工程数
Public JCRS As String, ZCRS As String, SCRS As String, TNKCRS As String 'ｺｰｽ
Public HOTP As String
Public STBN As String               '設備名
Public STBJW As Integer
Public HIKJM As Long                '実質引当枚数（計算）
Public HIKJW As Long                '実質引当重量（計算）
Public HIKJTM As Long               '実質引当TOTAL枚数（計算）
Public HIKJTW As Long               '実質引当TOTAL重量（計算）
Public ACUMM As Long                '累積引当済枚数"
Public ACUMW As Long                '累積引当済重量"
Public NETHIKM As Long              '有効引当枚数"
Public NETHIKW As Long              '有効引当重量"
Public HIKDEAD As String            '引当目減りFLG
Public CTINYMDHMS As Date           '管理_Aｲﾝﾌﾟｯﾄ           6266,14
Public CTAIYMDHMS As Date           '管理_Aｲﾝﾌﾟｯﾄ           6266,14
Public CTBIYMDHMS As Date           '管理_Bｲﾝﾌﾟｯﾄ           6280,14
Public CTKRYMDHMS As Date           '管理_倉入日            6294,14
Public CTSHYMDHMS As Date           '管理_出荷指示          6308,14
Public CTSFKMDHMS As Date           '管理_振替加工          6322,14
Public CTSOTMDHMS As Date           '管理_引当ﾌｧｲﾙ完了日    6364,14

Public TOKUI As String           '得意先
Public NOUNYU As String           '納入先
Public OKURI As String           '送り先
Public OKURIZYU As String           '送り先住所

Public VC As String           'VC
Public kome As String           'コメント
Public kome2 As String
Public kome3 As String

Public kome4 As String           'コメント
Public kome5 As String
Public kome6 As String

Public rabeA As Long
Public rabeB As Long
Public rabeC As Long
Public rabeD As Long

Public rabe1 As Long
Public rabe2 As Long
Public rabe3 As Long
Public rabe4 As Long

Public rabeme As String

Public ATU1 As Single           '
Public ATU2 As Single
Public atu3 As Single
Public atu4 As Single

Public haba1 As Single           '
Public haba2 As Single
Public haba3 As Single
Public haba4 As Single

Public take1 As Single           '
Public take2 As Single
Public take3 As Single
Public take4 As Single

Private ws1 As Worksheet
Private Time1 As Date '時間計測用

Public Sub 引当表作成()
Application.ScreenUpdating = False
  S3_HIKILOT展開
Application.ScreenUpdating = True
End Sub

Public Sub S3_HIKILOT展開()
    Dim HIKISH As String: HIKISH = "引当"
    Dim WsName As String
    WsName = "引当一覧"
    '＜引当表作成＞

        Call AddWS(WsName) 'ﾜｰｸｼｰﾄを追加(初期化)
        Set ws1 = Sheets(WsName) '転記先シート名
'        MsgBox Sheets(WsName).CodeName
        With ws1.Cells
          '.ClearContents 'ﾃﾞｰﾀｸﾘｱ
          .Font.Size = 10
          .NumberFormatLocal = "@"
          .HorizontalAlignment = xlCenter
          .VerticalAlignment = xlCenter
        End With
    WsName = "引当一覧" '& DatePart("m", Date) & "月" & DatePart("ｄ", Date) & "日"
    Worksheets(WsName).Select
    S_LabelSet_HIKI


    '＜HIKILOT展開＞
    fileName = "sikahik.txt"
    SS_HIKITxt転記 MyPass, fileName
    SS_CheckHIKMW '---引当数量の確認---
    Range(Cells(2, 1), Cells(mydata3_i + 1, mydata3_j)).Value = mydata3
    Erase mydata3


    '<体裁>
    Cells(2, 5).Activate
'    S_AutoFillterSet
'    S_FleezeWindow
'    S_SortR1 CB_HIKSEQ, CB_CTINYMDHMS, CB_LTNO
'    S_SortR1 CB_JUY, CB_JUZ, CB_LTNO
'    S_SortR1 CB_JUA, CB_JUB, CB_JUX
    Range("A1").CurrentRegion.Select
'    My罫線
    Cells(1, 1).Select
    Range("A1").CurrentRegion.Font.Name = "メイリオ"
    Range("A1").CurrentRegion.ShrinkToFit = True
    ActiveWindow.Zoom = 85
    Sheets("引当一覧").Cells.EntireColumn.AutoFit
    Sheets("引当一覧").Visible = False
End Sub

'Sub SS_HIKITxt転記(MyPass As String, FileName As String)
'Application.ScreenUpdating = False
'    Dim mybuf As String
'    Dim i As Integer
'    Dim stDate As String
'    Dim FM As String
'    Time1 = Timer
'
'Application.Cursor = xlWait
'        stDate = Format$(Date, "yyyymmdd;@")
'        FM = "sikahik"
'    MyPass = "C:\Users\NLM\Desktop" '"\\Nlmfanago02d\仕掛ﾃﾞｰﾀ"
'    FileName = FM & stDate & ".txt"  '"\sikahik20170825.txt"
'    If ReadCheck(MyPass & "\" & FileName, 1) = False Then Exit Sub
'    Open MyPass & "\" & FileName For Input As #1
'    i = 0
'    Do Until EOF(1)
'        Line Input #1, mybuf
'        i = i + 1
'
'        'KEY
'        mydata3(i, CB_HKNO) = Trim(Mid(mybuf, 1, 10))           '引当NO        1,10
'        mydata3(i, CB_JUNO) = Trim(Mid(mybuf, 11, 10))    'ｵｰﾀﾞｰ番号     11,10
'        mydata3(i, CB_LTNO) = Trim(Mid(mybuf, 21, 10))          'ﾛｯﾄ番号       21,10
'        mydata3(i, CB_KNNO) = Trim(Mid(mybuf, 31, 10))          '検査番号      31,10
'        mydata3(i, CB_CYNO) = Trim(Mid(mybuf, 41, 10))          '鋳造番号      41,10
'        mydata3(i, CB_YOTOC) = Trim(Mid(mybuf, 152, 8))         '用途ｺｰﾄﾞ      152,8
'        mydata3(i, CB_YOTONA) = Trim(Mid(mybuf, 321, 20))       '用途名        321,20
'        mydata3(i, CB_JUA) = Trim(Mid(mybuf, 71, 5))            '受注材質      71,5
'        mydata3(i, CB_JUB) = Trim(Mid(mybuf, 76, 6))            '受注調質      76,6
'        mydata3(i, CB_JUX) = Trim(Mid(mybuf, 82, 8))            '受注板厚      82,8
'        mydata3(i, CB_JUY) = Trim(Mid(mybuf, 90, 8))            '受注板幅      90,8
'        mydata3(i, CB_JUZ) = Trim(Mid(mybuf, 98, 8))            '受注板丈      98,8
'        mydata3(i, CB_JUW) = Trim(Mid(mybuf, 353, 7))           '受注枚数   353,7
'        mydata3(i, CB_JUW) = Trim(Mid(mybuf, 360, 8))           '受注重量   360,8
'        '＠設計情報
'        mydata3(i, CB_LTA) = Trim(Mid(mybuf, 584, 5))   '製造材質   584,5
'        mydata3(i, CB_LTB) = Trim(Mid(mybuf, 589, 6))   '製造調質   589,6
'        mydata3(i, CB_LTX) = Mid(mybuf, 595, 8)         '製造板厚   595,8
'        mydata3(i, CB_LTY) = Mid(mybuf, 603, 8)         '製造板幅   603,8
'        mydata3(i, CB_LTZ) = Mid(mybuf, 611, 8)         '製造板丈   611,8
'        mydata3(i, CB_PRYOTO) = Trim(Mid(mybuf, 619, 8))    '製造用途ｺｰﾄﾞ   619,8
'        mydata3(i, CB_ALNO) = Mid(mybuf, 1151, 2)           '総工程数      1151,2
'        mydata3(i, CB_TANW) = Mid(mybuf, 941, 10)           '単重  941,10
'        mydata3(i, CB_TW) = Mid(mybuf, 3165, 8)          '投入量  3165,8
'        mydata3(i, CB_DEKIW) = Mid(mybuf, 3173, 8)          '出来高重量   3173,8
'        If mydata3(i, CB_TANW) > 0 Then
'            mydata3(i, CB_DEKIS) = Application.WorksheetFunction.Round _
'                        (mydata3(i, CB_DEKIW) / mydata3(i, CB_TANW), 0) '出来高枚数
'        End If
'        mydata3(i, CB_RYOW) = Mid(mybuf, 3189, 8)         '検査良品予定重量       3189,8
'        If mydata3(i, CB_TANW) > 0 Then
'        mydata3(i, CB_RYOS) = Application.WorksheetFunction.Round _
'                        (mydata3(i, CB_RYOW) / mydata3(i, CB_TANW), 0)
'        End If                                                 '検査良品予定枚数
'
'        ALSBNO = mydata3(i, CB_ALNO)
'        '＠設計ｺｰｽ
'        SCRS = ""
'        For t = ALSBNO To 1 Step -1
'        SCRS = LTrim(Trim(Mid(mybuf, 1153 + 79 * (t - 1), 4)) & " " & SCRS)
'        Next
'        mydata3(i, CB_SCRS) = SCRS
''         If mydata3(i, CB_LTNO) = "N5433L0" Then
''        MsgBox i
''        End If
'       '＠最終実績設備情報
'        STBN = ""
'        SJSBW = 0
'        For t = ALSBNO To 1 Step -1
'        STBJW = Mid(mybuf, 1201 + 79 * (t - 1), 8)      '最終実績工程AW
'            If STBJW > 0 Then
'             STBN = Mid(mybuf, 1153 + 79 * (t - 1), 4)  '最終実績工程_設計設備名
'             SJSBW = Mid(mybuf, 1185 + 79 * (t - 1), 8) '最終実績工程CW
'             SJSBJymdt = Mid(mybuf, 1217 + 79 * (t - 1), 2) & "/" & _
'                         Mid(mybuf, 1219 + 79 * (t - 1), 2) & "/" & _
'                         Mid(mybuf, 1221 + 79 * (t - 1), 2)
'             Exit For
'            End If
'        Next
'        mydata3(i, CB_SJSBN) = STBN
'        mydata3(i, CB_SJSBCW) = SJSBW
'        mydata3(i, CB_SJSBAW) = STBJW
'        mydata3(i, CB_SJSBymd) = SJSBJymdt
'        If SJSBW > 0 Then
'        mydata3(i, CB_JM) = Application.WorksheetFunction.Round _
'                        (mydata3(i, CB_RYOS) * STBJW / SJSBW, 0) '計算予定枚数"
'        mydata3(i, CB_JW) = Application.WorksheetFunction.Round _
'                        (mydata3(i, CB_RYOW) * STBJW / SJSBW, 0) '計算予定量"
'        End If
'        '＠営業納期
'        If Mid(mybuf, 380, 1) = 0 Then
'            mydata3(i, CB_ENOKI) = ""
'        Else
'            ENOKIymdt = Mid(mybuf, 380, 2) & "/" & _
'                      Mid(mybuf, 382, 2) & "/" & _
'                      Mid(mybuf, 384, 2)
'            mydata3(i, CB_ENOKI) = ENOKIymdt
'        End If
'        mydata3(i, CB_HIKKRAKBN) = Trim(Mid(mybuf, 646, 1)) '引当倉入区分   646,1
'        mydata3(i, CB_HIKSEQ) = Trim(Mid(mybuf, 5276, 1))   '引当SEQ        5276,1
'        mydata3(i, CB_HIKTOTAL) = Trim(Mid(mybuf, 577, 1))  '引当TOTAL      5277,1
'        '
'        '＠引当区分       3692,1
'        If Mid(mybuf, 3692, 1) = "F" Then
'            mydata3(i, CB_HIKKB) = "S指定"
'        ElseIf Mid(mybuf, 3692, 1) = "W" Then
'            mydata3(i, CB_HIKKB) = "W指定"
'        ElseIf Mid(mybuf, 3692, 1) = "T" Then
'            mydata3(i, CB_HIKKB) = "調整"
'        ElseIf Mid(mybuf, 3692, 1) = "A" Then
'            mydata3(i, CB_HIKKB) = "全量"
'        End If
'
'        mydata3(i, CB_HIKMW) = Format(Trim(Mid(mybuf, 3696, 8)), "0") '引当数量       3696,8
'        mydata3(i, CB_HIKCY) = Trim(Mid(mybuf, 3693, 3)) '調整NO         3693,3
'        mydata3(i, CB_HIKNP) = Trim(Mid(mybuf, 3704, 8)) '納入ｱﾛｰｱﾝｽ+    3704,8
'        mydata3(i, CB_HIKNM) = Trim(Mid(mybuf, 3712, 8)) '納入ｱﾛｰｱﾝｽ-    3712,8
'        mydata3(i, CB_HIKYO) = Trim(Mid(mybuf, 3720, 8)) '余剰量         3720,8
'        mydata3(i, CB_HIKAS) = Trim(Mid(mybuf, 3691, 1)) 'ｱｽX            3691,1
'        mydata3(i, CB_HIKKY) = Trim(Mid(mybuf, 3690, 1)) '強制           3690,1
'        mydata3(i, CB_HIKJM) = ""     '引当枚数（計算）
'        mydata3(i, CB_HIKJW) = ""     '引当重量（計算）"
'        mydata3(i, CB_HIKJTM) = ""  '引当TOTAL枚数（計算）"
'        mydata3(i, CB_HIKJTW) = "" '引当TOTAL重量（計算）"
'        mydata3(i, CB_ACUMM) = ""  '有効累積引当済枚数"
'        mydata3(i, CB_ACUMW) = ""  '有効累積引当済重量"
'        mydata3(i, CB_NETHIKM) = ""  '有効引当枚数"
'        mydata3(i, CB_NETHIKW) = ""  '有効引当重量"
'
'        If SJSBW > 0 Then
'        mydata3(i, CB_BIKO1) = STBJW / SJSBW * 100 '備考1
'        End If
'        mydata3(i, CB_BIKO2) = ""   '備考2
'        mydata3(i, CB_BIKO3) = ""   '備考3
'
'        '＠管理_引当ﾌｧｲﾙ登録日
'        If Mid(mybuf, 6253, 1) = 0 Then
'            mydata3(i, CB_CTINYMDHMS) = ""
'        Else
'            CTINYMDHMS = Mid(mybuf, 6253, 2) & "/" & _
'                      Mid(mybuf, 6255, 2) & "/" & _
'                      Mid(mybuf, 6257, 2)
'            mydata3(i, CB_CTINYMDHMS) = CTINYMDHMS
'        End If
'        '＠管理_Aｲﾝﾌﾟｯﾄ
'        If Mid(mybuf, 6267, 1) = 0 Then
'            mydata3(i, CB_CTAIYMDHMS) = ""
'        Else
'            CTAIYMDHMS = Mid(mybuf, 6267, 2) & "/" & _
'                      Mid(mybuf, 6269, 2) & "/" & _
'                      Mid(mybuf, 6271, 2)
'            mydata3(i, CB_CTAIYMDHMS) = CTAIYMDHMS
'        End If
'        '管理_Bｲﾝﾌﾟｯﾄ
'        If Mid(mybuf, 6281, 1) = 0 Then
'            mydata3(i, CB_CTBIYMDHMS) = ""
'        Else
'            CTBIYMDHMS = Mid(mybuf, 6281, 2) & "/" & _
'                      Mid(mybuf, 6283, 2) & "/" & _
'                      Mid(mybuf, 6285, 2)
'            mydata3(i, CB_CTBIYMDHMS) = CTBIYMDHMS
'        End If
'        '管理_倉入日
'        If Mid(mybuf, 6295, 1) = 0 Then
'            mydata3(i, CB_CTKRYMDHMS) = ""
'        Else
'            CTKRYMDHMS = Mid(mybuf, 6295, 2) & "/" & _
'                      Mid(mybuf, 6297, 2) & "/" & _
'                      Mid(mybuf, 6299, 2)
'            mydata3(i, CB_CTKRYMDHMS) = CTKRYMDHMS
'        End If
'        '管理_出荷指示
'        If Mid(mybuf, 6309, 1) = 0 Then
'            mydata3(i, CB_CTSHYMDHMS) = ""
'        Else
'            CTSHYMDHMS = Mid(mybuf, 6309, 2) & "/" & _
'                      Mid(mybuf, 6311, 2) & "/" & _
'                      Mid(mybuf, 6313, 2)
'            mydata3(i, CB_CTSHYMDHMS) = CTSHYMDHMS
'        End If
'        '管理_振替加工
'        If Mid(mybuf, 6323, 1) = 0 Then
'            mydata3(i, CB_CTSFKMDHMS) = ""
'        Else
'            CTSFKMDHMS = Mid(mybuf, 6323, 2) & "/" & _
'                      Mid(mybuf, 6325, 2) & "/" & _
'                      Mid(mybuf, 6327, 2)
'            mydata3(i, CB_CTSFKMDHMS) = CTSFKMDHMS
'        End If
'        '管理_引当ﾌｧｲﾙ完了日
'        If Mid(mybuf, 6365, 1) = 0 Then
'            mydata3(i, CB_CTSOTMDHMS) = ""
'        Else
'            CTSOTMDHMS = Mid(mybuf, 6365, 2) & "/" & _
'                      Mid(mybuf, 6367, 2) & "/" & _
'                      Mid(mybuf, 6369, 2)
'            mydata3(i, CB_CTSOTMDHMS) = CTSOTMDHMS
'        End If
'
'        mydata3(i, CB_JRYM) = Mid(mybuf, 3287, 8)   'A_良品枚数    3287,8
'        mydata3(i, CB_JRYW) = Mid(mybuf, 3294, 8)   'A_良品重量    3294,8
'        mydata3(i, CB_MODM) = Mid(mybuf, 3302, 8)   'A_製品戻枚数  3302,8
'        mydata3(i, CB_MODW) = Mid(mybuf, 3309, 8)   'A_製品戻重量  3309,8
'        mydata3(i, CB_NYUM) = Mid(mybuf, 3317, 8)   'A_入庫枚数    3317,8
'        mydata3(i, CB_NYUW) = Mid(mybuf, 3324, 8)   'A_入庫重量    3324.8
'        mydata3(i, CB_NOHM) = Mid(mybuf, 3332, 8)   'A_納品枚数    3332,8
'        mydata3(i, CB_NOHW) = Mid(mybuf, 3339, 8)   'A_納品重量    3339,8
'        mydata3(i, CB_STRM) = Mid(mybuf, 3347, 8)   'A_ｽﾄｱ枚数     3347,8
'        mydata3(i, CB_STRW) = Mid(mybuf, 3354, 8)   'A_ｽﾄｱ重量     3354,8
'        mydata3(i, CB_KFW) = Mid(mybuf, 3362, 8)    '総不良重量    3362,8
'        mydata3(i, CB_LKRAM) = Mid(mybuf, 5283, 6)  'ﾛｯﾄ倉入枚数    5283,6
'        mydata3(i, CB_LKRAW) = Mid(mybuf, 5290, 8)  'ﾛｯﾄ倉入重量    5290,8
'        mydata3(i, CB_LTOUT) = Mid(mybuf, 3481, 4)  'ﾛｯﾄｱｳﾄｺｰﾄﾞ    3481,4
'        mydata3(i, CB_HIKCD) = Mid(mybuf, 3685, 2)  '倉入ｺｰﾄﾞ       3685,2
'        mydata3(i, CB_OKPNO) = Mid(mybuf, 6001, 10) '第2仕掛旧梱包NO    6001,10
'        mydata3(i, CB_OLTNO) = Mid(mybuf, 6010, 10) '第2仕掛旧LOTNO     6010,10
'        mydata3(i, CB_OKPW) = Mid(mybuf, 6020, 8) '第2仕掛払出重量    6020,8
'        mydata3(i, CB_EXCAS) = Trim(Mid(mybuf, 6127, 5)) 'ｹｰｽNO              6127,5
'        mydata3(i, CB_EXSTA) = Mid(mybuf, 6132, 3) 'ｹｰｽNO開始   6132,3
'        mydata3(i, CB_EXEND) = Mid(mybuf, 6135, 3)    'ｹｰｽNO終了   6135,3
'        mydata3(i, CB_SHUKEI) = Mid(mybuf, 6030, 3)    '倉入集計           6030,3
'        mydata3(i, CB_HIKI2WT) = Mid(mybuf, 6033, 5)  '引当2重量          6033,5
'        mydata3(i, CB_HIKIYOKB) = Mid(mybuf, 6038, 1) '余剰区分           6038,1
'
'
'
'        mydata3(i, CB_G1) = Mid(mybuf, 386, 1)      '受注見通   386,1
'        mydata3(i, CB_G2) = Mid(mybuf, 387, 1)      '納期符号   387,1
'        mydata3(i, CB_K) = Mid(mybuf, 106, 2)       '形状          106,2
'        mydata3(i, CB_R) = Trim(Mid(mybuf, 108, 2)) 'ﾛｰﾙ           108,2
'        mydata3(i, CB_K2) = Mid(mybuf, 110, 2)      '加工          110,2
'        mydata3(i, CB_HYOM) = Mid(mybuf, 650, 1)    '表面       650,1
'        mydata3(i, CB_HYOMK) = Mid(mybuf, 653, 2)   '表面加工   653,2
'        mydata3(i, CB_ODR) = Mid(mybuf, 666, 1)     'ｵｰﾀﾞｰﾛｰﾙ   666,1
'
'
'
'        mydata3(i, CB_KPNO1) = Trim(Mid(mybuf, 3759, 10)) '梱包NO1        3759,10
'        mydata3(i, CB_KPM1) = Trim(Mid(mybuf, 3769, 8)) '梱包枚数1      3769,8
'        mydata3(i, CB_KPW1) = Trim(Mid(mybuf, 3777, 8)) '梱包重量1      3777,8
'        mydata3(i, CB_KPCD1) = Trim(Mid(mybuf, 3785, 6)) '梱包ｺｰﾄﾞ1      3785,6
'        mydata3(i, CB_USRNO) = Trim(Mid(mybuf, 112, 16)) '貴注NO        112,16
'
'        mydata3(i, CB_KPM1) = Trim(Mid(mybuf, 3769, 8)) '梱包枚数1      3769,8
'        mydata3(i, CB_KPW1) = Trim(Mid(mybuf, 3777, 8)) '梱包重量1      3777,8
'        mydata3(i, CB_KPCD1) = Trim(Mid(mybuf, 3785, 6)) '梱包ｺｰﾄﾞ1      3785,6
'        mydata3(i, CB_USRNO) = Trim(Mid(mybuf, 112, 16)) '貴注NO        112,16
'
'        mydata3(i, CB_TOKUI) = Trim(Mid(mybuf, 174, 30)) '得意
'        mydata3(i, CB_NOUNYU) = Trim(Mid(mybuf, 204, 30)) '納入
'        mydata3(i, CB_OKURI) = Trim(Mid(mybuf, 234, 30)) '送り
'        mydata3(i, CB_OKURIZYU) = Trim(Mid(mybuf, 264, 30)) '送り住所
'
'        mydata3(i, CB_VC) = Trim(Mid(mybuf, 401, 10)) 'VC
'        mydata3(i, CB_kome) = Trim(Mid(mybuf, 508, 11)) 'コメントA
'        mydata3(i, CB_kome2) = Trim(Mid(mybuf, 519, 11))
'        mydata3(i, CB_kome3) = Trim(Mid(mybuf, 530, 11))
'
'        mydata3(i, CB_kome4) = Trim(Mid(mybuf, 541, 11)) 'コメントB
'        mydata3(i, CB_kome5) = Trim(Mid(mybuf, 552, 11))
'        mydata3(i, CB_kome6) = Trim(Mid(mybuf, 563, 11))
'
'        mydata3(i, CB_rabeA) = Trim(Mid(mybuf, 5226, 3)) '大ラベル
'        mydata3(i, CB_rabeB) = Trim(Mid(mybuf, 5229, 3))
'        mydata3(i, CB_rabeC) = Trim(Mid(mybuf, 5232, 3))
'        mydata3(i, CB_rabeD) = Trim(Mid(mybuf, 5235, 3))
'
'        mydata3(i, CB_rabe1) = Trim(Mid(mybuf, 5238, 3)) '小ラベル
'        mydata3(i, CB_rabe2) = Trim(Mid(mybuf, 5241, 3))
'        mydata3(i, CB_rabe3) = Trim(Mid(mybuf, 5244, 3))
'        mydata3(i, CB_rabe4) = Trim(Mid(mybuf, 5247, 3))
'
'        mydata3(i, CB_rabeme) = Trim(Mid(mybuf, 5201, 24)) 'ラベルメッセージ
'
'        mydata3(i, CB_atu1) = Trim(Mid(mybuf, 846, 7)) '-  仕様書が逆だった修正2018.03.29
'        mydata3(i, CB_atu2) = Trim(Mid(mybuf, 839, 7)) '+
'        mydata3(i, CB_atu3) = Trim(Mid(mybuf, 860, 7)) '-
'        mydata3(i, CB_atu4) = Trim(Mid(mybuf, 853, 7)) '+
'
'        mydata3(i, CB_haba1) = Trim(Mid(mybuf, 886, 5)) '-
'        mydata3(i, CB_haba2) = Trim(Mid(mybuf, 881, 5)) '+
'        mydata3(i, CB_haba3) = Trim(Mid(mybuf, 896, 5)) '-
'        mydata3(i, CB_haba4) = Trim(Mid(mybuf, 891, 5)) '+
'
'        mydata3(i, CB_take1) = Trim(Mid(mybuf, 916, 5)) '-
'        mydata3(i, CB_take2) = Trim(Mid(mybuf, 911, 5)) '+
'        mydata3(i, CB_take3) = Trim(Mid(mybuf, 926, 5)) '-
'        mydata3(i, CB_take4) = Trim(Mid(mybuf, 921, 5)) '+
'
'        If mydata3(i, CB_CTAIYMDHMS) = "" Then
'        mydata3(i, CB_ODKBN) = "H_ord"
'        Else
'        mydata3(i, CB_ODKBN) = "Z_ord"
'        End If
'
'    Application.StatusBar = FileName & " 　" & i & "行　展開中"
'    Loop
'    mydata3_i = i
'    Close #1
'    Application.StatusBar = ""
'
'
'  ws1.Activate
'  ActiveWindow.ScrollRow = 1
'  ActiveWindow.ScrollColumn = 1
'  rows("2:2").Select
'  ActiveWindow.FreezePanes = True '固定
'  Application.Calculation = xlCalculationAutomatic
'
'  Application.Cursor = xlDefault
'
'    With ActiveWorkbook.Sheets("引当一覧").Tab
'        .Color = &H80FF&
'        .TintAndShade = 0
'    End With
''    Time1 = Timer - Time1
''    Set ws1 = Nothing  'ｵﾌﾞｼﾞｪｸﾄの解放
''    MsgBox "更新完了" & vbCrLf & "実行時間は" & Format(Time1, "0.0") & "秒 ", vbInformation
'End Sub

Public Sub SS_HIKITxt転記(MyPass As String, fileName As String)
' 画面更新を停止して処理速度向上
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Application.Cursor = xlWait

' 変数宣言をまとめて整理
Dim mybuf As String
Dim i As Integer
Dim t As Integer
Dim stDate As String
Dim FM As String
Dim Time1 As Single

' ループ処理用変数
Dim ALSBNO As Integer
Dim SCRS As String
Dim STBN As String, SJSBW As Double, STBJW As Double
Dim SJSBJymdt As String

' 日付処理用変数
Dim ENOKIymdt As String, CTINYMDHMS As String, CTAIYMDHMS As String
Dim CTBIYMDHMS As String, CTKRYMDHMS As String, CTSHYMDHMS As String
Dim CTSFKMDHMS As String, CTSOTMDHMS As String

Time1 = Timer

' ファイルパスとファイル名の設定
stDate = Format$(Date, "yyyymmdd")
FM = "sikahik"
MyPass = "C:\Users\NLM\Desktop"
fileName = FM & stDate & ".txt"

' ファイル存在チェック
If ReadCheck(MyPass & "\" & fileName, 1) = False Then Exit Sub

' ファイルを開いてデータ読み込み
Open MyPass & "\" & fileName For Input As #1
i = 0

Do Until EOF(1)
    Line Input #1, mybuf
    i = i + 1
    
    ' === 基本キー情報の取得 ===
    Call SetBasicKeyData(i, mybuf)
    
    ' === 受注情報の取得 ===
    Call SetOrderData(i, mybuf)
    
    ' === 設計情報の取得 ===
    Call SetDesignData(i, mybuf)
    
    ' === 実績設備情報の処理 ===
    Call ProcessEquipmentData(i, mybuf)
    
    ' === 営業納期の処理 ===
    Call ProcessDeliveryDate(i, mybuf)
    
    ' === 引当情報の処理 ===
    Call ProcessAllocationData(i, mybuf)
    
    ' === 管理日付情報の処理 ===
    Call ProcessManagementDates(i, mybuf)
    
    ' === 実績数量情報の取得 ===
    Call SetResultQuantityData(i, mybuf)
    
    ' === その他情報の取得 ===
    Call SetOtherData(i, mybuf)
    
    ' === 梱包・顧客情報の取得 ===
    Call SetPackingCustomerData(i, mybuf)
    
    ' === 寸法許容差情報の取得 ===
    Call SetToleranceData(i, mybuf)
    
    ' === 区分設定 ===
    Call SetCategoryData(i)
    
    ' 進捗表示
    Application.StatusBar = fileName & " 　" & i & "行　展開中"
Loop

mydata3_i = i
Close #1
Application.StatusBar = ""

' === 後処理 ===
Call FinalizeProcessing

Time1 = Timer - Time1
' MsgBox "更新完了" & vbCrLf & "実行時間は" & Format(Time1, "0.0") & "秒 ", vbInformation
End Sub

' === サブルーチン群 ===
' 基本キー情報設定
Private Sub SetBasicKeyData(i As Integer, mybuf As String)
    mydata3(i, CB_HKNO) = Trim(Mid(mybuf, 1, 10))      ' 引当NO
    mydata3(i, CB_JUNO) = Trim(Mid(mybuf, 11, 10))     ' オーダー番号
    mydata3(i, CB_LTNO) = Trim(Mid(mybuf, 21, 10))     ' ロット番号
    mydata3(i, CB_KNNO) = Trim(Mid(mybuf, 31, 10))     ' 検査番号
    mydata3(i, CB_CYNO) = Trim(Mid(mybuf, 41, 10))     ' 鋳造番号
End Sub

' 受注情報設定
Private Sub SetOrderData(i As Integer, mybuf As String)
    mydata3(i, CB_YOTOC) = Trim(Mid(mybuf, 152, 8))    ' 用途コード
    mydata3(i, CB_YOTONA) = Trim(Mid(mybuf, 321, 20))  ' 用途名
    mydata3(i, CB_JUA) = Trim(Mid(mybuf, 71, 5))       ' 受注材質
    mydata3(i, CB_JUB) = Trim(Mid(mybuf, 76, 6))       ' 受注調質
    mydata3(i, CB_JUX) = Trim(Mid(mybuf, 82, 8))       ' 受注板厚
    mydata3(i, CB_JUY) = Trim(Mid(mybuf, 90, 8))       ' 受注板幅
    mydata3(i, CB_JUZ) = Trim(Mid(mybuf, 98, 8))       ' 受注板丈
    mydata3(i, CB_JUW) = Trim(Mid(mybuf, 360, 8))      ' 受注重量（修正：最後の設定を採用）
End Sub

' 設計情報設定
Private Sub SetDesignData(i As Integer, mybuf As String)
    mydata3(i, CB_LTA) = Trim(Mid(mybuf, 584, 5))      ' 製造材質
    mydata3(i, CB_LTB) = Trim(Mid(mybuf, 589, 6))      ' 製造調質
    mydata3(i, CB_LTX) = Mid(mybuf, 595, 8)            ' 製造板厚
    mydata3(i, CB_LTY) = Mid(mybuf, 603, 8)            ' 製造板幅
    mydata3(i, CB_LTZ) = Mid(mybuf, 611, 8)            ' 製造板丈
    mydata3(i, CB_PRYOTO) = Trim(Mid(mybuf, 619, 8))   ' 製造用途コード
    mydata3(i, CB_ALNO) = Mid(mybuf, 1151, 2)          ' 総工程数
    mydata3(i, CB_TANW) = Mid(mybuf, 941, 10)          ' 単重
    mydata3(i, CB_TW) = Mid(mybuf, 3165, 8)            ' 投入量
    mydata3(i, CB_DEKIW) = Mid(mybuf, 3173, 8)         ' 出来高重量
    
    ' 出来高枚数計算
    If mydata3(i, CB_TANW) > 0 Then
        mydata3(i, CB_DEKIS) = Application.WorksheetFunction.Round _
                              (mydata3(i, CB_DEKIW) / mydata3(i, CB_TANW), 0)
    End If
    
    mydata3(i, CB_RYOW) = Mid(mybuf, 3189, 8)          ' 検査良品予定重量
    
    ' 検査良品予定枚数計算
    If mydata3(i, CB_TANW) > 0 Then
        mydata3(i, CB_RYOS) = Application.WorksheetFunction.Round _
                              (mydata3(i, CB_RYOW) / mydata3(i, CB_TANW), 0)
    End If
End Sub

' 実績設備情報処理
Private Sub ProcessEquipmentData(i As Integer, mybuf As String)
    Dim ALSBNO As Integer
    Dim SCRS As String
    Dim STBN As String, SJSBW As Double, STBJW As Double
    Dim SJSBJymdt As String
    Dim t As Integer
    
    ALSBNO = mydata3(i, CB_ALNO)
    
    ' 設計コース構築
    SCRS = ""
    For t = ALSBNO To 1 Step -1
        SCRS = LTrim(Trim(Mid(mybuf, 1153 + 79 * (t - 1), 4)) & " " & SCRS)
    Next t
    mydata3(i, CB_SCRS) = SCRS
    
    ' 最終実績設備情報取得
    STBN = ""
    SJSBW = 0
    For t = ALSBNO To 1 Step -1
        STBJW = Mid(mybuf, 1201 + 79 * (t - 1), 8)
        If STBJW > 0 Then
            STBN = Mid(mybuf, 1153 + 79 * (t - 1), 4)
            SJSBW = Mid(mybuf, 1185 + 79 * (t - 1), 8)
            SJSBJymdt = FormatDate(mybuf, 1217 + 79 * (t - 1))
            Exit For
        End If
    Next t
    
    mydata3(i, CB_SJSBN) = STBN
    mydata3(i, CB_SJSBCW) = SJSBW
    mydata3(i, CB_SJSBAW) = STBJW
    mydata3(i, CB_SJSBymd) = SJSBJymdt
    
    ' 計算予定量の算出
    If SJSBW > 0 Then
        mydata3(i, CB_JM) = Application.WorksheetFunction.Round _
                           (mydata3(i, CB_RYOS) * STBJW / SJSBW, 0)
        mydata3(i, CB_JW) = Application.WorksheetFunction.Round _
                           (mydata3(i, CB_RYOW) * STBJW / SJSBW, 0)
    End If
    
    ' 備考1計算
    If SJSBW > 0 Then
        mydata3(i, CB_BIKO1) = STBJW / SJSBW * 100
    End If
End Sub

' 営業納期処理
Private Sub ProcessDeliveryDate(i As Integer, mybuf As String)
    If Mid(mybuf, 380, 1) = "0" Then
        mydata3(i, CB_ENOKI) = ""
    Else
        mydata3(i, CB_ENOKI) = FormatDate(mybuf, 380)
    End If
End Sub

' 引当情報処理
Private Sub ProcessAllocationData(i As Integer, mybuf As String)
    mydata3(i, CB_HIKKRAKBN) = Trim(Mid(mybuf, 646, 1))    ' 引当倉入区分
    mydata3(i, CB_HIKSEQ) = Trim(Mid(mybuf, 5276, 1))      ' 引当SEQ
    mydata3(i, CB_HIKTOTAL) = Trim(Mid(mybuf, 577, 1))     ' 引当TOTAL
    
    ' 引当区分判定
    Select Case Mid(mybuf, 3692, 1)
        Case "F": mydata3(i, CB_HIKKB) = "S指定"
        Case "W": mydata3(i, CB_HIKKB) = "W指定"
        Case "T": mydata3(i, CB_HIKKB) = "調整"
        Case "A": mydata3(i, CB_HIKKB) = "全量"
        Case Else: mydata3(i, CB_HIKKB) = ""
    End Select
    
    mydata3(i, CB_HIKMW) = Format(Trim(Mid(mybuf, 3696, 8)), "0") ' 引当数量
    mydata3(i, CB_HIKCY) = Trim(Mid(mybuf, 3693, 3))              ' 調整NO
    mydata3(i, CB_HIKNP) = Trim(Mid(mybuf, 3704, 8))              ' 納入アローアンス+
    mydata3(i, CB_HIKNM) = Trim(Mid(mybuf, 3712, 8))              ' 納入アローアンス-
    mydata3(i, CB_HIKYO) = Trim(Mid(mybuf, 3720, 8))              ' 余剰量
    mydata3(i, CB_HIKAS) = Trim(Mid(mybuf, 3691, 1))              ' アスX
    mydata3(i, CB_HIKKY) = Trim(Mid(mybuf, 3690, 1))              ' 強制
    
    ' 計算項目初期化
    mydata3(i, CB_HIKJM) = ""
    mydata3(i, CB_HIKJW) = ""
    mydata3(i, CB_HIKJTM) = ""
    mydata3(i, CB_HIKJTW) = ""
    mydata3(i, CB_ACUMM) = ""
    mydata3(i, CB_ACUMW) = ""
    mydata3(i, CB_NETHIKM) = ""
    mydata3(i, CB_NETHIKW) = ""
    mydata3(i, CB_BIKO2) = ""
    mydata3(i, CB_BIKO3) = ""
End Sub

' 管理日付情報処理
Private Sub ProcessManagementDates(i As Integer, mybuf As String)
    mydata3(i, CB_CTINYMDHMS) = GetFormattedDate(mybuf, 6253)   ' 引当ファイル登録日
    mydata3(i, CB_CTAIYMDHMS) = GetFormattedDate(mybuf, 6267)   ' Aインプット
    mydata3(i, CB_CTBIYMDHMS) = GetFormattedDate(mybuf, 6281)   ' Bインプット
    mydata3(i, CB_CTKRYMDHMS) = GetFormattedDate(mybuf, 6295)   ' 倉入日
    mydata3(i, CB_CTSHYMDHMS) = GetFormattedDate(mybuf, 6309)   ' 出荷指示
    mydata3(i, CB_CTSFKMDHMS) = GetFormattedDate(mybuf, 6323)   ' 振替加工
    mydata3(i, CB_CTSOTMDHMS) = GetFormattedDate(mybuf, 6365)   ' 引当ファイル完了日
End Sub

' 実績数量情報設定
Private Sub SetResultQuantityData(i As Integer, mybuf As String)
    mydata3(i, CB_JRYM) = Mid(mybuf, 3287, 8)      ' A_良品枚数
    mydata3(i, CB_JRYW) = Mid(mybuf, 3294, 8)      ' A_良品重量
    mydata3(i, CB_MODM) = Mid(mybuf, 3302, 8)      ' A_製品戻枚数
    mydata3(i, CB_MODW) = Mid(mybuf, 3309, 8)      ' A_製品戻重量
    mydata3(i, CB_NYUM) = Mid(mybuf, 3317, 8)      ' A_入庫枚数
    mydata3(i, CB_NYUW) = Mid(mybuf, 3324, 8)      ' A_入庫重量
    mydata3(i, CB_NOHM) = Mid(mybuf, 3332, 8)      ' A_納品枚数
    mydata3(i, CB_NOHW) = Mid(mybuf, 3339, 8)      ' A_納品重量
    mydata3(i, CB_STRM) = Mid(mybuf, 3347, 8)      ' A_ストア枚数
    mydata3(i, CB_STRW) = Mid(mybuf, 3354, 8)      ' A_ストア重量
    mydata3(i, CB_KFW) = Mid(mybuf, 3362, 8)       ' 総不良重量
    mydata3(i, CB_LKRAM) = Mid(mybuf, 5283, 6)     ' ロット倉入枚数
    mydata3(i, CB_LKRAW) = Mid(mybuf, 5290, 8)     ' ロット倉入重量
    mydata3(i, CB_LTOUT) = Mid(mybuf, 3481, 4)     ' ロットアウトコード
    mydata3(i, CB_HIKCD) = Mid(mybuf, 3685, 2)     ' 倉入コード
End Sub

' その他情報設定
Private Sub SetOtherData(i As Integer, mybuf As String)
    mydata3(i, CB_OKPNO) = Mid(mybuf, 6001, 10)    ' 第2仕掛旧梱包NO
    mydata3(i, CB_OLTNO) = Mid(mybuf, 6010, 10)    ' 第2仕掛旧LOTNO
    mydata3(i, CB_OKPW) = Mid(mybuf, 6020, 8)      ' 第2仕掛払出重量
    mydata3(i, CB_EXCAS) = Trim(Mid(mybuf, 6127, 5))   ' ケースNO
    mydata3(i, CB_EXSTA) = Mid(mybuf, 6132, 3)     ' ケースNO開始
    mydata3(i, CB_EXEND) = Mid(mybuf, 6135, 3)     ' ケースNO終了
    mydata3(i, CB_SHUKEI) = Mid(mybuf, 6030, 3)    ' 倉入集計
    mydata3(i, CB_HIKI2WT) = Mid(mybuf, 6033, 5)   ' 引当2重量
    mydata3(i, CB_HIKIYOKB) = Mid(mybuf, 6038, 1)  ' 余剰区分
    
    ' 受注情報
    mydata3(i, CB_G1) = Mid(mybuf, 386, 1)         ' 受注見通
    mydata3(i, CB_G2) = Mid(mybuf, 387, 1)         ' 納期符号
    mydata3(i, CB_K) = Mid(mybuf, 106, 2)          ' 形状
    mydata3(i, CB_R) = Trim(Mid(mybuf, 108, 2))    ' ロール
    mydata3(i, CB_K2) = Mid(mybuf, 110, 2)         ' 加工
    mydata3(i, CB_HYOM) = Mid(mybuf, 650, 1)       ' 表面
    mydata3(i, CB_HYOMK) = Mid(mybuf, 653, 2)      ' 表面加工
    mydata3(i, CB_ODR) = Mid(mybuf, 666, 1)        ' オーダーロール
End Sub

' 梱包・顧客情報設定
Private Sub SetPackingCustomerData(i As Integer, mybuf As String)
    mydata3(i, CB_KPNO1) = Trim(Mid(mybuf, 3759, 10))  ' 梱包NO1
    mydata3(i, CB_KPM1) = Trim(Mid(mybuf, 3769, 8))    ' 梱包枚数1
    mydata3(i, CB_KPW1) = Trim(Mid(mybuf, 3777, 8))    ' 梱包重量1
    mydata3(i, CB_KPCD1) = Trim(Mid(mybuf, 3785, 6))   ' 梱包コード1
    mydata3(i, CB_USRNO) = Trim(Mid(mybuf, 112, 16))   ' 貴注NO
    
    mydata3(i, CB_TOKUI) = Trim(Mid(mybuf, 174, 30))   ' 得意
    mydata3(i, CB_NOUNYU) = Trim(Mid(mybuf, 204, 30))  ' 納入
    mydata3(i, CB_OKURI) = Trim(Mid(mybuf, 234, 30))   ' 送り
    mydata3(i, CB_OKURIZYU) = Trim(Mid(mybuf, 264, 30)) ' 送り住所
    
    mydata3(i, CB_VC) = Trim(Mid(mybuf, 401, 10))      ' VC
    
    ' コメント情報
    mydata3(i, CB_kome) = Trim(Mid(mybuf, 508, 11))    ' コメントA
    mydata3(i, CB_kome2) = Trim(Mid(mybuf, 519, 11))
    mydata3(i, CB_kome3) = Trim(Mid(mybuf, 530, 11))
    mydata3(i, CB_kome4) = Trim(Mid(mybuf, 541, 11))   ' コメントB
    mydata3(i, CB_kome5) = Trim(Mid(mybuf, 552, 11))
    mydata3(i, CB_kome6) = Trim(Mid(mybuf, 563, 11))
    
    ' ラベル情報
    mydata3(i, CB_rabeA) = Trim(Mid(mybuf, 5226, 3))   ' 大ラベル
    mydata3(i, CB_rabeB) = Trim(Mid(mybuf, 5229, 3))
    mydata3(i, CB_rabeC) = Trim(Mid(mybuf, 5232, 3))
    mydata3(i, CB_rabeD) = Trim(Mid(mybuf, 5235, 3))
    mydata3(i, CB_rabe1) = Trim(Mid(mybuf, 5238, 3))   ' 小ラベル
    mydata3(i, CB_rabe2) = Trim(Mid(mybuf, 5241, 3))
    mydata3(i, CB_rabe3) = Trim(Mid(mybuf, 5244, 3))
    mydata3(i, CB_rabe4) = Trim(Mid(mybuf, 5247, 3))
    mydata3(i, CB_rabeme) = Trim(Mid(mybuf, 5201, 24)) ' ラベルメッセージ
End Sub

' 寸法許容差情報設定
Private Sub SetToleranceData(i As Integer, mybuf As String)
    ' 厚み許容差（仕様書修正反映）
    mydata3(i, CB_atu1) = Trim(Mid(mybuf, 846, 7))     ' -
    mydata3(i, CB_atu2) = Trim(Mid(mybuf, 839, 7))     ' +
    mydata3(i, CB_atu3) = Trim(Mid(mybuf, 860, 7))     ' -
    mydata3(i, CB_atu4) = Trim(Mid(mybuf, 853, 7))     ' +
    
    ' 幅許容差
    mydata3(i, CB_haba1) = Trim(Mid(mybuf, 886, 5))    ' -
    mydata3(i, CB_haba2) = Trim(Mid(mybuf, 881, 5))    ' +
    mydata3(i, CB_haba3) = Trim(Mid(mybuf, 896, 5))    ' -
    mydata3(i, CB_haba4) = Trim(Mid(mybuf, 891, 5))    ' +
    
    ' 丈許容差
    mydata3(i, CB_take1) = Trim(Mid(mybuf, 916, 5))    ' -
    mydata3(i, CB_take2) = Trim(Mid(mybuf, 911, 5))    ' +
    mydata3(i, CB_take3) = Trim(Mid(mybuf, 926, 5))    ' -
    mydata3(i, CB_take4) = Trim(Mid(mybuf, 921, 5))    ' +
End Sub

' 区分設定
Private Sub SetCategoryData(i As Integer)
    If mydata3(i, CB_CTAIYMDHMS) = "" Then
        mydata3(i, CB_ODKBN) = "H_ord"
    Else
        mydata3(i, CB_ODKBN) = "Z_ord"
    End If
End Sub

' === ユーティリティ関数 ===

' 日付フォーマット関数
Private Function FormatDate(mybuf As String, startPos As Integer) As String
    FormatDate = Mid(mybuf, startPos, 2) & "/" & _
                 Mid(mybuf, startPos + 2, 2) & "/" & _
                 Mid(mybuf, startPos + 4, 2)
End Function

' 日付取得関数（空チェック付き）
Private Function GetFormattedDate(mybuf As String, startPos As Integer) As String
    If Mid(mybuf, startPos, 1) = "0" Then
        GetFormattedDate = ""
    Else
        GetFormattedDate = FormatDate(mybuf, startPos)
    End If
End Function

' 後処理
Private Sub FinalizeProcessing()
    On Error GoTo ErrorHandler
    
    ' ワークシート操作
    ws1.Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    rows("2:2").Select
    ActiveWindow.FreezePanes = True
    
    ' 計算とカーソルを元に戻す
    Application.Calculation = xlCalculationAutomatic
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    
    ' シートタブの色設定
    With ActiveWorkbook.Sheets("引当一覧").Tab
        .Color = &H80FF&
        .TintAndShade = 0
    End With
    
    Exit Sub
    
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    MsgBox "後処理でエラーが発生しました: " & Err.Description
End Sub


Sub SS_CheckHIKMW()
    For Ar_i = 1 To mydata3_i
    '<初期化>
    HIKJM = 0
    HIKJW = 0
    HIKJTM = 0
    HIKJTW = 0
    ACUMM = 0
    ACUMW = 0
    NETHIKM = 0
    NETHIKW = 0
    HIKDEAD = ""
'    Time1 = Timer
Application.ScreenUpdating = False
    '<複数引当かつ第2引当以降の処理>
    On Error GoTo ArrayFirst
    If mydata3(Ar_i, CB_LTNO) = mydata3(Ar_i - 1, CB_LTNO) Then
        Select Case mydata3(Ar_i, CB_HIKKB)
        Case Is = "S指定"
          HIKJM = mydata3(Ar_i, CB_HIKMW)
          HIKJW = mydata3(Ar_i, CB_HIKMW) * mydata3(Ar_i, CB_TANW)
        Case Is = "W指定"
          HIKJM = Application.WorksheetFunction.Round _
                        (mydata3(Ar_i, CB_HIKMW) / mydata3(Ar_i, CB_TANW), 0)
          HIKJW = HIKJM * mydata3(Ar_i, CB_TANW)
        Case Is = "全量"
          If mydata3(Ar_i, CB_RYOW) - mydata3(Ar_i - 1, CB_HIKJTW) < 0 Then
          HIKJM = 0
          HIKJW = 0
          Else
          HIKJM = mydata3(Ar_i, CB_RYOS) - mydata3(Ar_i - 1, CB_HIKJTM)
          HIKJW = mydata3(Ar_i, CB_RYOW) - mydata3(Ar_i - 1, CB_HIKJTW)
          End If
        Case Is = "調整"
          HIKJM = 0
          HIKJW = 0
        Case Else
        End Select
        '同一ﾛｯﾄの前引当に調整がある場合、調整ﾌﾗｸﾞをたてて計算ｷｬﾝｾﾙ
        Ar_i2 = 1
        Do While mydata3(Ar_i - (Ar_i2 - 1), CB_LTNO) = mydata3((Ar_i - Ar_i2), CB_LTNO)
         If mydata3((Ar_i - Ar_i2), CB_HIKKB) = "調整" Then
            HIKJM = 0
            HIKJW = 0
            mydata3(Ar_i, CB_CHOFLG) = "調整②"
            Exit Do
         End If
        Ar_i2 = Ar_i2 + 1
        Loop

          HIKJTM = HIKJM + mydata3(Ar_i - 1, CB_HIKJTM)
          HIKJTW = HIKJW + mydata3(Ar_i - 1, CB_HIKJTW)

         If mydata3(Ar_i, CB_JW) >= HIKJTW Then
          NETHIKM = HIKJM
          NETHIKW = HIKJW
         Else
          If mydata3(Ar_i, CB_JW) - mydata3(Ar_i - 1, CB_ACUMW) < 0 Then
          NETHIKM = 0
          NETHIKW = 0
          Else
          NETHIKM = mydata3(Ar_i, CB_JM) - mydata3(Ar_i - 1, CB_ACUMM)
          NETHIKW = mydata3(Ar_i, CB_JW) - mydata3(Ar_i - 1, CB_ACUMW)
          End If
          HIKDEAD = "Dec"
         End If
          ACUMM = NETHIKM + mydata3(Ar_i - 1, CB_ACUMM)
          ACUMW = NETHIKW + mydata3(Ar_i - 1, CB_ACUMW)

    '<複数引当-第1引当>/<単数引当>
    Else

ArrayFirst:           '一行目の場合
    Select Case mydata3(Ar_i, CB_HIKKB)
        Case Is = "S指定"
          HIKJM = mydata3(Ar_i, CB_HIKMW)
          HIKJW = mydata3(Ar_i, CB_HIKMW) * mydata3(Ar_i, CB_TANW)
        Case Is = "W指定"
          HIKJM = Application.WorksheetFunction.Round _
                        (mydata3(Ar_i, CB_HIKMW) / mydata3(Ar_i, CB_TANW), 0)
          HIKJW = HIKJM * mydata3(Ar_i, CB_TANW)
        Case Is = "全量"
          HIKJM = mydata3(Ar_i, CB_RYOS) '\
          HIKJW = mydata3(Ar_i, CB_RYOW) '\
        Case Is = "調整"
          HIKJM = 0
          HIKJW = 0
          mydata3(Ar_i, CB_CHOFLG) = "調整①"
        Case Else
        End Select

          HIKJTM = HIKJM
          HIKJTW = HIKJW
         If mydata3(Ar_i, CB_JW) >= HIKJW Then
          NETHIKM = HIKJM
          NETHIKW = HIKJW
         Else
          NETHIKM = mydata3(Ar_i, CB_JM)
          NETHIKW = mydata3(Ar_i, CB_JW)
          HIKDEAD = "Dec"
         End If
          ACUMM = NETHIKM
          ACUMW = NETHIKW
    End If

    mydata3(Ar_i, CB_HIKJM) = HIKJM
    mydata3(Ar_i, CB_HIKJW) = HIKJW
    mydata3(Ar_i, CB_HIKJTM) = HIKJTM
    mydata3(Ar_i, CB_HIKJTW) = HIKJTW
    mydata3(Ar_i, CB_ACUMM) = ACUMM
    mydata3(Ar_i, CB_ACUMW) = ACUMW
    mydata3(Ar_i, CB_NETHIKM) = NETHIKM
    mydata3(Ar_i, CB_NETHIKW) = NETHIKW
    mydata3(Ar_i, CB_HIKDEAD) = HIKDEAD
    Next

'    Time1 = Timer - Time1
'    Set ws1 = Nothing  'ｵﾌﾞｼﾞｪｸﾄの解放
'    MsgBox "更新が完了しました。" & vbCrLf & "実行時間は" & Format(Time1, "0.0") & "秒 ", vbInformation
End Sub


Sub S_LabelSet_HIKI()
'＜列ﾗﾍﾞﾙｾｯﾄ/列巾/列書式＞
LabelHK(1, CB_HKNO) = "引当NO"
 Cells(1, CB_HKNO).EntireColumn.ColumnWidth = 9
 Columns(CB_HKNO).NumberFormatLocal = "@"
LabelHK(1, CB_JUNO) = "ｵｰﾀﾞｰ番号"
 Cells(1, CB_JUNO).EntireColumn.ColumnWidth = 8
 Columns(CB_JUNO).NumberFormatLocal = "@"
LabelHK(1, CB_LTNO) = "LOT番号"
 Cells(1, CB_LTNO).EntireColumn.ColumnWidth = 8
LabelHK(1, CB_KNNO) = "検査番号"
 Cells(1, CB_KNNO).EntireColumn.ColumnWidth = 8
LabelHK(1, CB_CYNO) = "鋳造番号"
 Cells(1, CB_CYNO).EntireColumn.ColumnWidth = 8
 Columns(CB_CYNO).NumberFormatLocal = "@"
LabelHK(1, CB_YOTOC) = "用途コード"
 Cells(1, CB_YOTOC).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_YOTONA) = "用途名"
 Cells(1, CB_YOTONA).EntireColumn.ColumnWidth = 8
LabelHK(1, CB_JUA) = "ｵｰﾀﾞｰ材質"
 Cells(1, CB_JUA).EntireColumn.ColumnWidth = 4.5
 Columns(CB_JUA).NumberFormatLocal = "@"
LabelHK(1, CB_JUB) = "ｵｰﾀﾞｰ調質"
 Cells(1, CB_JUB).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_JUX) = "ｵｰﾀﾞｰ板厚"
 Cells(1, CB_JUX).EntireColumn.ColumnWidth = 6.5
 Columns(CB_JUX).NumberFormat = "0.000"
LabelHK(1, CB_JUY) = "ｵｰﾀﾞｰ板巾"
 Cells(1, CB_JUY).EntireColumn.ColumnWidth = 6.5
 Columns(CB_JUY).NumberFormat = "0.0"
LabelHK(1, CB_JUZ) = "ｵｰﾀﾞｰ板丈"
 Cells(1, CB_JUZ).EntireColumn.ColumnWidth = 6.5
 Columns(CB_JUZ).NumberFormat = "0.0"
LabelHK(1, CB_JUM) = "受注枚数"
 Cells(1, CB_JUM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_JUW) = "受注重量"
 Cells(1, CB_JUW).EntireColumn.ColumnWidth = 7.5
 Columns(CB_JUW).NumberFormat = "0"
LabelHK(1, CB_ENOKI) = "営業納期"
 Cells(1, CB_ENOKI).EntireColumn.ColumnWidth = 11
 Columns(CB_ENOKI).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_HIKKRAKBN) = "引倉区分"
 Columns(CB_HIKKRAKBN).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKSEQ) = "HSEQ"
 Columns(CB_HIKSEQ).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKTOTAL) = "HTOTAL"
 Columns(CB_HIKTOTAL).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKKB) = "引当区分"
 Cells(1, CB_HIKKB).EntireColumn.ColumnWidth = 5
LabelHK(1, CB_HIKMW) = "引当量"
 Cells(1, CB_HIKMW).EntireColumn.ColumnWidth = 5
LabelHK(1, CB_HIKCY) = "調整NO"
 Cells(1, CB_HIKCY).EntireColumn.ColumnWidth = 5
LabelHK(1, CB_HIKNP) = "納入ｱﾛｰｱﾝｽ+"
 Cells(1, CB_HIKNP).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKNM) = "納入ｱﾛｰｱﾝｽ-"
 Cells(1, CB_HIKNM).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKYO) = "余剰量"
 Cells(1, CB_HIKYO).EntireColumn.ColumnWidth = 5
LabelHK(1, CB_HIKAS) = "ASME"
 Cells(1, CB_HIKAS).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKKY) = "強制"
 Cells(1, CB_HIKKY).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_HIKJM) = "JHIKM"
 Cells(1, CB_HIKJM).EntireColumn.ColumnWidth = 5
 Columns(CB_HIKJM).NumberFormat = "0"
LabelHK(1, CB_HIKJW) = "JHIKW"
 Cells(1, CB_HIKJW).EntireColumn.ColumnWidth = 5
 Columns(CB_HIKJW).NumberFormat = "0"
LabelHK(1, CB_HIKJTM) = "JHIKSTTL"
 Cells(1, CB_HIKJTM).EntireColumn.ColumnWidth = 6
 Columns(CB_HIKJTM).NumberFormat = "0"
LabelHK(1, CB_HIKJTW) = "JHIKWTTL"
 Cells(1, CB_HIKJTW).EntireColumn.ColumnWidth = 6
 Columns(CB_HIKJTW).NumberFormat = "0"
LabelHK(1, CB_JM) = "目減計算予定S"
 Columns(CB_JM).EntireColumn.ColumnWidth = 5.5
 Columns(CB_JM).NumberFormat = "0"
LabelHK(1, CB_JW) = "目減計算予定W"
 Columns(CB_JW).EntireColumn.ColumnWidth = 5.5
 Columns(CB_JW).NumberFormat = "0"
LabelHK(1, CB_ACUMM) = "有効累引済S"
 Columns(CB_ACUMM).EntireColumn.ColumnWidth = 5.5
LabelHK(1, CB_ACUMW) = "有効累引済W"
 Columns(CB_ACUMW).EntireColumn.ColumnWidth = 5.5
LabelHK(1, CB_NETHIKM) = "実質引当S"
 Columns(CB_NETHIKM).EntireColumn.ColumnWidth = 5.5
LabelHK(1, CB_NETHIKW) = "実質引当W"
 Columns(CB_NETHIKW).EntireColumn.ColumnWidth = 5.5
LabelHK(1, CB_TANW) = "製品単重"
 Columns(CB_TANW).EntireColumn.ColumnWidth = 6
 Columns(CB_TANW).NumberFormat = "0.00"
LabelHK(1, CB_HIKDEAD) = "引当割れ"
 Columns(CB_HIKDEAD).EntireColumn.ColumnWidth = 3
LabelHK(1, CB_BIKO1) = "備考1"
 Columns(CB_BIKO1).EntireColumn.ColumnWidth = 3
 Columns(CB_BIKO1).NumberFormat = "0.0"
LabelHK(1, CB_BIKO2) = "備考2"
 Columns(CB_BIKO2).EntireColumn.ColumnWidth = 6
LabelHK(1, CB_BIKO3) = "備考3"
 Columns(CB_BIKO3).EntireColumn.ColumnWidth = 9
LabelHK(1, CB_CTINYMDHMS) = "H引当ﾌｧｲﾙ登録日" 'H管理引当ﾌｧｲﾙ登録日
 Cells(1, CB_CTINYMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTINYMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_CTAIYMDHMS) = "H管理Aｲﾝﾌﾟｯﾄ"
 Cells(1, CB_CTAIYMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTAIYMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_CTBIYMDHMS) = "H管理Bｲﾝﾌﾟｯﾄ"
 Cells(1, CB_CTBIYMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTBIYMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_CTKRYMDHMS) = "H管理倉入日"
 Cells(1, CB_CTKRYMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTKRYMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_CTSHYMDHMS) = "H管理出荷指示"
 Cells(1, CB_CTSHYMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTSHYMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_CTSFKMDHMS) = "H管理振替加工"
 Cells(1, CB_CTSFKMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTSFKMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_CTSOTMDHMS) = "H引当ﾌｧｲﾙ完了日"
 Cells(1, CB_CTSOTMDHMS).EntireColumn.ColumnWidth = 11
 Columns(CB_CTSOTMDHMS).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_JRYM) = "A_良品枚数"
 Columns(CB_JRYM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_JRYW) = "A_良品重量"
 Columns(CB_JRYW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_MODM) = "A_製品戻枚数"
 Columns(CB_MODM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_MODW) = "A_製品戻重量"
 Columns(CB_MODW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_NYUM) = "A_入庫枚数"
 Columns(CB_NYUM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_NYUW) = "A_入庫重量"
 Columns(CB_NYUW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_NOHM) = "A_納品枚数"
 Columns(CB_NOHM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_NOHW) = "A_納品重量"
 Columns(CB_NOHW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_STRM) = "A_ｽﾄｱ枚数"
 Columns(CB_STRM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_STRW) = "A_ｽﾄｱ重量"
 Columns(CB_STRW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_KFW) = "総不良重量"
 Columns(CB_KFW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_LKRAM) = "ﾛｯﾄ倉入枚数"
 Columns(CB_LKRAM).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_LKRAW) = "ﾛｯﾄ倉入重量"
 Columns(CB_LKRAW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_LTOUT) = "ﾛｯﾄｱｳﾄｺｰﾄﾞ"
 Columns(CB_LTOUT).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_HIKCD) = "倉入ｺｰﾄﾞ"
 Columns(CB_HIKCD).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_OKPNO) = "第2仕掛旧梱包NO"
 Columns(CB_OKPNO).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_OLTNO) = "第2仕掛旧LOTNO"
 Columns(CB_OLTNO).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_OKPW) = "第2仕掛払出重量"
 Columns(CB_OKPW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_EXCAS) = "ｹｰｽNO"
 Columns(CB_EXCAS).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_EXSTA) = "ｹｰｽ開始"
 Columns(CB_EXSTA).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_EXEND) = "ｹｰｽ終了"
 Columns(CB_EXEND).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_SHUKEI) = "倉入集計"
 Columns(CB_SHUKEI).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_HIKI2WT) = "引当2重量"
 Columns(CB_HIKI2WT).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_HIKIYOKB) = "余剰区分"
 Columns(CB_HIKIYOKB).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_LTA) = "製造材質"
 Columns(CB_LTA).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_LTB) = "製造調質"
 Columns(CB_LTB).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_LTX) = "製造板厚"
 Columns(CB_LTX).EntireColumn.ColumnWidth = 4
 Columns(CB_LTX).NumberFormat = "0.000"
LabelHK(1, CB_LTY) = "製造板幅"
 Columns(CB_LTY).EntireColumn.ColumnWidth = 6
 Columns(CB_LTY).NumberFormat = "0.0"
LabelHK(1, CB_LTZ) = "製造板丈"
 Columns(CB_LTZ).EntireColumn.ColumnWidth = 6
 Columns(CB_LTZ).NumberFormat = "0.0"
LabelHK(1, CB_PRYOTO) = "製造用途ｺｰﾄﾞ"
 Columns(CB_PRYOTO).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_ALNO) = "総工程数"
 Columns(CB_ALNO).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_SCRS) = "設計設備ｺｰｽ"
 Columns(CB_SCRS).EntireColumn.ColumnWidth = 26
LabelHK(1, CB_SJSBN) = "最終実績工程"
 Columns(CB_SJSBN).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_SJSBCW) = "最終実績CW"
 Columns(CB_SJSBCW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_SJSBAW) = "最終実績AW"
 Columns(CB_SJSBAW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_SJSBymd) = "最終実績作業日"
 Columns(CB_SJSBymd).EntireColumn.ColumnWidth = 11
 Columns(CB_SJSBymd).NumberFormat = "yyyy""/""mm""/""dd"
LabelHK(1, CB_TW) = "投入量"
 Columns(CB_TW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_DEKIS) = "出来高枚数"
 Columns(CB_DEKIS).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_DEKIW) = "出来高重量"
 Columns(CB_DEKIW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_RYOS) = "検査良品予定数"
 Columns(CB_RYOS).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_RYOW) = "検査良品予定量"
 Columns(CB_RYOW).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_G1) = "直倉"
 Cells(1, CB_G1).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_G2) = "納符"
 Cells(1, CB_G2).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_K) = "形状"
 Cells(1, CB_K).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_R) = "ODR"
 Cells(1, CB_R).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_K2) = "加工"
 Cells(1, CB_K2).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_HYOM) = "表面"
 Cells(1, CB_HYOM).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_HYOMK) = "表面加工"
 Cells(1, CB_HYOMK).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_ODR) = "ODR"
 Cells(1, CB_ODR).EntireColumn.ColumnWidth = 2
LabelHK(1, CB_ODKBN) = "OD区分"
 Cells(1, CB_ODKBN).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_CHOFLG) = "調整FLG"
 Cells(1, CB_CHOFLG).EntireColumn.ColumnWidth = 4
LabelHK(1, CB_KPNO1) = "梱包NO1"
 Cells(1, CB_KPNO1).EntireColumn.ColumnWidth = 10
LabelHK(1, CB_KPM1) = "梱包枚数1"
 Cells(1, CB_KPM1).EntireColumn.ColumnWidth = 6
LabelHK(1, CB_KPW1) = "梱包重量1"
 Cells(1, CB_KPW1).EntireColumn.ColumnWidth = 6
LabelHK(1, CB_KPCD1) = "梱包ｺｰﾄﾞ1"
 Cells(1, CB_KPCD1).EntireColumn.ColumnWidth = 8
LabelHK(1, CB_USRNO) = "貴注NO"

LabelHK(1, CB_TOKUI) = "得意先"
LabelHK(1, CB_NOUNYU) = "納入先"
LabelHK(1, CB_OKURI) = "送り先"
LabelHK(1, CB_OKURIZYU) = "送り先住所"

LabelHK(1, CB_VC) = "VC"
LabelHK(1, CB_kome) = "コメントA"
LabelHK(1, CB_kome2) = ""
LabelHK(1, CB_kome3) = ""

LabelHK(1, CB_kome4) = "コメントB"
LabelHK(1, CB_kome5) = ""
LabelHK(1, CB_kome6) = ""

LabelHK(1, CB_rabeA) = "大ラベルA"
LabelHK(1, CB_rabeB) = "大ラベルB"
LabelHK(1, CB_rabeC) = "大ラベルC"
LabelHK(1, CB_rabeD) = "大ラベルD"

LabelHK(1, CB_rabe1) = "小ラベルa"
LabelHK(1, CB_rabe2) = "小ラベルb"
LabelHK(1, CB_rabe3) = "小ラベルc"
LabelHK(1, CB_rabe4) = "小ラベルd"

LabelHK(1, CB_rabeme) = "ラベル" & Chr(10) & "メッセージ"

LabelHK(1, CB_atu1) = "オ－ダ－厚公差-"
LabelHK(1, CB_atu2) = "オ－ダ－厚公差+"
LabelHK(1, CB_atu3) = "製造厚公差-"
LabelHK(1, CB_atu4) = "製造厚公差+"

LabelHK(1, CB_haba1) = "オ－ダ－巾公差-"
LabelHK(1, CB_haba2) = "オ－ダ－巾公差+"
LabelHK(1, CB_haba3) = "製造巾公差-"
LabelHK(1, CB_haba4) = "製造巾公差+"

LabelHK(1, CB_take1) = "オ－ダ－丈公差-"
LabelHK(1, CB_take2) = "オ－ダ－丈公差+"
LabelHK(1, CB_take3) = "製造丈公差-"
LabelHK(1, CB_take4) = "製造丈公差+"

 Cells(1, CB_USRNO).EntireColumn.ColumnWidth = 14
 Columns(CB_USRNO).NumberFormatLocal = "@"
Range(Cells(1, 1), Cells(1, mydata3_j)) = LabelHK
Erase LabelHK

Dim LastCol As String
Dim a As Long
LastCol = Sheets("引当一覧").Cells(1, Columns.count).End(xlToLeft).Column
For a = 1 To LastCol
Sheets("引当一覧").Cells(1, a).Interior.Color = RGB(200, 200, 242)
Next a
End Sub

Sub S_LabelFont_HK()
'＜行頭の書式設定＞
Range(Cells(1, CB_HKNO), Cells(1, mydata3_j)).Interior.Color = RGB(242, 242, 242)     '1行目全項目
Range(Cells(1, CB_HKNO), Cells(1, CB_HKNO)).Interior.Color = RGB(51, 51, 153)
Range(Cells(1, CB_HKNO), Cells(1, CB_HKNO)).Font.Color = RGB(242, 242, 242)
Range(Cells(1, CB_HIKSEQ), Cells(1, CB_HIKJTW)).Font.Color = RGB(0, 0, 255)
Range(Cells(1, 1), Cells(1, mydata3_j)).NumberFormatLocal = "@"

End Sub
''指定の名前のワークシートを追加
Public Sub AddWS(ByRef WsName As String)
Application.DisplayAlerts = False
Dim ws As Worksheet 'ﾜｰｸｼｰﾄ
For Each ws In Worksheets
  If ws.Name = WsName Then
    Worksheets(WsName).Delete
    Exit For
  End If
Next ws
Worksheets.Add(After:=Worksheets(Worksheets.count)).Name = WsName '右端に追加
Set ws = Nothing 'ｵﾌﾞｼﾞｪｸﾄの解放
Application.DisplayAlerts = True
End Sub

Public Sub シートコピー()
If WsCheck("貼り付け用") Then
  Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("貼り付け用")
  ws.Visible = True
    
  Call AddWS("表題")
    
  ws.Activate
  ws.Cells.Copy
  ThisWorkbook.Sheets("表題").Paste
  With ActiveWorkbook.Sheets("表題").Tab
    .Color = 65535
    .TintAndShade = 0
  End With
  ws.Visible = False
  Application.CutCopyMode = False
Else
  MsgBox "指定シートがありません"
End If
End Sub

Public Sub オーダー毎VC()
' シート変数を1行で定義
Dim ws公差外 As Worksheet:       Set ws公差外 = ThisWorkbook.Sheets("公差外")
Dim ws引当一覧 As Worksheet:     Set ws引当一覧 = ThisWorkbook.Sheets("引当一覧")
Dim wsオーダー一覧 As Worksheet: Set wsオーダー一覧 = ThisWorkbook.Sheets("オーダー一覧")

Dim k As Long: k = ws引当一覧.Cells(ws引当一覧.rows.count, 3).End(xlUp).row ' 最終行取得（引当一覧）
Dim z As Long: z = wsオーダー一覧.Cells(wsオーダー一覧.rows.count, 1).End(xlUp).row ' 最終行取得（オーダー一覧
Dim i As Long, e As Long

' 公差外シート初期化（DH～DJ）
ws公差外.Range("DH1:DJ100").Clear

' 高精度のオーダーNO取得
For e = 2 To k
  If ws公差外.Cells(1, 100) = ws引当一覧.Cells(e, 3) Then
      ws公差外.Cells(1, 112) = ws引当一覧.Cells(e, 2)
  End If
Next e

' 中精度のオーダーNO取得
For e = 2 To k
  If ws公差外.Cells(1, 101) = ws引当一覧.Cells(e, 3) Then
      ws公差外.Cells(2, 112) = ws引当一覧.Cells(e, 2)
  End If
Next e

' 高精度のVC取得
For i = 2 To z
  If ws公差外.Cells(1, 112) = wsオーダー一覧.Cells(i, 1) Then
      ws公差外.Cells(1, 113) = wsオーダー一覧.Cells(i, 9)
      ws公差外.Cells(1, 114) = wsオーダー一覧.Cells(i, 10)
  End If
Next i

' 中精度のVC取得
For i = 2 To z
  If ws公差外.Cells(2, 112) = wsオーダー一覧.Cells(i, 1) Then
      ws公差外.Cells(2, 113) = wsオーダー一覧.Cells(i, 9)
      ws公差外.Cells(2, 114) = wsオーダー一覧.Cells(i, 10)
  End If
Next i
End Sub

Public Sub ロット検索()
' ワークシート変数の宣言と設定を一行で
Dim ws帳票 As Worksheet: Set ws帳票 = ThisWorkbook.Sheets("帳票")
Dim ws引当一覧 As Worksheet: Set ws引当一覧 = ThisWorkbook.Sheets("引当一覧")
Dim ws公差外 As Worksheet: Set ws公差外 = ThisWorkbook.Sheets("公差外")
' 最終行の取得
Dim k As Long: k = ws引当一覧.Cells(ws引当一覧.rows.count, 3).End(xlUp).row
Dim l As Long: l = ws帳票.Cells(ws帳票.rows.count, 28).End(xlUp).row
Dim a As Long, b As Long, c As Long, D As Long, e As Long, f As Long
Dim i As Long

' 公差外シートを初期化
With ws公差外
  .Range("CV1:DG100").Clear
  .Range("DL1:DP100").Clear
  .Range("DU1:DY100").Clear
End With

Dim Lflag As Boolean: Lflag = False
' 同じロットを探す
For i = 2 To l
  Select Case ws帳票.Cells(i, 28)
      Case "高精度", "製品", "判定待ち"
          ws公差外.Cells(1, 100) = ws帳票.Cells(i, 4)
          Lflag = False
      Case "中精度"
          ws公差外.Cells(1, 101) = ws帳票.Cells(i, 4)
          Lflag = True
  End Select
Next i
Dim TlotNo As String: TlotNo = Mid(ws公差外.Cells(1, 101), 1, 6)
If Lflag Then ws公差外.Cells(1, 100) = TlotNo & "1" 'すべて中精度

' 調整NO・オーダーNO 書き写し
For i = 2 To k
  If ws公差外.Cells(1, 100) = ws引当一覧.Cells(i, 3) Then
      c = c + 1
      ws公差外.Cells(3, 106 + c) = ws引当一覧.Cells(i, 2)
      ws公差外.Cells(1, 106 + c) = ws引当一覧.Cells(i, 21)
      If ws公差外.Cells(1, 106 + c) = "000" Then ws公差外.Cells(1, 106 + c) = ""
  ElseIf ws公差外.Cells(1, 101) = ws引当一覧.Cells(i, 3) Then
      D = D + 1
      ws公差外.Cells(2, 106 + D) = ws引当一覧.Cells(i, 21)
      If ws公差外.Cells(2, 106 + D) = "000" Then ws公差外.Cells(2, 106 + D) = ""
  End If
Next i

' 得意先・納入先 書き写し
For i = 2 To k
  If ws公差外.Cells(1, 100) = ws引当一覧.Cells(i, 3) Then
      e = e + 1
      ws公差外.Cells(1, 115 + e) = ws引当一覧.Cells(i, 105)
      ws公差外.Cells(1, 124 + e) = ws引当一覧.Cells(i, 106)
  ElseIf ws公差外.Cells(1, 101) = ws引当一覧.Cells(i, 3) Then
      f = f + 1
      ws公差外.Cells(2, 115 + f) = ws引当一覧.Cells(i, 105)
      ws公差外.Cells(2, 124 + f) = ws引当一覧.Cells(i, 106)
  End If
Next i

' 各種情報の書き写し（高精度）
For a = 2 To k
  If ws公差外.Cells(1, 100) = ws引当一覧.Cells(a, 3) Then
      With ws公差外
          .Cells(1, 102) = ws引当一覧.Cells(a, 3)
          .Cells(1, 103) = ws引当一覧.Cells(a, 4)
          .Cells(1, 104) = ws引当一覧.Cells(a, 107)
          .Cells(1, 105) = ws引当一覧.Cells(a, 109)
          .Cells(1, 106) = Format$(ws引当一覧.Cells(a, 75), "0.0") & "×" & _
                           Format$(ws引当一覧.Cells(a, 76), "0") & "×" & _
                           Format$(ws引当一覧.Cells(a, 77), "0")
      End With
  End If
Next a

' 各種情報の書き写し（中精度）
For b = 2 To k
  If ws公差外.Cells(1, 101) = ws引当一覧.Cells(b, 3) Then
      With ws公差外
          .Cells(2, 102) = ws引当一覧.Cells(b, 3)
          .Cells(2, 103) = ws引当一覧.Cells(b, 4)
          .Cells(2, 104) = ws引当一覧.Cells(b, 107)
          .Cells(2, 105) = ws引当一覧.Cells(b, 109)
          .Cells(2, 106) = Format$(ws引当一覧.Cells(b, 75), "0.0") & "×" & _
                           Format$(ws引当一覧.Cells(b, 76), "0") & "×" & _
                           Format$(ws引当一覧.Cells(b, 77), "0")
      End With
  End If
Next b
End Sub

Public Sub 表題書き写し()
' ワークシート参照の簡略化
Dim ws公差外 As Worksheet:   Set ws公差外 = ThisWorkbook.Sheets("公差外")
Dim ws表題 As Worksheet:     Set ws表題 = ThisWorkbook.Sheets("表題")
Dim ws帳票 As Worksheet:     Set ws帳票 = ThisWorkbook.Sheets("帳票")

' フラグ変数の初期化
Dim is輸出 As Boolean, is二方向パレット As Boolean
Dim is中精度輸出 As Boolean, is中精度二方向 As Boolean
Dim FormAtu As Single:         FormAtu = Val(ws帳票.Cells(2, 9))
Dim is強化パレット As Boolean: is強化パレット = (FormAtu <= 13#)

' 高精度処理
Call Process高精度(ws公差外, ws表題, is輸出, is二方向パレット)

' 中精度処理
Call Process中精度(ws公差外, ws表題, is中精度輸出, is中精度二方向, is強化パレット)

' 中精度側にLotNoがない場合の処理
Call ProcessLotNo補完(ws表題)

Application.PrintCommunication = True
ws表題.PageSetup.PrintArea = "$A$1:$B$6"
Application.PrintCommunication = False
With ws表題.PageSetup
    .LeftMargin = Application.InchesToPoints(0)
    .RightMargin = Application.InchesToPoints(0)
    .TopMargin = Application.InchesToPoints(0)
    .BottomMargin = Application.InchesToPoints(0)
    .HeaderMargin = Application.InchesToPoints(0)
    .FooterMargin = Application.InchesToPoints(0)
    .orientation = xlLandscape
    .PaperSize = xlPaperA4
    .FitToPagesWide = 1
    .FitToPagesTall = 1
End With
Application.PrintCommunication = True
ws表題.Activate
ActiveWindow.Zoom = 70
End Sub

' 高精度処理用サブルーチン
Private Sub Process高精度(ws公差外 As Worksheet, ws表題 As Worksheet, ByRef is輸出 As Boolean, ByRef is二方向パレット As Boolean)

' その他情報設定
ws表題.Cells(4, 1) = ws公差外.Cells(1, 106) ' サイズ
ws表題.Cells(4, 1).Font.Size = 42
ws表題.Cells(6, 1) = ws公差外.Cells(1, 102) ' ロットNO

' 輸出・二方向パレットフラグ設定
is輸出 = CheckExportFlag(ws公差外, 1, 125, 129)
is二方向パレット = CheckTwoWayPalletFlag(ws公差外, 1, 116, 120)

' 調整情報設定
Call SetAdjustmentInfo(ws公差外, ws表題, 2, 5, is輸出, is二方向パレット, False, True) ' 高精度用

' VC設定処理 最後に実行
Call SetVCInfo(ws公差外, ws表題, 1, 1) ' 高精度（行1、列1）
End Sub

' 中精度処理用サブルーチン
Private Sub Process中精度(ws公差外 As Worksheet, ws表題 As Worksheet, ByRef is中精度輸出 As Boolean, ByRef is中精度二方向 As Boolean, is強化パレット As Boolean)

' その他情報設定
ws表題.Cells(4, 2) = ws公差外.Cells(2, 106) ' サイズ
ws表題.Cells(4, 2).Font.Size = 42
ws表題.Cells(6, 2) = ws公差外.Cells(2, 102) ' ロットNO

' 輸出フラグ設定
is中精度輸出 = CheckExportFlag(ws公差外, 2, 125, 129)
is中精度二方向 = CheckTwoWayPalletFlag(ws公差外, 2, 116, 120)

' 調整情報設定
Call SetAdjustmentInfo(ws公差外, ws表題, 1, 5, is中精度輸出, is中精度二方向, is強化パレット, False)  ' 中精度用

' VC設定処理　最後に実行
Call SetVCInfo(ws公差外, ws表題, 2, 2) ' 中精度（行2、列2）
End Sub

' VC情報設定用サブルーチン
Private Sub SetVCInfo(ws公差外 As Worksheet, ws表題 As Worksheet, dataRow As Integer, targetCol As Integer)
Dim vcA As String: vcA = ws公差外.Cells(dataRow, 113)
Dim vcB As String: vcB = ws公差外.Cells(dataRow, 114)

If vcA = vcB And vcA <> "" Then
    ' 同じVC
    ws表題.Cells(2, targetCol) = vcA
    ws表題.Cells(3, targetCol) = "WVC"
ElseIf vcA <> "" And vcB = "" Then
    ' A面のみ
    ws表題.Cells(2, targetCol) = "A面" & vcA
ElseIf vcA = "" And vcB <> "" Then
    ' B面のみ
    ws表題.Cells(2, targetCol) = "B面" & vcB
ElseIf vcA <> "" And vcB <> "" Then
    ' AB異なるVC
    ws表題.Cells(2, targetCol) = "A面" & vcA & Chr(10) & "B面" & vcB
    ws表題.Cells(2, targetCol).Font.Size = 43
Else
    If ws表題.Cells(1, 2).Value <> "引当前  AIM済" Then
      ' VCなし - K印追加
      Call AddKMark(ws表題, 110 + (targetCol - 1) * 422.5, 11.25 + (targetCol - 1) * 41.25)
    End If
End If
End Sub

' K印追加用サブルーチン
Private Sub AddKMark(ws As Worksheet, leftPos As Single, topPos As Single)
If UserForm3.疑似引当 = False Then
  With ws.Shapes.AddShape(msoShapeOval, leftPos, topPos, 228.75, 223.75)
      .TextFrame2.VerticalAnchor = msoAnchorMiddle
      .TextFrame2.TextRange.Characters.text = "K"
      .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
      .Fill.Visible = msoFalse
      .Line.Visible = msoTrue
      .Line.Weight = 2.5
      With .TextFrame2.TextRange.Font
          .Size = 150
          .Fill.ForeColor.RGB = RGB(0, 0, 0)
      End With
  End With
End If
End Sub

' 輸出フラグチェック用関数
Private Function CheckExportFlag(ws As Worksheet, dataRow As Integer, startCol As Integer, endCol As Integer) As Boolean
Dim exportCountries As Variant
exportCountries = Array("NST MALAYSIA", "ﾏﾚ-ｼｱ", "K.T.N. CO. LTD", "ﾀｲﾜﾝ", "KIZAN CHUANFU", "KOREA", "ﾁﾕｳｺﾞｸ")
'Option Base 1　になっていた注意
For i = startCol To endCol
    For j = 1 To UBound(exportCountries)
        If ws.Cells(dataRow, i) = exportCountries(j) Then
            CheckExportFlag = True
            Exit Function
        End If
    Next j
Next i
End Function

' 二方向パレットフラグチェック用関数
Private Function CheckTwoWayPalletFlag(ws As Worksheet, dataRow As Integer, startCol As Integer, endCol As Integer) As Boolean
Dim twoWayCompanies As Variant
twoWayCompanies = Array("ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ", "ﾆﾂﾃﾂﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ")
'Option Base 1　になっていた注意
For i = startCol To endCol
    For j = 1 To UBound(twoWayCompanies)
        If ws.Cells(dataRow, i) = twoWayCompanies(j) Then
            CheckTwoWayPalletFlag = True
            Exit Function
        End If
    Next j
Next i
End Function

' 調整情報設定用サブルーチン
Private Sub SetAdjustmentInfo(ws公差外 As Worksheet, ws表題 As Worksheet, dataRow As Integer, targetRow As Integer, _
                        is輸出 As Boolean, is二方向パレット As Boolean, is強化パレット As Boolean, 高中 As Boolean)

Dim adjustmentText As String
Dim unitCount As String
Dim prefix As String

' プレフィックス設定
If is強化パレット And Not is輸出 Then prefix = "強化ﾊﾟﾚｯﾄ "

' 台数/組数取得
unitCount = GetUnitCount(dataRow)

' 調整番号取得
If 高中 Then '高精度
  adjustmentText = GetAdjustmentNumbers(ws公差外, 1)
Else '中精度
  adjustmentText = GetAdjustmentNumbers(ws公差外, 2)
End If

' 最終テキスト作成
Dim finalText As String
If adjustmentText <> "" Then
    finalText = prefix & "調整 " & adjustmentText
    If unitCount <> "" Then finalText = finalText & Chr(10) & unitCount
    If is輸出 Then
        If is二方向パレット Then
            finalText = finalText & Chr(10) & "[EX2方向]"
        Else
            finalText = finalText & Chr(10) & "[EX]"
        End If
    End If
    ws表題.Cells(targetRow, 2).Font.Size = 36
Else
    finalText = prefix & unitCount
    If is輸出 Then
        If is二方向パレット Then
            finalText = finalText & "[EX2方向]"
        Else
            finalText = finalText & "[EX]"
        End If
    End If
End If

If 高中 Then '高精度
  If finalText <> "" Then ws表題.Cells(targetRow, 1) = finalText
  ws表題.Cells(targetRow, 1).Font.Size = 36
Else '中精度
  If finalText <> "" Then ws表題.Cells(targetRow, 2) = finalText
  ws表題.Cells(targetRow, 2).Font.Size = 36
End If
End Sub

' 台数/組数取得用関数
Private Function GetUnitCount(dataRow As Integer) As String
Dim unitPrefix As String: unitPrefix = IIf(dataRow = 1, "台", "組")

For i = 5 To 1 Step -1
    Dim captionValue As String
    If dataRow = 1 Then
        captionValue = UserForm3.Controls("M" & i).Caption
'        captionValue = UserForm3.Controls("H" & i).Caption'積合せが絡むので不要
    Else
    End If
    
    If captionValue <> "0" And captionValue <> "" Then
        GetUnitCount = i & unitPrefix
        Exit Function
    End If
Next i
End Function

' 調整番号取得用関数
Private Function GetAdjustmentNumbers(ws As Worksheet, dataRow As Integer) As String
Dim result As String
For i = 107 To 111
    If ws.Cells(dataRow, i) <> "" Then
        If result <> "" Then result = result & " "
        result = result & ws.Cells(dataRow, i)
    End If
Next i
GetAdjustmentNumbers = result
End Function

' LotNo補完処理用サブルーチン
Private Sub ProcessLotNo補完(ws表題 As Worksheet)
If ws表題.Cells(6, 2) = "" And UserForm3.疑似引当 = False Then
    Dim lotNoK As String: lotNoK = Mid(ws表題.Cells(6, 1), 1, 6)
    ws表題.Cells(6, 2) = lotNoK & "2"
    ws表題.Cells(4, 2) = ws表題.Cells(4, 1)
    
    With ws表題.Cells(1, 2)
        .Value = "引当前  AIM済"
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .Font.Size = 38
    End With
    ws表題.Cells(3, 2) = ""
    ws表題.Cells(5, 2) = ""
End If

If ws表題.Cells(1, 2).Value = "引当前  AIM済" Then
  Dim shp As Shape
  For Each shp In ws表題.Shapes
    shp.Delete
  Next shp
End If

'データはないが表題をまとめたい時用
If UserForm3.疑似引当 Then
    lotNoK = Mid(ws表題.Cells(6, 1), 1, 6)
    ws表題.Cells(6, 2) = lotNoK & "2"
    ws表題.Cells(4, 2) = ws表題.Cells(4, 1)
    ws表題.Cells(3, 2) = ws表題.Cells(3, 1)
    Dim ws帳票 As Worksheet:     Set ws帳票 = ThisWorkbook.Sheets("帳票")
    Dim FormAtu As Single:         FormAtu = Val(ws帳票.Cells(2, 9))
    Dim is強化パレット As Boolean: is強化パレット = (FormAtu <= 13#)
    
    Dim unitCount As String: unitCount = GetUnitCount(1)
    Dim prefix As String: If is強化パレット Then prefix = "強化ﾊﾟﾚｯﾄ "

    ' 最終テキスト作成
    Dim finalText As String: finalText = prefix
    If unitCount <> "" Then finalText = finalText & Chr(10) & unitCount
    ws表題.Cells(5, 2) = finalText
End If
End Sub

Public Sub 積合せ票発行()
Dim flag As Boolean, flag2 As Boolean
Dim ws As Worksheet:  Set ws = ThisWorkbook.Sheets("帳票")
Dim EndRow As String: EndRow = ws.Cells(rows.count, 1).End(xlUp).row

Application.DisplayAlerts = False
If WsCheck("積合せ票原紙") Then ThisWorkbook.Sheets("積合せ票原紙").Visible = True
If WsCheck("積合せ票") Then ThisWorkbook.Sheets("積合せ票").Delete
ThisWorkbook.Sheets("積合せ票原紙").Copy After:=ThisWorkbook.Sheets(Sheets.count)

ThisWorkbook.ActiveSheet.Name = "積合せ票"
Application.CutCopyMode = False
ThisWorkbook.Sheets("積合せ票原紙").Visible = False
ThisWorkbook.Sheets("積合せ票").Tab.Color = 12611584
Application.DisplayAlerts = True

Dim TempWS As Worksheet:  Set TempWS = ThisWorkbook.Sheets("積合せ票")
Dim KouWS As Worksheet:   Set KouWS = ThisWorkbook.Sheets("公差外")

TempWS.Cells(3, 7) = KouWS.Cells(1, 106) 'サイズ
TempWS.Cells(3, 7).Font.Size = 15
TempWS.Cells(3, 3) = KouWS.Cells(1, 102) 'ロットNO
TempWS.Cells(3, 3).Font.Size = 15
TempWS.Cells(3, 14) = Sheets("帳票").Cells(EndRow + 3, 5)  '枚
TempWS.Cells(3, 14).Font.Size = 15
        
' 得意先が"ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ"  '新輸出　2方向パレット
For i = 125 To 129
 If KouWS.Cells(1, i) = "ﾀｲﾜﾝ" Or KouWS.Cells(1, i) = "KIZAN CHUANFU" Or KouWS.Cells(1, i) = "KOREA" Or KouWS.Cells(1, i) = "ﾁﾕｳｺﾞｸ" Then '納入先が国外
    flag = True
 End If
Next i

For i = 116 To 120
 If KouWS.Cells(1, i) = "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ" Then
    flag2 = True
 End If
Next i
    
  If KouWS.Cells(1, 107) <> "" Then    '調整NOが書き込まれているとき
   If flag = True Then
        a = 107
        If KouWS.Cells(1, 111) <> "" Then
        TempWS.Cells(10, 5).Font.Size = 15
        TempWS.Cells(10, 3).Font.Size = 15
        TempWS.Cells(10, 5) = KouWS.Cells(1, a + 4) '調整NO
        TempWS.Cells(10, 3) = KouWS.Cells(3, a + 4) 'オーダーNO
        TempWS.Cells(10, 2) = KouWS.Cells(1, 129) & Chr(10) & KouWS.Cells(1, 120) '納入得意
        TempWS.Cells(10, 2).Font.Size = 11
         If InStr(TempWS.Cells(10, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(10, 2), "KIZAN CHUANFU") > 0 Or InStr(TempWS.Cells(10, 2), "KOREA") > 0 Or InStr(TempWS.Cells(10, 2), "ﾁﾕｳｺﾞｸ") > 0 Then '指定文字が含まれている時、第1引数の文字の中で何番目に登場するかを返す
            TempWS.Cells(10, 8) = "EX"
            TempWS.Cells(10, 8).Font.Size = 18
           If InStr(TempWS.Cells(10, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(10, 8) = "EX2方向"
            TempWS.Cells(10, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(1, 110) <> "" Then
        TempWS.Cells(9, 5).Font.Size = 15
        TempWS.Cells(9, 3).Font.Size = 15
        TempWS.Cells(9, 5) = KouWS.Cells(1, a + 3)
        TempWS.Cells(9, 3) = KouWS.Cells(3, a + 3)
        TempWS.Cells(9, 2) = KouWS.Cells(1, 128) & Chr(10) & KouWS.Cells(1, 119)
        TempWS.Cells(9, 2).Font.Size = 11
         If InStr(TempWS.Cells(9, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(9, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(9, 2), "KOREA") > 0 Or InStr(TempWS.Cells(9, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(9, 8) = "EX"
            TempWS.Cells(9, 8).Font.Size = 18
           If InStr(TempWS.Cells(9, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(9, 8) = "EX2方向"
            TempWS.Cells(9, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(1, 109) <> "" Then
        TempWS.Cells(8, 5).Font.Size = 15
        TempWS.Cells(8, 3).Font.Size = 15
        TempWS.Cells(8, 5) = KouWS.Cells(1, a + 2)
        TempWS.Cells(8, 3) = KouWS.Cells(3, a + 2)
        TempWS.Cells(8, 2) = KouWS.Cells(1, 127) & Chr(10) & KouWS.Cells(1, 118)
        TempWS.Cells(8, 2).Font.Size = 11
         If InStr(TempWS.Cells(8, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(8, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(8, 2), "KOREA") > 0 Or InStr(TempWS.Cells(8, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(8, 8) = "EX"
            TempWS.Cells(8, 8).Font.Size = 18
           If InStr(TempWS.Cells(8, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(8, 8) = "EX2方向"
            TempWS.Cells(8, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(1, 108) <> "" Then
        TempWS.Cells(7, 5).Font.Size = 15
        TempWS.Cells(7, 3).Font.Size = 15
        TempWS.Cells(7, 5) = KouWS.Cells(1, a + 1)
        TempWS.Cells(7, 3) = KouWS.Cells(3, a + 1)
        TempWS.Cells(7, 2) = KouWS.Cells(1, 126) & Chr(10) & KouWS.Cells(1, 117)
        TempWS.Cells(7, 2).Font.Size = 11
         If InStr(TempWS.Cells(7, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(7, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(7, 2), "KOREA") > 0 Or InStr(TempWS.Cells(7, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(7, 8) = "EX"
            TempWS.Cells(7, 8).Font.Size = 18
           If InStr(TempWS.Cells(7, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(7, 8) = "EX2方向"
            TempWS.Cells(7, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(1, 107) <> "" Then
        TempWS.Cells(6, 5).Font.Size = 15
        TempWS.Cells(6, 3).Font.Size = 15
        TempWS.Cells(6, 5) = KouWS.Cells(1, a)
        TempWS.Cells(6, 3) = KouWS.Cells(3, a)
        TempWS.Cells(6, 2) = KouWS.Cells(1, 125) & Chr(10) & KouWS.Cells(1, 116)
        TempWS.Cells(6, 2).Font.Size = 11
         If InStr(TempWS.Cells(6, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(6, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(6, 2), "KOREA") > 0 Or InStr(TempWS.Cells(6, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(6, 8) = "EX"
            TempWS.Cells(6, 8).Font.Size = 18
           If InStr(TempWS.Cells(6, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(6, 8) = "EX2方向"
            TempWS.Cells(6, 8).Font.Size = 18
           End If
         End If
        End If
   Else 'EXでない時＊国内高精度
        a = 107
        If KouWS.Cells(1, 111) <> "" Then
        TempWS.Cells(10, 5).Font.Size = 15
        TempWS.Cells(10, 3).Font.Size = 15
        TempWS.Cells(10, 5) = KouWS.Cells(1, a + 4) '調整NO
        TempWS.Cells(10, 3) = KouWS.Cells(3, a + 4) 'オーダーNO
        TempWS.Cells(10, 2) = KouWS.Cells(1, 129) & Chr(10) & KouWS.Cells(1, 120) '納入得意
        TempWS.Cells(10, 2).Font.Size = 11
        End If
        If KouWS.Cells(1, 110) <> "" Then
        TempWS.Cells(9, 5).Font.Size = 15
        TempWS.Cells(9, 3).Font.Size = 15
        TempWS.Cells(9, 5) = KouWS.Cells(1, a + 3)
        TempWS.Cells(9, 3) = KouWS.Cells(3, a + 3)
        TempWS.Cells(9, 2) = KouWS.Cells(1, 128) & Chr(10) & KouWS.Cells(1, 119)
        TempWS.Cells(9, 2).Font.Size = 11
        End If
        If KouWS.Cells(1, 109) <> "" Then
        TempWS.Cells(8, 5).Font.Size = 15
        TempWS.Cells(8, 3).Font.Size = 15
        TempWS.Cells(8, 5) = KouWS.Cells(1, a + 2)
        TempWS.Cells(8, 3) = KouWS.Cells(3, a + 2)
        TempWS.Cells(8, 2) = KouWS.Cells(1, 127) & Chr(10) & KouWS.Cells(1, 118)
        TempWS.Cells(8, 2).Font.Size = 11
        End If
        If KouWS.Cells(1, 108) <> "" Then
        TempWS.Cells(7, 5).Font.Size = 15
        TempWS.Cells(7, 3).Font.Size = 15
        TempWS.Cells(7, 5) = KouWS.Cells(1, a + 1)
        TempWS.Cells(7, 3) = KouWS.Cells(3, a + 1)
        TempWS.Cells(7, 2) = KouWS.Cells(1, 126) & Chr(10) & KouWS.Cells(1, 117)
        TempWS.Cells(7, 2).Font.Size = 11
        End If
        If KouWS.Cells(1, 107) <> "" Then
        TempWS.Cells(6, 5).Font.Size = 15
        TempWS.Cells(6, 3).Font.Size = 15
        TempWS.Cells(6, 5) = KouWS.Cells(1, a)
        TempWS.Cells(6, 3) = KouWS.Cells(3, a)
        TempWS.Cells(6, 2) = KouWS.Cells(1, 125) & Chr(10) & KouWS.Cells(1, 116)
        TempWS.Cells(6, 2).Font.Size = 11
        End If
   End If
  ElseIf KouWS.Cells(1, 107) = "" Then '調整なし
        a = 107
        If KouWS.Cells(3, 111) <> "" Then
        TempWS.Cells(10, 5).Font.Size = 15
        TempWS.Cells(10, 3).Font.Size = 15
        TempWS.Cells(10, 5) = KouWS.Cells(1, a + 4) '調整NO
        TempWS.Cells(10, 3) = KouWS.Cells(3, a + 4) 'オーダーNO
        TempWS.Cells(10, 2) = KouWS.Cells(1, 129) & Chr(10) & KouWS.Cells(1, 120) '納入得意
        TempWS.Cells(10, 2).Font.Size = 11
         If InStr(TempWS.Cells(10, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(10, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(10, 2), "KOREA") > 0 Or InStr(TempWS.Cells(10, 2), "ﾁﾕｳｺﾞｸ") > 0 Then  '指定文字が含まれている時、第1引数の文字の中で何番目に登場するかを返す
            TempWS.Cells(10, 8) = "EX"
            TempWS.Cells(10, 8).Font.Size = 18
           If InStr(TempWS.Cells(10, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(10, 8) = "EX2方向"
            TempWS.Cells(10, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(3, 110) <> "" Then
        TempWS.Cells(9, 5).Font.Size = 15
        TempWS.Cells(9, 3).Font.Size = 15
        TempWS.Cells(9, 5) = KouWS.Cells(1, a + 3)
        TempWS.Cells(9, 3) = KouWS.Cells(3, a + 3)
        TempWS.Cells(9, 2) = KouWS.Cells(1, 128) & Chr(10) & KouWS.Cells(1, 119)
        TempWS.Cells(9, 2).Font.Size = 11
         If InStr(TempWS.Cells(9, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(9, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(9, 2), "KOREA") > 0 Or InStr(TempWS.Cells(9, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(9, 8) = "EX"
            TempWS.Cells(9, 8).Font.Size = 18
           If InStr(TempWS.Cells(9, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(9, 8) = "EX2方向"
            TempWS.Cells(9, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(3, 109) <> "" Then
        TempWS.Cells(8, 5).Font.Size = 15
        TempWS.Cells(8, 3).Font.Size = 15
        TempWS.Cells(8, 5) = KouWS.Cells(1, a + 2)
        TempWS.Cells(8, 3) = KouWS.Cells(3, a + 2)
        TempWS.Cells(8, 2) = KouWS.Cells(1, 127) & Chr(10) & KouWS.Cells(1, 118)
        TempWS.Cells(8, 2).Font.Size = 11
         If InStr(TempWS.Cells(8, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(8, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(8, 2), "KOREA") > 0 Or InStr(TempWS.Cells(8, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(8, 8) = "EX"
            TempWS.Cells(8, 8).Font.Size = 18
           If InStr(TempWS.Cells(8, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(8, 8) = "EX2方向"
            TempWS.Cells(8, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(3, 108) <> "" Then
        TempWS.Cells(7, 5).Font.Size = 15
        TempWS.Cells(7, 3).Font.Size = 15
        TempWS.Cells(7, 5) = KouWS.Cells(1, a + 1)
        TempWS.Cells(7, 3) = KouWS.Cells(3, a + 1)
        TempWS.Cells(7, 2) = KouWS.Cells(1, 126) & Chr(10) & KouWS.Cells(1, 117)
        TempWS.Cells(7, 2).Font.Size = 11
         If InStr(TempWS.Cells(7, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(7, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(7, 2), "KOREA") > 0 Or InStr(TempWS.Cells(7, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(7, 8) = "EX"
            TempWS.Cells(7, 8).Font.Size = 18
           If InStr(TempWS.Cells(7, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(7, 8) = "EX2方向"
            TempWS.Cells(7, 8).Font.Size = 18
           End If
         End If
        End If
        If KouWS.Cells(3, 107) <> "" Then
        TempWS.Cells(6, 5).Font.Size = 15
        TempWS.Cells(6, 3).Font.Size = 15
        TempWS.Cells(6, 5) = KouWS.Cells(1, a)
        TempWS.Cells(6, 3) = KouWS.Cells(3, a)
        TempWS.Cells(6, 2) = KouWS.Cells(1, 125) & Chr(10) & KouWS.Cells(1, 116)
        TempWS.Cells(6, 2).Font.Size = 11
         If InStr(TempWS.Cells(6, 2), "ﾀｲﾜﾝ") > 0 Or InStr(TempWS.Cells(6, 2), "KIZAN CHUANFU") Or InStr(TempWS.Cells(6, 2), "KOREA") > 0 Or InStr(TempWS.Cells(6, 2), "ﾁﾕｳｺﾞｸ") > 0 Then
            TempWS.Cells(6, 8) = "EX"
            TempWS.Cells(6, 8).Font.Size = 18
           If InStr(TempWS.Cells(6, 2), "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ") > 0 Then
            TempWS.Cells(6, 8) = "EX2方向"
            TempWS.Cells(6, 8).Font.Size = 18
           End If
         End If
        End If
  End If
      
Application.PrintCommunication = False
With TempWS.PageSetup
    .PrintTitleRows = ""
    .PrintTitleColumns = ""
End With
Application.PrintCommunication = True
TempWS.PageSetup.PrintArea = "$A$1:$Q$21"
Application.PrintCommunication = False
With TempWS.PageSetup
  .LeftMargin = Application.InchesToPoints(0#)
  .RightMargin = Application.InchesToPoints(0#)
  .TopMargin = Application.InchesToPoints(0.45)
  .BottomMargin = Application.InchesToPoints(0#)
  .HeaderMargin = Application.InchesToPoints(0#)
  .FooterMargin = Application.InchesToPoints(0#)
  .PaperSize = xlPaperA4 'サイズ
  .orientation = xlLandscape '縦xlPortrait　横 xllandscape
  .FitToPagesWide = 1 '1ページで納める
  .FitToPagesTall = 1
End With
Application.PrintCommunication = True
ActiveWindow.Zoom = 80
End Sub
Public Sub 表題1枚で出力()
Application.DisplayAlerts = False
If WsCheck("貼り付け用_2") Then ThisWorkbook.Sheets("貼り付け用_2").Visible = True
If WsCheck("表題_2") Then ThisWorkbook.Sheets("表題_2").Delete
ThisWorkbook.Sheets("貼り付け用_2").Copy After:=ThisWorkbook.Sheets(Sheets.count)
Dim TempWS As Worksheet: Set TempWS = ThisWorkbook.ActiveSheet ' コピーしたシートがアクティブ
TempWS.Name = "表題_2"
Application.CutCopyMode = False
ThisWorkbook.Sheets("貼り付け用_2").Visible = False
ThisWorkbook.Sheets("表題_2").Tab.Color = 65535

Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("公差外")
Dim SH As Worksheet: Set SH = ThisWorkbook.Sheets("表題_2")
If ws.Cells(1, 113) = ws.Cells(1, 114) Then  'VCが同じとき
   SH.Cells(2, 1) = ws.Cells(1, 113) & "_" & "WVC" '同じVC
ElseIf ws.Cells(1, 113) <> ws.Cells(1, 114) And ws.Cells(1, 114) = "" And ws.Cells(1, 113) <> "" Then
   SH.Cells(2, 1) = "A面" & ws.Cells(1, 113) 'AのみVC
ElseIf ws.Cells(1, 113) <> ws.Cells(1, 114) And ws.Cells(1, 113) = "" And ws.Cells(1, 114) <> "" Then
   SH.Cells(2, 1) = "B面" & ws.Cells(1, 114)  'BのみVC
ElseIf ws.Cells(1, 113) <> ws.Cells(1, 114) And ws.Cells(1, 113) <> "" And ws.Cells(1, 114) <> "" Then
   SH.Cells(2, 1) = "A面" & ws.Cells(1, 113) & Chr(10) & "B面" & ws.Cells(1, 114)     'AB違うVC
   SH.Cells(2, 1).Font.Size = 43
End If

'表題_2への書き込み
Dim temp As String:         temp = GetSelectedItems(UserForm3.LB1)
Dim SplitTmp() As String:   SplitTmp = Split(temp, " ")
Dim SetMax As Long:         SetMax = UBound(SplitTmp, 1)
If SetMax > 6 Then SetMax = 6
Dim i As Long
For i = 0 To SetMax
  SH.Cells(i + 5, 1) = Mid(SplitTmp(i), 1, 6) & "1"
Next i
SH.Cells(3, 1) = ws.Cells(1, 106) 'サイズ
SH.Cells(3, 1).Font.Size = 42
'積合せ票への書き込み
Dim TumiWS As Worksheet:     Set TumiWS = ThisWorkbook.Sheets("積合せ票")
TumiWS.Cells(3, 3) = UBound(SplitTmp, 1) + 1 & "Lot" '0配列
TumiWS.Cells(3, 14) = ""

Dim formattedText As String: formattedText = ReplaceEnd50With51(temp)  '2025.5.26_下2桁を51へ変更
formattedText = Replace(formattedText, " ", vbCrLf) '改行に変換

Dim shp As Shape
For Each shp In TumiWS.Shapes
  If shp.Type = msoTextBox Then
    shp.Delete
  End If
Next shp
' 位置: 左100, 上100; サイズ: 幅300, 高さ150; フォント: "Arial"; フォントサイズ: 14
InsertTextBoxWithText TumiWS, formattedText, 200, 45, 400, 300, "Meiryo UI", 25

Application.DisplayAlerts = True
End Sub

Public Sub 直近Lot抜き取り()
Application.DisplayAlerts = False
Dim buf As String, i As Long, count As Long: count = 0
Dim AtuTmp As Single:  AtuTmp = Val(ThisWorkbook.Sheets("帳票").Cells(2, 9))

Dim CsvPath As String:     CsvPath = "\\NLM-LANDISK\disk1\Data\DIRINFO2.csv"
Dim SetArry As Variant:    SetArry = ReadCSVFile(CsvPath)
Dim SortedData As Variant: SortedData = SortArray(SetArry, 2, True, vbDate)
Dim MaxSet As Long:        MaxSet = UBound(SortedData, 1)
Dim okFlag As Boolean:     okFlag = False

Dim TemArry(1 To 25, 1 To 3) As String
For i = 0 To 25 '直近25Lot
  If SortedData(i, 2) <> "" Then
    If IsNumeric(left(SortedData(i, 1), 1)) = False Then 'TestLotNoを弾く
      folderName(i) = SortedData(i, 0)
      'P001(1枚目フォルダ)がある場合
      Dim inLot As String, temp As String
      Dim checkbuf As String: checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(i) & "\" & "P001"
      If CreateObject("Scripting.FileSystemObject").FolderExists(checkbuf) Then  'P001フォルダがある場合のみ追加
        temp = folderName(i)
        inLot = 同一板厚抜取(temp, AtuTmp) '現帳票の板厚と同じ板厚のLotNoを返す
        If inLot <> "" Then
          count = count + 1
          Dim LotNoTmp As String:     LotNoTmp = Split(inLot, "_")(0)         ' LotNo
          Dim LastModified As String: LastModified = Split(inLot, "_")(1)    ' 最終更新日時
          TemArry(count, 1) = LotNoTmp
          TemArry(count, 2) = LastModified
          TemArry(count, 3) = Format(AtuTmp, "0.0") & "mm"
          okFlag = True
        End If
      End If
    End If
  End If
Next i

If okFlag = False Then Exit Sub

Dim RemoveArry As Variant:  RemoveArry = RemoveEmptyStringsFrom2DArray(TemArry)

Call SortArrayByColumn(RemoveArry, 2, False) '配列,2列目,降順
Dim SorteTem As Variant:    SorteTem = RemoveArry

With UserForm3.LB1
  .ColumnCount = 3 '表示列数
  .ColumnWidths = "48;100;20"  '列幅
  .List = SorteTem
'  .AddItem TemArry(1, 1)                   ' 1列目のデータを追加
'  .List(.ListCount - 1, 1) = TemArry(1, 2) ' 2列目のデータを設定
'  .List(.ListCount - 1, 2) = TemArry(1, 3) ' 3列目のデータを設定
End With

Application.DisplayAlerts = True
End Sub
Public Function 同一板厚抜取(temp As String, Atu As Single) As String 'フォルダ名,板厚
'CSVファイルのパスを定義
Dim CheckINFO As String:   CheckINFO = "\\NLM-LANDISK\disk1\Data\" & temp & "\" & "LOTINFO.csv"
'ITAINFO.csvのファイルパス
Dim ITAINFOPath As String: ITAINFOPath = "\\NLM-LANDISK\disk1\Data\" & temp & "\" & "ITAINFO.csv"
Dim FSO As Object:         Set FSO = CreateObject("Scripting.FileSystemObject")
' ファイル存在チェック
If Not CreateObject("Scripting.FileSystemObject").FileExists(CheckINFO) Then
    同一板厚抜取 = ""
    Exit Function
End If

' ITAINFO.csvの最終更新日時を取得
Dim FileLastModified As String
If FSO.FileExists(ITAINFOPath) Then
    FileLastModified = FSO.GetFile(ITAINFOPath).DateLastModified
Else
  FileLastModified = "ITAINFO.csvなし"
  同一板厚抜取 = ""
  Exit Function
End If

' TextStreamでファイルを開く
Dim FileStream As Object: Set FileStream = FSO.OpenTextFile(CheckINFO, 1) ' 1 = ForReading
Dim HeaderLine As String
Dim A_LOTINF() As String, a As Long

' 最初の行（ヘッダー）を読み込む
If Not FileStream.AtEndOfStream Then
    HeaderLine = FileStream.ReadLine
    A_LOTINF = Split(HeaderLine, ",") ' カンマで分割して配列に格納
End If

FileStream.Close
Set FileStream = Nothing
Set FSO = Nothing

' A_LOTINF (1)_LotNo,(8)_材質,(9)_調質,(10)_板厚,(11)_板幅,(12)_板丈,(19)_用途ｺｰﾄﾞ,(20)_用途名
' 板厚が一致するか確認（A_LOTINF(11)はヘッダーの12列目に相当）
If UBound(A_LOTINF) >= 10 Then ' A_LOTINF(10)が存在するかチェック
  If Val(Atu) = Val(A_LOTINF(10)) Then ' 配列のインデックスは0から始まる
      同一板厚抜取 = A_LOTINF(1) & "_" & FileLastModified ' LotNo (2列目はA_LOTINF(1))
  Else
      同一板厚抜取 = ""
  End If
Else
    同一板厚抜取 = ""
End If

'Dim CheckINFO As String
'Dim FileNum As Integer
'Dim HeaderLine As String
'Dim A_LOTINF() As String
'
'' CSVファイルのパス
'CheckINFO = "C:\Users\xfa-ngyinazawa\Desktop\AIMtest\" & Temp & "\" & "LOTINFO.csv" ' "\\NLM-LANDISK\disk1\Data\" & Temp & "\" & "LOTINFO.csv"
'
'' ファイル存在チェック
'If Dir(CheckINFO) = "" Then
'  同一板厚抜取 = ""
'  Exit Function
'End If
'
'' ファイルを読み取り専用で開く
'FileNum = FreeFile
'Open CheckINFO For Input As #FileNum
'
'' 最初の行（ヘッダー）を読み込む
'Line Input #FileNum, HeaderLine
'Close #FileNum
'
'' カンマで分割して配列に格納
'A_LOTINF = Split(HeaderLine, ",")
'
'' 板厚が一致するか確認（12列目が板厚）
'If UBound(A_LOTINF) >= 10 Then
'  If Val(Atu) = Val(A_LOTINF(10)) Then
'    同一板厚抜取 = A_LOTINF(1) ' LotNo（2列目）
'  Else
'    同一板厚抜取 = ""
'  End If
'Else
'  同一板厚抜取 = ""
'End If

End Function

Public Sub btn_allClea(La As MSForms.listBox) 'リスト件数分ループしてSelectedをFalseにする
Dim i As Long
For i = 0 To La.ListCount - 1
    La.Selected(i) = False
Next
End Sub

