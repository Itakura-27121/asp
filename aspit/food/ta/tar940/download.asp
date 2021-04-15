<!-- download.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<%
'************************************************************************
'*  ファイル名　　: download.asp
'*  機能概要　　　: CSVﾀﾞｳﾝﾛｰﾄﾞ
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.4.11  新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apMeisaiData()

'************************************************************************
' ■定数定義 
'************************************************************************
Const CON_CSV_FILE_NAME = "flkanrihyo"

aplngOutputType = cfTryCLng(Request("hidOutputType"), 0)
aplngPersonalCostRateCalculateMethod = cfTryCLng(Request("hidPersonalCostRateCalculateMethod"), 0)
%>

<%
Function afDownLoad()
'************************************************************************
'*	関数名			: Function afDownLoad
'*	機能概要		: CSVﾀﾞｳﾝﾛｰﾄﾞ
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.4.11  新勤怠管理3次フェーズ対応 by 池松
'*                  : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                  : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
Dim xHeaderData()

On Error Resume Next

	'初期化
	afDownLoad = False
	
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        ReDim xHeaderData(1, 60)
        'ﾍｯﾀﾞｰ情報(自店舗分)
        xHeaderData(0, 0)="企業CD"
        xHeaderData(0, 1)="企業名"
        xHeaderData(0, 2)="店舗CD"
        xHeaderData(0, 3)="店舗名"
        xHeaderData(0, 4)="対象期間"
        xHeaderData(0, 5)="予測期間"
        xHeaderData(0, 6)="日付"
        xHeaderData(0, 7)="曜日"
        xHeaderData(0, 8)="売上予算"
        xHeaderData(0, 9)="売上達成率(%)"
        xHeaderData(0, 10)="売上達成まで"
        xHeaderData(0, 11)="売上着地見込"
        xHeaderData(0, 12)="人件費予算"
        xHeaderData(0, 13)="人件費達成率(%)"
        xHeaderData(0, 14)="人件費達成まで"
        xHeaderData(0, 15)="人件費着地見込"
        xHeaderData(0, 16)="原価予算"
        xHeaderData(0, 17)="原価達成率(%)"
        xHeaderData(0, 18)="原価達成まで"
        xHeaderData(0, 19)="原価着地見込"
        xHeaderData(0, 20)="予測労働時間"
        xHeaderData(0, 21)="実労働時間"
        xHeaderData(0, 22)="シフト時間"
        xHeaderData(0, 23)="予測差"
        xHeaderData(0, 24)="予算達成のための労働時間"
        xHeaderData(0, 25)="月末までの予測労働時間"
        xHeaderData(0, 26)="ｼﾌﾄ調整が必要な時間"
        xHeaderData(0, 27)="売上達成労働時間"
        xHeaderData(0, 28)="売上予測労働時間"
        xHeaderData(0, 29)="予算人件費率"
        xHeaderData(0, 30)="平均時給"
        xHeaderData(0, 31)="売上予算"
        xHeaderData(0, 32)="売上実績"
        xHeaderData(0, 33)="売上予測"
        xHeaderData(0, 34)="売上達成率(%)"
        xHeaderData(0, 35)="売上予測差異"
        xHeaderData(0, 36)="人件費予算"
        If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
            xHeaderData(0, 37)="総人件費実績"
            xHeaderData(0, 38)="総人件費率予算(%)"
            xHeaderData(0, 39)="総人件費率実績(%)"
            xHeaderData(0, 40)="総人件費率予測(%)"
        Else
            xHeaderData(0, 37)="予算人件費率予算(%)"
            xHeaderData(0, 38)="予算人件費率予測(%)"
            xHeaderData(0, 39)="総人件費実績"
            xHeaderData(0, 40)="総人件費率実績(%)"
        End If
        xHeaderData(0, 41)="PA人件費実績"
        xHeaderData(0, 42)="PA人件費率予算(%)"
        xHeaderData(0, 43)="PA人件費率実績(%)"
        xHeaderData(0, 44)="PA人件費率予測(%)"
        xHeaderData(0, 45)="総ｼﾌﾄ人件費"
        xHeaderData(0, 46)="総ｼﾌﾄ人件費率予算(%)"
        xHeaderData(0, 47)="総ｼﾌﾄ人件費率実績(%)"
        xHeaderData(0, 48)="総ｼﾌﾄ人件費率予測(%)"
        xHeaderData(0, 49)="PAｼﾌﾄ人件費"
        xHeaderData(0, 50)="PAｼﾌﾄ人件費率予算(%)"
        xHeaderData(0, 51)="PAｼﾌﾄ人件費率実績(%)"
        xHeaderData(0, 52)="PAｼﾌﾄ人件費率予測(%)"
        xHeaderData(0, 53)="予算労働時間"
        xHeaderData(0, 54)="実労働時間"
        xHeaderData(0, 55)="シフト時間"
        xHeaderData(0, 56)="予実差"
        xHeaderData(0, 57)="人時売上"
        xHeaderData(0, 58)="原価予算"
        xHeaderData(0, 59)="原価実績"
        xHeaderData(0, 60)="原価率(%)"

        '項目の型(0の場合、文字列)
        xHeaderData(1, 0)="1"
        xHeaderData(1, 1)="0"
        xHeaderData(1, 2)="1"
        xHeaderData(1, 3)="0"
        xHeaderData(1, 4)="0"
        xHeaderData(1, 5)="0"
        xHeaderData(1, 6)="0"
        xHeaderData(1, 7)="0"
        xHeaderData(1, 8)="1"
        xHeaderData(1, 9)="1"
        xHeaderData(1, 10)="1"
        xHeaderData(1, 11)="1"
        xHeaderData(1, 12)="1"
        xHeaderData(1, 13)="1"
        xHeaderData(1, 14)="1"
        xHeaderData(1, 15)="1"
        xHeaderData(1, 16)="1"
        xHeaderData(1, 17)="1"
        xHeaderData(1, 18)="1"
        xHeaderData(1, 19)="1"
        xHeaderData(1, 20)="1"
        xHeaderData(1, 21)="1"
        xHeaderData(1, 22)="1"
        xHeaderData(1, 23)="1"
        xHeaderData(1, 24)="1"
        xHeaderData(1, 25)="1"
        xHeaderData(1, 26)="1"
        xHeaderData(1, 27)="1"
        xHeaderData(1, 28)="1"
        xHeaderData(1, 29)="1"
        xHeaderData(1, 30)="1"
        xHeaderData(1, 31)="1"
        xHeaderData(1, 32)="1"
        xHeaderData(1, 33)="1"
        xHeaderData(1, 34)="1"
        xHeaderData(1, 35)="1"
        xHeaderData(1, 36)="1"
        xHeaderData(1, 37)="1"
        xHeaderData(1, 38)="1"
        xHeaderData(1, 39)="1"
        xHeaderData(1, 40)="1"
        xHeaderData(1, 41)="1"
        xHeaderData(1, 42)="1"
        xHeaderData(1, 43)="1"
        xHeaderData(1, 44)="1"
        xHeaderData(1, 45)="1"
        xHeaderData(1, 46)="1"
        xHeaderData(1, 47)="1"
        xHeaderData(1, 48)="1"
        xHeaderData(1, 49)="1"
        xHeaderData(1, 50)="1"
        xHeaderData(1, 51)="1"
        xHeaderData(1, 52)="1"
        xHeaderData(1, 53)="1"
        xHeaderData(1, 54)="1"
        xHeaderData(1, 55)="1"
        xHeaderData(1, 56)="1"
        xHeaderData(1, 57)="1"
        xHeaderData(1, 58)="1"
        xHeaderData(1, 59)="1"
        xHeaderData(1, 60)="1"
    Else
        ReDim xHeaderData(1, 46)	'ﾍｯﾀﾞｰ情報(自店舗分)
        xHeaderData(0, 0)="企業CD"
        xHeaderData(0, 1)="企業名"
        xHeaderData(0, 2)="店舗CD"
        xHeaderData(0, 3)="店舗名"
        xHeaderData(0, 4)="対象期間"
        xHeaderData(0, 5)="予測期間"
        xHeaderData(0, 6)="日付"
        xHeaderData(0, 7)="曜日"
        xHeaderData(0, 8)="売上予算"
        xHeaderData(0, 9)="売上達成率(%)"
        xHeaderData(0, 10)="売上達成まで"
        xHeaderData(0, 11)="売上着地見込"
        xHeaderData(0, 12)="人件費予算"
        xHeaderData(0, 13)="人件費達成率(%)"
        xHeaderData(0, 14)="人件費達成まで"
        xHeaderData(0, 15)="人件費着地見込"
        xHeaderData(0, 16)="原価予算"
        xHeaderData(0, 17)="原価達成率(%)"
        xHeaderData(0, 18)="原価達成まで"
        xHeaderData(0, 19)="原価着地見込"
        xHeaderData(0, 20)="売上予算"
        xHeaderData(0, 21)="売上実績"
        xHeaderData(0, 22)="売上予測"
        xHeaderData(0, 23)="売上達成率(%)"
        xHeaderData(0, 24)="売上予測差異"
        xHeaderData(0, 25)="人件費予算"
        If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
            xHeaderData(0, 26)="総人件費実績"
            xHeaderData(0, 27)="総人件費率予算(%)"
            xHeaderData(0, 28)="総人件費率実績(%)"
            xHeaderData(0, 29)="総人件費率予測(%)"
        Else
            xHeaderData(0, 26)="予算人件費率予算(%)"
            xHeaderData(0, 27)="予算人件費率予測(%)"
            xHeaderData(0, 28)="総人件費実績"
            xHeaderData(0, 29)="総人件費率実績(%)"
        End If
        xHeaderData(0, 30)="PA人件費実績"
        xHeaderData(0, 31)="PA人件費率予算(%)"
        xHeaderData(0, 32)="PA人件費率実績(%)"
        xHeaderData(0, 33)="PA人件費率予測(%)"
        xHeaderData(0, 34)="総ｼﾌﾄ人件費"
        xHeaderData(0, 35)="総ｼﾌﾄ人件費率予算(%)"
        xHeaderData(0, 36)="総ｼﾌﾄ人件費率実績(%)"
        xHeaderData(0, 37)="総ｼﾌﾄ人件費率予測(%)"
        xHeaderData(0, 38)="PAｼﾌﾄ人件費"
        xHeaderData(0, 39)="PAｼﾌﾄ人件費率予算(%)"
        xHeaderData(0, 40)="PAｼﾌﾄ人件費率実績(%)"
        xHeaderData(0, 41)="PAｼﾌﾄ人件費率予測(%)"
        xHeaderData(0, 42)="実労働時間"
        xHeaderData(0, 43)="人時売上"
        xHeaderData(0, 44)="原価予算"
        xHeaderData(0, 45)="原価実績"
        xHeaderData(0, 46)="原価率(%)"

        '項目の型(0の場合、文字列)
        xHeaderData(1, 0)="1"
        xHeaderData(1, 1)="0"
        xHeaderData(1, 2)="1"
        xHeaderData(1, 3)="0"
        xHeaderData(1, 4)="0"
        xHeaderData(1, 5)="0"
        xHeaderData(1, 6)="0"
        xHeaderData(1, 7)="0"
        xHeaderData(1, 8)="1"
        xHeaderData(1, 9)="1"
        xHeaderData(1, 10)="1"
        xHeaderData(1, 11)="1"
        xHeaderData(1, 12)="1"
        xHeaderData(1, 13)="1"
        xHeaderData(1, 14)="1"
        xHeaderData(1, 15)="1"
        xHeaderData(1, 16)="1"
        xHeaderData(1, 17)="1"
        xHeaderData(1, 18)="1"
        xHeaderData(1, 19)="1"
        xHeaderData(1, 20)="1"
        xHeaderData(1, 21)="1"
        xHeaderData(1, 22)="1"
        xHeaderData(1, 23)="1"
        xHeaderData(1, 24)="1"
        xHeaderData(1, 25)="1"
        xHeaderData(1, 26)="1"
        xHeaderData(1, 27)="1"
        xHeaderData(1, 28)="1"
        xHeaderData(1, 29)="1"
        xHeaderData(1, 30)="1"
        xHeaderData(1, 31)="1"
        xHeaderData(1, 32)="1"
        xHeaderData(1, 33)="1"
        xHeaderData(1, 34)="1"
        xHeaderData(1, 35)="1"
        xHeaderData(1, 36)="1"
        xHeaderData(1, 37)="1"
        xHeaderData(1, 38)="1"
        xHeaderData(1, 39)="1"
        xHeaderData(1, 40)="1"
        xHeaderData(1, 41)="1"
        xHeaderData(1, 42)="1"
        xHeaderData(1, 43)="1"
        xHeaderData(1, 44)="1"        
        xHeaderData(1, 45)="1"
        xHeaderData(1, 46)="1"
    End If

	'DB接続
	If Not cfConnectDatabase() Then
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'データ取得
	If afGetDataForCSV = False Then
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出	
	Call asDownLoad(xHeaderData, apMeisaiData, CON_CSV_FILE_NAME, False, False)
	
	'DB接続解除
	Call cfCloseDatabase()
	
	'正常終了
	afDownLoad = True
	
End Function

Function afGetDataForCSV()
'************************************************************************
'*  関数名　　: Function afGetDataForCSV() 
'*  機能概要　: 明細出力データの取得(CSV用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.11 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
	
On Error Resume Next
	
	'初期化
	afGetDataForCSV = False
	
	'帳票データ抽出用SQL
	xSql =		  "SELECT "
    If aplngOutputType = P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY Then
        '月間計、月計、日計共通項目
        xSql = xSql & "企業CD"            '0
        xSql = xSql & ", 企業名称L "      '1
        xSql = xSql & ", 店舗CD "         '2
        xSql = xSql & ", 店舗名称 "       '3
        xSql = xSql & ", 対象日 "         '4
        xSql = xSql & ", 予測期間 "       '5
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN '月間計' ELSE 表示日付 END AS 表示日付 "                     '6
        xSql = xSql & ",曜日 "            '7
        '月間計項目(月計ﾌﾗｸﾞ=0時のみ取得)
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上予算 ELSE NULL END AS 売上予算月間計 "                   '8
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上達成率 ELSE NULL END AS 売上達成率月間計 "               '9
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上予算差異 ELSE NULL END AS 売上予算差異月間計 "           '10
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上着地見込 ELSE NULL END AS 売上着地見込 "                 '11
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費予算 ELSE NULL END AS 人件費予算月間計 "               '12
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費達成率 ELSE NULL END AS 人件費達成率月間計 "           '13
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費予算差異 ELSE NULL END AS 人件費予算差異 "             '14
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費着地見込 ELSE NULL END AS 人件費着地見込 "             '15
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価予算 ELSE NULL END AS 原価予算月間計 "                   '16
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価達成率 ELSE NULL END AS 原価達成率月間計 "               '17
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価予算差異 ELSE NULL END AS 原価予算差異 "                 '18
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価着地見込 ELSE NULL END AS 原価着地見込 "                 '19
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 予測労働時間 ELSE NULL END AS 予測労働時間 "                 '20
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 実労働時間 ELSE NULL END AS 実労働時間 "                     '21
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN シフト時間 ELSE NULL END AS シフト時間 "                     '22
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 予測差 ELSE NULL END AS 予測差 "                             '23
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 予算達成必要労働時間 ELSE NULL END AS 予算達成必要労働時間 " '24
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN シフト予測労働時間 ELSE NULL END AS シフト予測労働時間 "     '25
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN シフト調整必要時間 ELSE NULL END AS シフト調整必要時間 "     '26
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上達成労働時間 ELSE NULL END AS 売上達成労働時間 "         '27
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上予測労働時間 ELSE NULL END AS 売上予測労働時間 "         '28
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 予算人件費率 ELSE NULL END AS 予算人件費率 "                 '29
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 平均時給 ELSE NULL END AS 平均時給 "                         '30

        '月計/日計項目(月計ﾌﾗｸﾞ<>0時のみ取得)
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上予算 END AS 売上予算 "                      '31
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上実績 END AS 売上実績 "                      '32
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上予測 END AS 売上予測 "                      '33
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上達成率 END AS 売上達成率 "                  '34
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上予測差異 END AS 予測差異 "                  '35
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 人件費予算 END AS 人件費予算 "                  '36
        If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(総人件費実績, 0) END AS 総人件費実績 "'37
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予算 END AS 総人件費率予算 "      '38
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率実績 END AS 総人件費率実績 "      '39
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予測 END AS 総人件費率予測 "      '40
        Else
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予算 END AS 予算人件費率予算 "    '37
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予測 END AS 予算人件費率予測 "    '38
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(総人件費実績, 0) END AS 総人件費実績 "'39
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率実績 END AS 総人件費率実績 "      '40
        End If
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(PA人件費実績, 0) END AS PA人件費実績 "    '41
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PA人件費率予算 END AS PA人件費率予算 "          '42
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PA人件費率実績 END AS PA人件費率実績 "          '43
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PA人件費率予測 END AS PA人件費率予測 "          '44
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(総ｼﾌﾄ人件費, 0) END AS 総ｼﾌﾄ人件費 "      '45
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総ｼﾌﾄ人件費率予算 END AS 総ｼﾌﾄ人件費率予算 "    '46
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総ｼﾌﾄ人件費率実績 END AS 総ｼﾌﾄ人件費率実績 "    '47
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総ｼﾌﾄ人件費率予測 END AS 総ｼﾌﾄ人件費率予測 "    '48
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(PAｼﾌﾄ人件費, 0) END AS PAｼﾌﾄ人件費 "      '49
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PAｼﾌﾄ人件費率予算 END AS PAｼﾌﾄ人件費率予算 "    '50
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PAｼﾌﾄ人件費率実績 END AS PAｼﾌﾄ人件費率実績 "    '51
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PAｼﾌﾄ人件費率予測 END AS PAｼﾌﾄ人件費率予測 "    '52
    
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 予算労働時間 END AS 予算労働時間 "              '53
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 実労働時間 END AS 実労働時間 "                  '54
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE シフト時間 END AS シフト時間 "                  '55
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 予実差 END AS 予実差 "                          '56

        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 人時売上 END AS 人時売上 "                      '57
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 原価予算 END AS 原価予算 "                      '58
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 原価実績 END AS 原価実績 "                      '59
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 原価率 END AS 原価率 "                          '60
    Else
        '月間計、月計、日計共通項目
        xSql = xSql & "企業CD"            '0
        xSql = xSql & ", 企業名称L "      '1
        xSql = xSql & ", 店舗CD "         '2
        xSql = xSql & ", 店舗名称 "       '3
        xSql = xSql & ", 対象日 "         '4
        xSql = xSql & ", 予測期間 "       '5
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN '月間計' ELSE 表示日付 END AS 表示日付 "                  '6
        xSql = xSql & ",曜日 "            '7
        '月間計項目(月計ﾌﾗｸﾞ=0時のみ取得)
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上予算 ELSE NULL END AS 売上予算月間計 "                '8
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上達成率 ELSE NULL END AS 売上達成率月間計 "            '9
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上予算差異 ELSE NULL END AS 売上予算差異月間計 "        '10
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 売上着地見込 ELSE NULL END AS 売上着地見込 "              '11
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費予算 ELSE NULL END AS 人件費予算月間計 "            '12
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費達成率 ELSE NULL END AS 人件費達成率月間計 "        '13
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費予算差異 ELSE NULL END AS 人件費予算差異 "          '14
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 人件費着地見込 ELSE NULL END AS 人件費着地見込 "          '15
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価予算 ELSE NULL END AS 原価予算月間計 "                '16
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価達成率 ELSE NULL END AS 原価達成率月間計 "            '17
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価予算差異 ELSE NULL END AS 原価予算差異 "              '18
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN 原価着地見込 ELSE NULL END AS 原価着地見込 "              '19

        '月計/日計項目(月計ﾌﾗｸﾞ<>0時のみ取得)
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上予算 END AS 売上予算 "                      '20
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上実績 END AS 売上実績 "                      '21
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上予測 END AS 売上予測 "                      '22
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上達成率 END AS 売上達成率 "                  '23
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 売上予測差異 END AS 予測差異 "                  '24
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 人件費予算 END AS 人件費予算 "                  '25
        If aplngPersonalCostRateCalculateMethod = P_CON_TOTAL_PERSONAL_COST Then
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(総人件費実績, 0) END AS 総人件費実績 "'26
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予算 END AS 総人件費率予算 "      '27
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率実績 END AS 総人件費率実績 "      '28
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予測 END AS 総人件費率予測 "      '29
        Else
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予算 END AS 予算人件費率予算 "    '26
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率予測 END AS 予算人件費率予測 "    '27
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(総人件費実績, 0) END AS 総人件費実績 "'28
            xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総人件費率実績 END AS 総人件費率実績 "      '29
        End If
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(PA人件費実績, 0) END AS PA人件費実績 "    '30
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PA人件費率予算 END AS PA人件費率予算 "          '31
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PA人件費率実績 END AS PA人件費率実績 "          '32
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PA人件費率予測 END AS PA人件費率予測 "          '33
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(総ｼﾌﾄ人件費, 0) END AS 総ｼﾌﾄ人件費 "      '34
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総ｼﾌﾄ人件費率予算 END AS 総ｼﾌﾄ人件費率予算 "    '35
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総ｼﾌﾄ人件費率実績 END AS 総ｼﾌﾄ人件費率実績 "    '36
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 総ｼﾌﾄ人件費率予測 END AS 総ｼﾌﾄ人件費率予測 "    '37
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE ROUND(PAｼﾌﾄ人件費, 0) END AS PAｼﾌﾄ人件費 "      '38
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PAｼﾌﾄ人件費率予算 END AS PAｼﾌﾄ人件費率予算 "    '39
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PAｼﾌﾄ人件費率実績 END AS PAｼﾌﾄ人件費率実績 "    '40
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE PAｼﾌﾄ人件費率予測 END AS PAｼﾌﾄ人件費率予測 "    '41
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 実労働時間 END AS 実労働時間 "                  '42

        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 人時売上 END AS 人時売上 "                      '43
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 原価予算 END AS 原価予算 "                      '44
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 原価実績 END AS 原価実績 "                      '45
        xSql = xSql & ",CASE WHEN 月計ﾌﾗｸﾞ=0 THEN NULL ELSE 原価率 END AS 原価率 "                          '46
    End If
	xSql = xSql & "FROM SVA_FL管理表"
	
	'WHERE句
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & CStr(Request("hidStrMakeDateTime")) & "'"
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	
	'ORDER句
	xSql = xSql & "ORDER BY 店舗表示順, 企業CD, 店舗CD, 月計ﾌﾗｸﾞ, 売上日"

	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apMeisaiData, "afGetDataForCSV(download.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        Call csOutputLogTxt(err.number,"afGetDataForCSV(download.asp):" & "検索データがありません" & "【SQL】" & xSql, "Error", apstrPGID)
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            Call asErrorHTML(SQL_NG)
        Else
            Call asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
        Call asErrorHTML(SQL_NG)
        Exit Function
    End Select
		
	'戻り値設定
	afGetDataForCSV = True
End Function


Sub	asDownLoad(ByVal xCSVHeader(), ByVal xCSVData(), ByVal xCSVFileNm, ByVal apFlg, ByVal apFlg2)
'************************************************************************
'*  関数名　　	: asDownLoad 
'*  機能概要　	: データダウンロード(csv)
'*  引数　　　	: xCSVHeader  :ヘッダ情報(二次元配列)
'*				:              1、3行目_ﾍｯﾀﾞｰ名称
'*				:              2、4行目_数値文字ﾌﾗｸﾞ(1:文字列)
'*				: xCSVData    :ダウンロードデータ(二次元配列)
'*				: xCSVFileNm  :ダウンロードFile名
'*				: apFlg       :文字列判定(true:有 false:無)
'*              : apFlg2      :最終レコード(e)ダウンロードの有無
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: Rev 12.4.11 新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 16.12.15   No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'************************************************************************
Dim xStrCsv    
Dim xIntIdx_c
Dim xIntIdx_r

    'ダウンロード
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=" & xCSVFileNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'データクリア
	xStrCsv = ""

	'ヘッダーセット
	For xIntIdx_c = 0 To Ubound(xCSVHeader,2)
		xStrCsv = xStrCsv & """" & xCSVHeader(0,xIntIdx_c) & ""","
	Next
	
	If (apFlg2) Then
		xStrCsv = xStrCsv & """最終行ﾌﾗｸﾞ"","
	End If
	xStrCsv = xStrCsv & VbNewLine  '改行
	
	'カウンタ初期化
	xIntIdx_r = 0
	
	' ---------- 明細データセット開始 ----------
	Do Until xIntIdx_r > Ubound(xCSVData,2)
		For xIntIdx_c = 0 To Ubound(xCSVHeader,2)
			'数値判断
			If CLng(xCSVHeader(1,xIntIdx_c))=0 Then
				'文字列
				xStrCsv = xStrCsv & """" & xCSVData(xIntIdx_c,xIntIdx_r) & ""","
			Else
				'数値
				xStrCsv = xStrCsv & xCSVData(xIntIdx_c,xIntIdx_r) & ","
			End If
	    Next
		If (apFlg2) Then
			xStrCsv = xStrCsv & """e"","
		End If
	    xStrCsv = xStrCsv & VbNewLine
	    xIntIdx_r = xIntIdx_r + 1
	    Response.Write xStrCsv
	    Response.flush
		xStrCsv=""
	Loop
    
    Response.End

End Sub
%>