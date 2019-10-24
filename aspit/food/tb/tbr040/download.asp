<!-- download.asp Rev 12.3.15 -->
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
'*  更新履歴　　　: 2012/03/15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本 
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　  　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*                : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apMeisaiData()
Dim apStrSelTenpoIdx
Dim apCount1Name
Dim apCount2Name
Dim apCount3Name
Const STR_COUNT1_NAME = "ｶｳﾝﾄ1"
Const STR_COUNT2_NAME = "ｶｳﾝﾄ2"
Const STR_COUNT3_NAME = "ｶｳﾝﾄ3"
%>

<%
Function afDownLoad()
'************************************************************************
'*	関数名			: Function afDownLoad
'*	機能概要		: CSVﾀﾞｳﾝﾛｰﾄﾞ
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	Dim xSql
	Dim xStrHeadder(1,40)
	
	On Error Resume Next

	afDownLoad = False
	
    'データ取得時アクセスログの出力
    Call csWriteAccessLog("勤怠集計表（従業員）（csv）")

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = 99
		Exit Function
	End If
	
	If Not afGetCountName() Then
		apintErrorCd = 99
		Exit Function
	End If
	
	'ﾍｯﾀﾞｰ情報(自店舗分)
	xStrHeadder(0, 0)="企業CD"
	xStrHeadder(0, 1)="企業名"
	xStrHeadder(0, 2)="対象日付"
	xStrHeadder(0, 3)="店舗CD"
	xStrHeadder(0, 4)="店舗名"
	xStrHeadder(0, 5)="部署CD"
	xStrHeadder(0, 6)="部署名"
	xStrHeadder(0, 7)="区分"
	xStrHeadder(0, 8)="区分名"
	xStrHeadder(0, 9)="従業員CD"
	xStrHeadder(0, 10)="氏名"
	xStrHeadder(0, 11)="従業員区分"
	xStrHeadder(0, 12)="実労働時間"
	xStrHeadder(0, 13)="適用区分名"
	xStrHeadder(0, 14)="単価1時間"
	xStrHeadder(0, 15)="単価1"
	xStrHeadder(0, 16)="単価2時間"
	xStrHeadder(0, 17)="単価2"
	xStrHeadder(0, 18)="単価3時間"
	xStrHeadder(0, 19)="単価3"
	xStrHeadder(0, 20)="単価4時間"
	xStrHeadder(0, 21)="単価4"
	xStrHeadder(0, 22)="早出"
	xStrHeadder(0, 23)="時間外"
	xStrHeadder(0, 24)="深夜時間"
	xStrHeadder(0, 25)="深夜時間外"
	xStrHeadder(0, 26)="出勤日数"
	xStrHeadder(0, 27)="有給日数"
	xStrHeadder(0, 28)="欠勤日数"
	xStrHeadder(0, 29)=apCount1Name & "回数"
	xStrHeadder(0, 30)=apCount1Name & "金額"	
	xStrHeadder(0, 31)=apCount2Name & "回数"
	xStrHeadder(0, 32)=apCount2Name & "金額"
	xStrHeadder(0, 33)=apCount3Name & "回数"
	xStrHeadder(0, 34)=apCount3Name & "金額"
	xStrHeadder(0, 35)="ｶｳﾝﾄ金額合計"
	xStrHeadder(0, 36)="交通費"
	xStrHeadder(0, 37)="人件費"
	xStrHeadder(0, 38)="人件費累計"
	xStrHeadder(0, 39)="所属店舗CD"
	xStrHeadder(0, 40)="所属店舗名"
		
	xStrHeadder(1, 0)="1"
	xStrHeadder(1, 1)="0"
	xStrHeadder(1, 2)="0"
	xStrHeadder(1, 3)="1"
	xStrHeadder(1, 4)="0"
	xStrHeadder(1, 5)="1"
	xStrHeadder(1, 6)="0"
	xStrHeadder(1, 7)="0"
	xStrHeadder(1, 8)="0"
	xStrHeadder(1, 9)="1"
	xStrHeadder(1, 10)="0"
	xStrHeadder(1, 11)="0"
	xStrHeadder(1, 12)="1"
	xStrHeadder(1, 13)="1"
	xStrHeadder(1, 14)="1"
	xStrHeadder(1, 15)="1"
	xStrHeadder(1, 16)="1"
	xStrHeadder(1, 17)="1"
	xStrHeadder(1, 18)="1"
	xStrHeadder(1, 19)="1"
	xStrHeadder(1, 20)="1"
	xStrHeadder(1, 21)="1"
	xStrHeadder(1, 22)="1"
	xStrHeadder(1, 23)="1"
	xStrHeadder(1, 24)="1"
	xStrHeadder(1, 25)="1"
	xStrHeadder(1, 26)="1"
	xStrHeadder(1, 27)="1"
	xStrHeadder(1, 28)="1"
	xStrHeadder(1, 29)="1"
	xStrHeadder(1, 30)="1"
	xStrHeadder(1, 31)="1"
	xStrHeadder(1, 32)="1"
	xStrHeadder(1, 33)="1"
	xStrHeadder(1, 34)="1"
	xStrHeadder(1, 35)="1"
	xStrHeadder(1, 36)="1"
	xStrHeadder(1, 37)="1"
	xStrHeadder(1, 38)="1"
	xStrHeadder(1, 39)="1"
	xStrHeadder(1, 40)="0"
	
	'データ取得
	If Not afGetSTBKintaiSyukei() Then
		apintErrorCd = 99
		Exit Function
	End If

	'データ取得成功時アクセスログの出力
    Call csWriteAccessLogSuccess("勤怠集計表（従業員）（csv）")
	
	'CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出	
	Call asDownLoad(xStrHeadder,apMeisaiData,"kintaisyukei",False,False)
	
	'DB接続解除
	Call cfCloseDatabase()

	'正常終了
	afDownLoad = True
	
End Function

Function afGetCountName()
'************************************************************************
'*  関数名　　: Function afGetCountName() 
'*  機能概要　: ｶｳﾝﾄ名称の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

On Error Resume Next

	afGetCountName = False
	
	apStrSelTenpoIdx = Request("hidTenpoCd")
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ1名称,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ2名称,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ3名称"
	xSql = xSql & " FROM VM_店舗別勤怠設定"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & " (SELECT 企業CD,店舗CD"
	xSql = xSql & " FROM STB_勤怠集計表_従業員"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 ='" & Request("hidStrMakeDateTime") & "'"
	xSql = xSql & " AND サーバー名 ='" & apstrServerName & "'"
	xSql = xSql & " GROUP BY 企業CD,店舗CD) WKTBL"
	xSql = xSql & " ON"
	xSql = xSql & " VM_店舗別勤怠設定.企業CD = WKTBL.企業CD AND"
	xSql = xSql & " VM_店舗別勤怠設定.店舗CD = WKTBL.店舗CD"
	xSql = xSql & " GROUP BY VM_店舗別勤怠設定.ｶｳﾝﾄ1名称,VM_店舗別勤怠設定.ｶｳﾝﾄ2名称,VM_店舗別勤怠設定.ｶｳﾝﾄ3名称"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetCountName(download.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'該当データなし
			afGetCountName = SQL_DATA_NONE
			Exit Function
	End Select
	
	If xCnt = 1 Then
		apCount1Name = xData(0,0)
		apCount2Name = xData(1,0)
		apCount3Name = xData(2,0)
	Else
		apCount1Name = STR_COUNT1_NAME
		apCount2Name = STR_COUNT2_NAME
		apCount3Name = STR_COUNT3_NAME
	End If
	
	afGetCountName = True

End Function

Function afConvertDecimalToSexagesimalCsv(ByVal vDecimalTimeItem, ByVal vDecimalTimeItemName)
'************************************************************************
'*  関数名　　: Function afConvertDecimalToSexagesimalCsv()
'*  機能概要　: (CSV出力用)時間表示を10進法から60進法に変換するSQLを返却("."→":"変換有)
'*  引数　　　: vDecimalTimeItem:10進法の時間項目
'*  　　　　　: vDecimalTimeItemName:ASの項目名
'*  戻り値　　: 60進表示の変換SQL
'*  備考　　　:
'*  更新履歴　: Rev 15.9.3 新規作成 by 福岡
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " CASE WHEN " & vDecimalTimeItem & " IS NOT NULL THEN"
    xSql = xSql & "     REPLACE("
    xSql = xSql & "         LEFT("
    xSql = xSql & "             CONVERT(VARCHAR, " & cfConvertDecimalToSexagesimalSql(vDecimalTimeItem, vDecimalTimeItemName) & ")"
    xSql = xSql & "           , CHARINDEX('.'"
    xSql = xSql & "           , CONVERT(VARCHAR, " & cfConvertDecimalToSexagesimalSql(vDecimalTimeItem, vDecimalTimeItemName) & ")"
    xSql = xSql & "         ) + 2)"
    xSql = xSql & "     , '.', ':') "
    xSql = xSql & " ELSE '' END"

	If (vDecimalTimeItemName <> "") Then
		xSql = xSql & " as " & vDecimalTimeItemName & " "
	End If

    afConvertDecimalToSexagesimalCsv = xSql

End  Function

Function afGetSTBKintaiSyukei()
'************************************************************************
'*  関数名　　: Function afGetSTBKintaiSyukei() 
'*  機能概要　: 明細出力データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　: Rev 12.11.14 時間四捨五入表示 by 西野
'*	          : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　  　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xIdy
	Dim xKey
	Dim xData()
	
On Error Resume Next
	
	afGetSTBKintaiSyukei = False
	
	'CSVデータ抽出用SQL
	xSql = "SELECT"
	xSql = xSql & " STB_勤怠集計表_従業員.企業CDL, STB_勤怠集計表_従業員.企業名称L,"
	xSql = xSql & " STB_勤怠集計表_従業員.月度, STB_勤怠集計表_従業員.店舗CD,"
	xSql = xSql & " STB_勤怠集計表_従業員.店舗名称, STB_勤怠集計表_従業員.部署CD,"
	xSql = xSql & " STB_勤怠集計表_従業員.部署名称, STB_勤怠集計表_従業員.管理区分,"
	xSql = xSql & " STB_勤怠集計表_従業員.管理区分名称, STB_勤怠集計表_従業員.社員CD,"
	xSql = xSql & " STB_勤怠集計表_従業員.氏名,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.社員区分=0 THEN '社'"
	xSql = xSql & "   ELSE CASE WHEN STB_勤怠集計表_従業員.社員区分=1 THEN 'PA'"
	xSql = xSql & "   ELSE 'A' END END AS 従業員区分,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN CONVERT(VARCHAR, ROUND(STB_勤怠集計表_従業員.実労働時間応援,2,0))"
	xSql = xSql & "     ELSE CONVERT(VARCHAR, ROUND(STB_勤怠集計表_従業員.実労働時間,2,0)) END"
	xSql = xSql & " ELSE"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.実労働時間応援", "")
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.実労働時間", "") & " END END AS 実労働時間,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分=6 THEN"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.店舗CD <> STB_勤怠集計表_従業員.所属店舗CD THEN"
	xSql = xSql & "  '応援(入)' ELSE '応援(出)' END ELSE STB_勤怠集計表_従業員.適用区分名 END AS 適用区分名,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分=6 THEN CONVERT(VARCHAR, ROUND(STB_勤怠集計表_従業員.単価1時間応援,2,0))"
	xSql = xSql & "     ELSE CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.単価1時間,2,0)) END"
	xSql = xSql & " ELSE"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価1時間応援", "")
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価1時間", "") & " END END AS 単価1時間,"
	xSql = xSql & " STB_勤怠集計表_従業員.単価1,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分=6 THEN CONVERT(VARCHAR, ROUND(STB_勤怠集計表_従業員.単価2時間応援,2,0))"
	xSql = xSql & "     ELSE CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.単価2時間,2,0)) END"
	xSql = xSql & " ELSE"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価2時間応援", "")
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価2時間", "") & " END END AS 単価2時間,"
	xSql = xSql & " STB_勤怠集計表_従業員.単価2,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分=6 THEN CONVERT(VARCHAR, ROUND(STB_勤怠集計表_従業員.単価3時間応援,2,0))"
	xSql = xSql & "     ELSE CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.単価3時間,2,0)) END"
	xSql = xSql & " ELSE"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価3時間応援", "")
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価3時間", "") & " END END AS 単価3時間,"
	xSql = xSql & " STB_勤怠集計表_従業員.単価3,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分=6 THEN CONVERT(VARCHAR, ROUND(STB_勤怠集計表_従業員.単価4時間応援,2,0))"
	xSql = xSql & "     ELSE CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.単価4時間,2,0)) END"
	xSql = xSql & " ELSE"
	xSql = xSql & "   CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価4時間応援", "")
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.単価4時間", "") & " END END AS 単価4時間,"
	xSql = xSql & " STB_勤怠集計表_従業員.単価4,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.早出時間,2,0))"
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.早出時間", "") & " END AS 早出時間,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.残業時間,2,0))"
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.残業時間", "") & " END AS 残業時間,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.深夜時間,2,0))"
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.深夜時間", "") & " END AS 深夜時間,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.時間表示方法 = 1 THEN"
	xSql = xSql & "   CONVERT(VARCHAR,ROUND(STB_勤怠集計表_従業員.深夜残業時間,2,0))"
	xSql = xSql & "     ELSE " & afConvertDecimalToSexagesimalCsv("STB_勤怠集計表_従業員.深夜残業時間", "") & " END AS 深夜残業時間,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分=6 THEN STB_勤怠集計表_従業員.出勤日数応援 ELSE STB_勤怠集計表_従業員.出勤日数 END AS 出勤日数,"
	xSql = xSql & " STB_勤怠集計表_従業員.有休日数,"
	xSql = xSql & " STB_勤怠集計表_従業員.欠勤日数,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN NULL ELSE STB_勤怠集計表_従業員.ｶｳﾝﾄ1回数 END AS ｶｳﾝﾄ1回数,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN NULL ELSE STB_勤怠集計表_従業員.ｶｳﾝﾄ1金額 END AS ｶｳﾝﾄ1金額,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN NULL ELSE STB_勤怠集計表_従業員.ｶｳﾝﾄ2回数 END AS ｶｳﾝﾄ2回数,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN NULL ELSE STB_勤怠集計表_従業員.ｶｳﾝﾄ2金額 END AS ｶｳﾝﾄ2金額,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN NULL ELSE STB_勤怠集計表_従業員.ｶｳﾝﾄ3回数 END AS ｶｳﾝﾄ3回数,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN NULL ELSE STB_勤怠集計表_従業員.ｶｳﾝﾄ3金額 END AS ｶｳﾝﾄ3金額,"
	xSql = xSql & " STB_勤怠集計表_従業員.ｶｳﾝﾄ金額合計,"
	xSql = xSql & " STB_勤怠集計表_従業員.交通費,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN  ROUND(STB_勤怠集計表_従業員.人件費応援,0,1) ELSE ROUND(STB_勤怠集計表_従業員.人件費,0,1) END AS 人件費,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.適用区分 = 6 THEN  ROUND(STB_勤怠集計表_従業員.人件費累計応援,0,1) ELSE ROUND(STB_勤怠集計表_従業員.人件費累計,0,1) END AS 人件費累計,"
	xSql = xSql & " STB_勤怠集計表_従業員.所属店舗CD, STB_勤怠集計表_従業員.所属店舗名称,"
	xSql = xSql & apintScreenId & " AS 画面ID, " & Request("hidSort") & " AS ｿｰﾄ順,"
	xSql = xSql & " CASE WHEN STB_勤怠集計表_従業員.応援区分 < 2 THEN 0 ELSE 1 END AS 応援出力区分,"
	xSql = xSql & trim(apintOuenHyoji) & " AS 応援表示有無,"
	xSql = xSql & " Right('0000000'+convert(varchar,STB_勤怠集計表_従業員.企業CD),8)+"
	If CLng(Request("hidSort")) < 2 Then
		'店舗が改頁条件
		xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4) "
	Else
		If CLng(Request("hidSort")) > 3 Then
			' 管理区分が改頁条件
			xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4)+Right('0000'+convert(varchar,STB_勤怠集計表_従業員.部署CD),4)+Right('00'+convert(varchar,STB_勤怠集計表_従業員.管理区分),2) "
		Else
			' 部署が改頁条件"
			xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4)+Right('0000'+convert(varchar,STB_勤怠集計表_従業員.部署CD),4) "
		End If
	End If
	xSql = xSql & " AS 改ページキー,"
	xSql = xSql & " Right('       '+convert(varchar,STB_勤怠集計表_従業員.社員CD),8) AS 社員CD表示"
	xSql = xSql & " FROM STB_勤怠集計表_従業員 "
	xSql = xSql & " LEFT JOIN M_勤怠基本"
	xSql = xSql & " ON STB_勤怠集計表_従業員.企業CD = M_勤怠基本.企業CD"
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗部署設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = M_店舗部署設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = M_店舗部署設定.店舗CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.部署CD = M_店舗部署設定.部署CD "

	xSql = xSql & " WHERE STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.作成日時 = '" & Request("hidStrMakeDateTime") & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"

	xSql = xSql & " ORDER BY CASE WHEN STB_勤怠集計表_従業員.企業CD=" & SESSION("Wk_ComCD") & " THEN 0 ELSE STB_勤怠集計表_従業員.企業CD END"
	xSql = xSql & " , STB_勤怠集計表_従業員.店舗CD, 応援出力区分 "
	Select Case Request("hidSort")
		Case 0	'店舗(改頁), 従業員区分
			xSql = xSql & " , STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 1	'店舗(改頁), 従業員コード
			xSql = xSql & " , STB_勤怠集計表_従業員.社員CD "
		Case 2	'店舗, 部署(改頁), 従業員区分
			xSql = xSql & " , ISNULL(M_店舗部署設定.部署表示順,9999), STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 3	'店舗, 部署(改頁), 従業員コード
			xSql = xSql & " , ISNULL(M_店舗部署設定.部署表示順,9999), STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員CD "
		Case 4	'店舗, 部署, 管理区分(改頁), 従業員区分
			xSql = xSql & " , ISNULL(M_店舗部署設定.部署表示順,9999), STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 5	'店舗, 部署, 管理区分(改頁), 従業員コード
			xSql = xSql & " , ISNULL(M_店舗部署設定.部署表示順,9999), STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員CD "
	End Select
	
	Select Case cfMkArraySearchData(xSql,xCnt,apMeisaiData,False)
		Case SQL_NG
			'SQLエラー
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintErrCd = 0
			Exit Function
	End Select
	
	afGetSTBKintaiSyukei = True

End Function

Sub	asDownLoad(ByVal apStrHeader(), ByVal apStrData(), ByVal apstrFileNm, ByVal apFlg, ByVal apFlg2)
'************************************************************************
'*  関数名　　	: asDownLoad 
'*  機能概要　	: データダウンロード(csv)
'*  引数　　　	: apStrHeader :ヘッダ情報(二次元配列)
'*				:              1、3行目_ﾍｯﾀﾞｰ名称
'*				:              2、4行目_数値文字ﾌﾗｸﾞ(1:数値)
'*				: apStrData   :ダウンローどデータ(二次元配列)
'*				: apFlg       :文字列判定(true:有 false:無)
'*				: apstrFileNm :ダウンロードFile名
'*              : apFlg2      :最終レコード(e)ダウンロードの有無
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xStrCsv    
Dim xIntIdx_c
Dim xIntIdx_r

    'ダウンロード
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=" & apstrFileNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'データクリア
	xStrCsv = ""

	'ヘッダーセット
	For xIntIdx_c = 0 To Ubound(apStrHeader,2)
		xStrCsv = xStrCsv & """" & apStrHeader(0,xIntIdx_c) & ""","
	Next
	
	If (apFlg2) Then
		xStrCsv = xStrCsv & """最終行ﾌﾗｸﾞ"","
	End If
	xStrCsv = xStrCsv & VbNewLine
	
	'カウンタ初期化
	xIntIdx_r = 0
	Do Until xIntIdx_r > Ubound(apStrData,2)
		For xIntIdx_c = 0 To Ubound(apStrHeader,2)
			'数値判断
			If CLng(apStrHeader(1,xIntIdx_c))=0 Then
				'文字列
				If right(apStrHeader(0,xIntIdx_c),4)="食材CD" And Not(apStrData(xIntIdx_c,xIntIdx_r)="" Or isnull(apStrData(xIntIdx_c,xIntIdx_r))) Then
				'食材CD
					xStrCsv = xStrCsv & """[" & apStrData(xIntIdx_c,xIntIdx_r) & "]"","
				Else
				'その他				 
					xStrCsv = xStrCsv & """" & apStrData(xIntIdx_c,xIntIdx_r) & ""","
				End If
			Else
				'数値
				xStrCsv = xStrCsv & apStrData(xIntIdx_c,xIntIdx_r) & ","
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