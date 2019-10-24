<!-- search_tenpo search_sql -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  モジュール名	: search_sql.asp
'*	版数			: 001
'*	機能概要		: 検索処理
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*					: Rev 11.12.14 閉店店舗対応処理変更 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apSearchTenpo_Houkou		'検索方向
Dim apSearchTenpo_DispMaxCnt	'表示件数
Dim apSearchTenpo_RcdNumber		'レコードナンバー
Dim apSearchTenpo_SortOrder		'表示順（1:業態CD、2:地区CD、3:店舗CD、(0:選択なし=店舗CD)）
Dim apSearchTenpo_ConfigStatus	'設定ステータス
Dim apSearchTenpo_GroupLink		'グループ列のリンク有無
Dim apSearchTenpo_TenpoCnt		'件数
Dim apSearchTenpo_TenpoTbl()	'検索結果データ
Dim apDebugFlg
	apDebugFlg = False

Function afSearchTenpo_GetTenpoList()
'************************************************************************
'*	関数名			: Function afSearchTenpo_GetTenpoList
'*	版数			: 001
'*	機能概要		: 店舗のリストを取得
'*	引数			: なし
'*  戻り値			: SQL_DATA_NONE : 検索結果なし
'*					: SQL_DATA_DEL  : 他ユーザによる削除
'*					: SQL_NG        : SQLエラー
'*					: その他        : 取得成功
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*					: Rev 11.12.14 閉店店舗対応処理変更 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xSearchType
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
Dim xNameType
Dim xStartDay
Dim objBASP
Dim xResult
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xSearchType		= Trim(CStr(Request("SearchType")))
	xKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	xCodeFrom		= Trim(CStr(Request("CodeFrom")))
	xCodeTo			= Trim(CStr(Request("CodeTo")))
	xCodeType		= CLng(Trim(CStr(Request("CodeType"))))
	xName			= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xNameType		= CLng(Trim(CStr(Request("NameType"))))
	apSearchTenpo_SortOrder		= CLng(Trim(CStr(Request("SortOrder"))))
	apSearchTenpo_ConfigStatus	= CLng(Trim(CStr(Request("ConfigStatus"))))
	apSearchTenpo_DispMaxCnt	= CLng(Trim(CStr(Request("DispMaxCnt"))))
	apSearchTenpo_Houkou		= CLng(Trim(CStr(Request("Houkou"))))
	apSearchTenpo_RcdNumber		= CLng(Trim(CStr(Request("RcdNumber"))))
	
	Set objBASP = Nothing
	
	agstrUserId		= CStr(Session("LogonID"))
	agstrKigyoCd	= CStr(Session("wk_ComCD"))
	apintFcKbn		= CLng(Right(Session("PROCID"),1))
	apintTenpoKbn	= 9

	'DB接続
	If Not(cfConnectDatabase) Then
		afSearchTenpo_GetTenpoList = SQL_NG
		Exit function
	End If

	'月度開始日を取得
	xStartDay = afGetGetsudoStartDate(xKigyoCd)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, xKigyoCd, agstrUserId, False) Then
		Call cfCloseDatabase
		afSearchTenpo_GetTenpoList = SQL_NG
		Exit function
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, xKigyoCd, agstrUserId, apintTenpoKbn, xStartDay, False) Then
		Call cfCloseDatabase
		afSearchTenpo_GetTenpoList = SQL_NG
		Exit function
	End If

	'グループ列のリンク有無
	If (xSearchType = "TMF590-2") And (apSearchTenpo_SortOrder = 1) Then
		apSearchTenpo_GroupLink = True
	Else
		apSearchTenpo_GroupLink = False
	End If
	
	xStr = afGetSql_SearchType(xKigyoCd, xCodeFrom, xCodeTo, xCodeType, xName, xNameType, xStartDay , xSearchType)
	Call asOutputDebugModeSqlLogTxt("afSearchTenpo_GetTenpoList(search_sql.asp)")
	
	'SQL実行
	xResult = cfSelectPageData_CPT(xStr, _
							Nothing, _
							apSearchTenpo_Houkou, _
							apSearchTenpo_DispMaxCnt, _
							apSearchTenpo_RcdNumber, _
							apSearchTenpo_TenpoCnt, _
							apSearchTenpo_TenpoTbl, _
							"afSearchTenpo_GetTenpoList(search_sql.asp)", _
							P_CON_LOG_NAME, _
							apDebugFlg)

	'DB切断
	Call cfCloseDatabase
	
	'結果返却
	afSearchTenpo_GetTenpoList = xResult
	
End Function

Function afGetSql_SearchType(xKigyoCd, xCodeFrom, xCodeTo, xCodeType, xName, xNameType, xStartDay , xSearchType)
'************************************************************************
'*	関数名			: Function afGetSql_SearchType
'*	版数			: 001
'*	機能概要		: それぞれのSearchTypeに応じた検索用SQLの作成
'*	引数			: なし
'*  戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*					: Rev 11.12.14 閉店店舗対応処理変更 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
	xStr =					"SELECT"
	xStr = xStr &			"  店舗.企業CD"
	xStr = xStr &			", 店舗.GPCD"
	xStr = xStr &			", 店舗.店舗CD"
	xStr = xStr &			", 店舗.名称"
	xStr = xStr &			", CASE WHEN 設定.店舗CD IS NULL THEN '　' ELSE '有' END AS 設定有無"
	xStr = xStr &			", 店舗.BREAK_CD"
	xStr = xStr &			", 店舗.BREAK_NM"
	xStr = xStr &			" FROM ("
	xStr = xStr &			"  SELECT M_店舗.企業CD"
	
	Select Case xSearchType
	Case "TMF590-1","TMF590-3","TMF590-4"
		xStr = xStr &			" , 0 AS GPCD"
	Case Else
		If apSearchTenpo_SortOrder = 1 Then
			xStr = xStr &		" , 業態CD AS GPCD"
		Else
			xStr = xStr &		" , 0 AS GPCD"
		End If
	End Select
	
	xStr = xStr &			" , M_店舗.店舗CD"
	xStr = xStr &			" , 店舗名称 AS 名称"
	Select Case apSearchTenpo_SortOrder
	Case 1
		Select Case xSearchType
		Case "TMF590-1","TMF590-3","TMF590-4"
			xStr = xStr &		" , 業態CD AS BREAK_CD"
			xStr = xStr &		" , (SELECT 業態名称 FROM M_業態"
			xStr = xStr &		"    WHERE M_業態.企業CD = M_店舗.企業CD"
			xStr = xStr &		"    AND M_業態.業態CD = M_店舗.業態CD) AS BREAK_NM"
		Case Else
			xStr = xStr &		" , 0 AS BREAK_CD"
			xStr = xStr &		" , '' AS BREAK_NM"
		End Select
	Case 2
		xStr = xStr &		" , 地区CD AS BREAK_CD"
		xStr = xStr &		" , (SELECT 地区名称 FROM M_地区"
		xStr = xStr &		"    WHERE M_地区.企業CD = M_店舗.企業CD"
		xStr = xStr &		"    AND M_地区.地区CD = M_店舗.地区CD) AS BREAK_NM"
	Case Else
		xStr = xStr &		" , 0 AS BREAK_CD"
		xStr = xStr &		" , '' AS BREAK_NM"
	End Select
	
	Select Case xSearchType
	Case "TMF590-1","TMF590-3","TMF590-4"
	Case Else
		xStr = xStr &			" , 0 AS 業態CD"
	End Select
	
	xStr = xStr &			"  FROM M_店舗"
	'--- 閉店店舗対応
	xStr = xStr &			" INNER JOIN"
	xStr = xStr &			"       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, xStartDay, agstrKigyoCd, 0)
	xStr = xStr &			"       ) WK_企業"
	xStr = xStr &			"    ON M_店舗.企業CD = WK_企業.企業CD"
	xStr = xStr &			"   AND M_店舗.店舗CD = WK_企業.店舗CD"
	xStr = xStr &			"  WHERE M_店舗.企業CD = " & xKigyoCd
	'店舗CD条件
	If xCodeType = 0 And xCodeFrom <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗CD = " & xCodeFrom
	End If
	If xCodeType = 1 And xCodeFrom <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗CD >= " & xCodeFrom
	End If
	If xCodeType = 1 And xCodeTo <> "" Then
		xStr = xStr &		"    AND M_店舗.店舗CD <= " & xCodeTo
	End If
	'店舗名称条件
	If xNameType = 0 And xName <> "" Then
		xStr = xStr &		"    AND 店舗名称 LIKE '%" & xName & "%'"
	End If
	If xNameType = 1 And xName <> "" Then
		xStr = xStr &		"    AND 店舗名称 = '" & xName & "'"
	End If
	If xNameType = 2 And xName <> "" Then
		xStr = xStr &		"    AND 店舗名称 LIKE '" & xName & "%'"
	End If
	If xNameType = 3 And xName <> "" Then
		xStr = xStr &		"    AND 店舗名称 LIKE '%" & xName & "'"
	End If
	
	'業態情報のUNION
	Select Case xSearchType
	Case "TMF590-1","TMF590-3","TMF590-4"
	Case Else
		If apSearchTenpo_SortOrder = 1 Then
			xStr = xStr &		" UNION"
			xStr = xStr &		"  SELECT 企業CD,業態CD AS GPCD,0 AS 店舗CD,業態名称 AS 名称,0 AS BREAK_CD,'' AS BREAK_NM,業態CD"
			xStr = xStr &		"  FROM M_業態"
			xStr = xStr &		"  WHERE M_業態.企業CD = " & xKigyoCd
			xStr = xStr &		"    AND EXISTS"
			xStr = xStr &		"  (SELECT 'X' FROM M_店舗"
			'--- 閉店店舗対応
			xStr = xStr &		" INNER JOIN"
			xStr = xStr &		"       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, xStartDay, agstrKigyoCd, 0)
			xStr = xStr &		"       ) WK_企業"
			xStr = xStr &		"    ON M_店舗.企業CD = WK_企業.企業CD"
			xStr = xStr &		"   AND M_店舗.店舗CD = WK_企業.店舗CD"
			xStr = xStr &		"   WHERE M_店舗.企業CD = M_業態.企業CD"
			xStr = xStr &		"    AND M_店舗.業態CD = M_業態.業態CD"
			'店舗CD条件
			If xCodeType = 0 And xCodeFrom <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗CD = " & xCodeFrom
			End If
			If xCodeType = 1 And xCodeFrom <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗CD >= " & xCodeFrom
			End If
			If xCodeType = 1 And xCodeTo <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗CD <= " & xCodeTo
			End If
			'店舗名称条件
			If xNameType = 0 And xName <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗名称 LIKE '%" & xName & "%'"
			End If
			If xNameType = 1 And xName <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗名称 = '" & xName & "'"
			End If
			If xNameType = 2 And xName <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗名称 LIKE '" & xName & "%'"
			End If
			If xNameType = 3 And xName <> "" Then
				xStr = xStr &	"    AND M_店舗.店舗名称 LIKE '%" & xName & "'"
			End If
			xStr = xStr &		" )"
		End If
	End Select
	
	xStr = xStr &			" UNION"
	xStr = xStr &			" SELECT 企業CD,0 AS GPCD,0 AS 店舗CD,'企業基本設定' AS 名称,0 AS BREAK_CD,'' AS BREAK_NM"

	Select Case xSearchType
	Case "TMF590-1","TMF590-3","TMF590-4"
	Case Else
		xStr = xStr & " , 0 AS 業態CD"
	End Select
	
	xStr = xStr &			"  FROM M_企業"
	xStr = xStr &			"  WHERE 企業CD = " & xKigyoCd
	xStr = xStr &			" ) AS 店舗"
	
	
	Select Case xSearchType
	Case "TMF590-1","TMF590-3","TMF590-4"
			Select Case xSearchType
			Case "TMF590-1"
				xStr = xStr &			" LEFT JOIN M_勤怠基本ｶｳﾝﾄ単価設定 AS 設定"
			Case "TMF590-3"
				xStr = xStr &			" LEFT JOIN (SELECT DISTINCT 企業CD, 店舗CD FROM M_勤怠ｺﾝﾄﾛｰﾙ) AS 設定"
			Case Else
				xStr = xStr &			" LEFT JOIN M_ﾀｲﾑﾚｺｰﾀﾞｰ AS 設定"
			End Select
		xStr = xStr &			"   ON 設定.企業CD = 店舗.企業CD"
		xStr = xStr &			"  AND 設定.店舗CD = 店舗.店舗CD"
	Case Else
		xStr = xStr &			" LEFT JOIN (SELECT 企業CD,CASE WHEN 店舗CD = 0 THEN 業態CD ELSE 0 END AS 業態CD,店舗CD "
		If( xSearchType = "TMF590-2" )Then
			xStr = xStr &			" FROM M_単価時間設定 "
		Else
			xStr = xStr &			" FROM M_勤怠ｼﾌﾄ時間帯設定 "
		End If
		xStr = xStr &			" GROUP BY 企業CD,業態CD,店舗CD) AS 設定"
		xStr = xStr &			"   ON 設定.企業CD = 店舗.企業CD"
		xStr = xStr &			"  AND 設定.業態CD = 店舗.業態CD"
		xStr = xStr &			"  AND 設定.店舗CD = 店舗.店舗CD"
	End Select

	'単価設定条件
	Select Case apSearchTenpo_ConfigStatus
	Case 1
		xStr = xStr &		" WHERE 設定.店舗CD IS NOT NULL"
	Case 2
		xStr = xStr &		" WHERE 設定.店舗CD IS NULL"
	Case Else
	End Select
	xStr = xStr &			" ORDER BY"
	xStr = xStr &			"  店舗.企業CD"
	
	Select Case xSearchType
	Case "TMF590-1","TMF590-3","TMF590-4"
		xStr = xStr &			", 店舗.BREAK_CD"
		xStr = xStr &			", 店舗.店舗CD"
	Case Else
		Select Case apSearchTenpo_SortOrder
		Case 1
			xStr = xStr &		", 店舗.GPCD"
		Case 2
			xStr = xStr &		", 店舗.BREAK_CD"
		Case Else
		End Select
		xStr = xStr &			", 店舗.店舗CD"
	End Select

	afGetSql_SearchType = xStr
End Function




Function afGetGetsudoStartDate(vKigyoCd)
'************************************************************************
'*	関数名			: Function afGetGetsudoStartDate
'*	版数			: 001
'*	機能概要		: 月度開始日を取得
'*	引数			: vKigyoCd：企業CD
'*  戻り値			: 月度開始日または今日の日付
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xMonth
Dim xStartDay
Dim xEndDay
Dim xResultCode
	
	afGetGetsudoStartDate = Format(Now, "yyyy/mm/dd")
	
	'SQL文
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetGetsudoStartDate(search_sql.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTempCnt, xTempTbl, "afGetGetsudoStartDate(search_sql.asp)", P_CON_LOG_NAME, apDebugFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), xStartDay, xEndDay)
		
		afGetGetsudoStartDate = xStartDay
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
   		Exit Function
    End Select
	
End Function
%>
