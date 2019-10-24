<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	
	'--------------------------------------------------
	' 締年月取得処理
	'--------------------------------------------------
	'締年月取得
	If Not(afGetSimeNengetu()) Then
		Exit Sub
	End If

	
	'--------------------------------------------------
	' 締処理可否のチェック・備考の取得
	'--------------------------------------------------
	Call asCheckSimeKahi()
	
End Sub

Sub asCheckSimeKahi()
'************************************************************************
'*  関数名      : Sub asCheckSimeKahi()
'*  機能概要    : 締処理可否のチェック・備考の取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xStartDay
	Dim xEndDay
	Dim xSystemDay

	'終了日を取得
	Call csGetGetudoDate(apstrSimeNengetu, apintKessanDay, apintGatsudoFlg, xStartDay, xEndDay)

	'システム日付を取得
	xSystemDay = Left(cfSetDatetime(), 10)
	
	'未来日付チェック
	'終了日 >= システム日付の場合、"在庫締不可"
	apintSimeChk = P_CON_ZAIKO_SIME_OK
	If CLng(Replace(xEndDay, "/", "")) >= CLng(Replace(xSystemDay, "/", "")) Then
		apintSimeChk = P_CON_ZAIKO_SIME_NG
		Exit Sub
	End If
	
	'備考の取得
	apstrSyoriMsg = ""

	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = "SELECT"
	xSql = xSql & " [G_在庫締管理F].[処理ﾒｯｾｰｼﾞ]"
	xSql = xSql & " FROM [G_在庫締管理F]"
	xSql = xSql & " WHERE [G_在庫締管理F].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & "   AND [G_在庫締管理F].[締年月] = "
	xSql = xSql & "        ( "
	xSql = xSql & "         SELECT MAX(締年月) "
	xSql = xSql & "           FROM [G_在庫締管理F] "
	xSql = xSql & "          WHERE [G_在庫締管理F].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & "        ) "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCheckSimeKahi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = SQL_NG
		Exit Sub
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		apstrSyoriMsg = xTempTbl(0,0)
	End Select
	
	
End Sub
%>
