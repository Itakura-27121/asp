<!-- meisai_ajax_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'ajax処理用
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim aplngDisplayShiiresakiCode		'表示仕入先CD
	Dim aplngDisplayShiiresakiCodeCnt	'表示仕入先CD件数
	Dim aparrDisplayShiiresakiCodeTbl()	'表示仕入先CD配列
	Dim apintDisplaySelectionFlag	'表示選択状態
	Dim apstrSourceId				'イベント起動元ID
	Dim apblnShowShiiresakiHeader	'仕入先ヘッダ表示要否
	Dim apstrDisplayKigyoCode		'表示企業CD
	Dim apstrDisplayKigyoName		'表示企業名称
	'検索画面から引継
	Dim aplngKigyoCd				'企業CD
	Dim apstrShiiresakiCodeFrom		'仕入先コード(From)
	Dim apstrShiiresakiCodeTo		'仕入先コード(To)
	Dim apstrShiiresakiCode			'仕入先コード(複数)
	Dim apintShiiresakiCodeMethod	'仕入先コード(指定条件)
	Dim apstrShiiresakiName			'仕入先名
	Dim apstrLastUpdateDate			'最終更新日
	Dim apintToriatsukaiKubun		'取扱食材
	Dim apstrShokuzaiCodeFrom		'食材コード(From)
	Dim apstrShokuzaiCodeTo			'食材コード(To)
	Dim apstrShokuzaiCode			'食材コード(複数)
	Dim apintShokuzaiCodeMethod		'食材コード(指定条件)
	Dim apstrShokuzaiName			'食材名
	Dim apstrKikaku					'規格
	Dim apintDaiBunrui				'大分類
	Dim apintChuBunrui				'中分類
	Dim apintShoBunrui				'小分類
	Dim apintRegistStatus			'登録状況
	Dim apintDisplayCount			'表示件数
	Dim apintDisplayPattern			'表示パターン
	Dim apintDisplayCodeType		'表示食材コード
	Dim apstrKijunDate				'基準日


Function afDeleteWork()
'************************************************************************
'*  関数名      : Function afDeleteWork
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xFlg
	Dim xRcdCount
	
	afDeleteWork = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTM_仕入先発注_オーダーブック] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 25.1.24  help-13182 オーダーブックのアクセス集中エラー by 吉村
'************************************************************************
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch = False
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrShiiresakiCodeFrom		= cfRequestToCStr("strShiiresakiCodeFrom")
	apstrShiiresakiCodeTo		= cfRequestToCStr("strShiiresakiCodeTo")
	apstrShiiresakiCode			= Replace(Replace(cfRequestToCStr("strShiiresakiCode"), vbCrLf, vbLf), vbCr, vbLf)
	apintShiiresakiCodeMethod	= cfRequestToCInt("intShiiresakiCodeMethod", P_CON_SHITEI_METHOD_VALUE)
	apstrShiiresakiName			= Trim(cfRequestToCStrWithBASP("strShiiresakiName", objBASP))
	apstrLastUpdateDate			= cfRequestToCStr("strLastUpdateDate")
	apintToriatsukaiKubun		= cfRequestToCInt("intToriatsukaiKubun", P_CON_TORIATSUKAI_KUBUN_CURRENT)
	apstrShokuzaiCodeFrom		= cfRequestToCStr("strShokuzaiCodeFrom")
	apstrShokuzaiCodeTo			= cfRequestToCStr("strShokuzaiCodeTo")
	apstrShokuzaiCode			= Replace(Replace(cfRequestToCStr("strShokuzaiCode"), vbCrLf, vbLf), vbCr, vbLf)
	apintShokuzaiCodeMethod		= cfRequestToCInt("intShokuzaiCodeMethod", P_CON_SHITEI_METHOD_VALUE)
	apstrShokuzaiName			= Trim(cfRequestToCStrWithBASP("strShokuzaiName", objBASP))
	apstrKikaku					= Trim(cfRequestToCStrWithBASP("strKikaku", objBASP))
	apintDaiBunrui				= cfRequestToCInt("intDaiBunrui", 0)
	apintChuBunrui				= cfRequestToCInt("intChuBunrui", 0)
	apintShoBunrui				= cfRequestToCInt("intShoBunrui", 0)
	apintRegistStatus			= cfRequestToCInt("intRegistStatus", P_CON_REGIST_STATUS_ALL)
	apstrKijunDate				= cfRequestToCStr("strKijunDate")
	Set objBASP = Nothing
	If apblnConst_DebugMode Then
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "aplngKigyoCd=" & aplngKigyoCd, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShiiresakiCodeFrom=" & apstrShiiresakiCodeFrom, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShiiresakiCodeTo=" & apstrShiiresakiCodeTo, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShiiresakiCode=" & apstrShiiresakiCode, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintShiiresakiCodeMethod=" & apintShiiresakiCodeMethod, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShiiresakiName=" & apstrShiiresakiName, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrLastUpdateDate=" & apstrLastUpdateDate, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintToriatsukaiKubun=" & apintToriatsukaiKubun, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShokuzaiCodeFrom=" & apstrShokuzaiCodeFrom, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShokuzaiCodeTo=" & apstrShokuzaiCodeTo, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShokuzaiCode=" & apstrShokuzaiCode, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintShokuzaiCodeMethod=" & apintShokuzaiCodeMethod, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrShokuzaiName=" & apstrShokuzaiName, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrKikaku=" & apstrKikaku, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintDaiBunrui=" & apintDaiBunrui, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintChuBunrui=" & apintChuBunrui, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintShoBunrui=" & apintShoBunrui, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintRegistStatus=" & apintRegistStatus, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintDisplayCount=" & apintDisplayCount, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintDisplayPattern=" & apintDisplayPattern, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apintDisplayCodeType=" & apintDisplayCodeType, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", "apstrKijunDate=" & apstrKijunDate, apblnConst_DebugMode)
	End If
On Error GoTo 0
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTM_仕入先発注_オーダーブック]"
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[表示順]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[表示仕入先CD]"
	xSql = xSql & ",[表示仕入先名称]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[仕入先食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[選択フラグ]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[オーダーブック表示備考]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[個別直倉区分]"
	xSql = xSql & ",[発注入力時表示備考]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",ROW_NUMBER() OVER (ORDER BY TMP.発注先仕入先CD, TMP.[仕入先食材CD]) AS 表示順"
	xSql = xSql & ",TMP.発注先仕入先CD"
	xSql = xSql & ",ISNULL([取引仕入先自社管理CD], TMP.発注先仕入先CD) AS 表示仕入先CD"
	xSql = xSql & ",ISNULL([M_仕入先].[仕入先名称], '') AS 表示仕入先名称"
	xSql = xSql & ",TMP.[仕入先食材CD]"
	xSql = xSql & ",TMP.[食材名] AS 仕入先食材名称"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	xSql = xSql & ",TMP.選択フラグ"
	xSql = xSql & ",TMP.出力順"
	xSql = xSql & ",TMP.企業食材CD"
	xSql = xSql & ",TMP.オーダーブック表示備考"
	xSql = xSql & ",TMP.[直倉区分]"
	xSql = xSql & ",TMP.個別直倉区分"
	xSql = xSql & ",TMP.[発注入力時表示備考]"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [M_業者食材].*"
	xSql = xSql & ",CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ? THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END AS 発注先仕入先CD"
	Call xParameterList.AddVarchar(apstrKijunDate, 10)		'新発注先仕入先開始日, varchar(10)
	xSql = xSql & ",[M_仕入先発注_オーダーブック].[仕入先食材CD] AS オーダーブック仕入先食材CD"
	xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[選択フラグ], 0) AS 選択フラグ"
	xSql = xSql & ",[M_仕入先発注_オーダーブック].[出力順] AS 出力順"
	xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[企業食材CD], '') AS 企業食材CD"
	xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[オーダーブック表示備考], '') AS オーダーブック表示備考"
	xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[個別直倉区分], 0) AS 個別直倉区分"
	xSql = xSql & " FROM [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先発注_オーダーブック].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		'企業CD, numeric(8,0)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = TMP.発注先仕入先CD"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD] = TMP.[仕入先CD]"
	xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = TMP.発注先仕入先CD"
	xSql = xSql & " WHERE TMP.[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8,0)
	Select Case apintShiiresakiCodeMethod
	Case P_CON_SHITEI_METHOD_VALUE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL([取引仕入先自社管理CD], CONVERT(Varchar, TMP.発注先仕入先CD)) = ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL([取引仕入先自社管理CD], CONVERT(Varchar, TMP.発注先仕入先CD)) LIKE ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_RANGE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL([取引仕入先自社管理CD], CONVERT(Varchar, TMP.発注先仕入先CD)) >= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
		If apstrShiiresakiCodeTo <> "" Then
			xSql = xSql & " AND ISNULL([取引仕入先自社管理CD], CONVERT(Varchar, TMP.発注先仕入先CD)) <= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_MULTIPLE
		If apstrShiiresakiCode <> "" Then
			xArray = Split(apstrShiiresakiCode, vbLf)
			xSql = xSql & " AND ISNULL([取引仕入先自社管理CD], CONVERT(Varchar, TMP.発注先仕入先CD)) IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'仕入先食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrShiiresakiName <> "" Then
		xSql = xSql & " AND ([M_仕入先].[仕入先名称] LIKE ? OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? OR [M_仕入先].[仕入先略称] LIKE ?)"
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先ｶﾅ名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先略称, varchar(30)
	End If
	If apstrLastUpdateDate <> "9999/99/99" Then
		xSql = xSql & " AND TMP.[更新日付] >= ?"
		Call xParameterList.AddVarchar(apstrLastUpdateDate, 19)	'更新日付, varchar(19)
	End If
	Select Case apintToriatsukaiKubun
	Case P_CON_TORIATSUKAI_KUBUN_CURRENT	'取扱中
		xSql = xSql & " AND TMP.[取扱終了日] > ?"
		Call xParameterList.AddVarchar(apstrKijunDate, 10)	'取扱終了日, varchar(10)
	Case P_CON_TORIATSUKAI_KUBUN_DISCON		'取扱終了
		xSql = xSql & " AND TMP.[取扱終了日] <= ?"
		Call xParameterList.AddVarchar(apstrKijunDate, 10)	'取扱終了日, varchar(10)
	End Select
	Select Case apintShokuzaiCodeMethod
	Case P_CON_SHITEI_METHOD_VALUE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND TMP.[仕入先食材CD] = ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND TMP.[仕入先食材CD] LIKE ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'仕入先食材CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_RANGE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND TMP.[仕入先食材CD] >= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD, varchar(20)
		End If
		If apstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND TMP.[仕入先食材CD] <= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)	'仕入先食材CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_MULTIPLE
		If apstrShokuzaiCode <> "" Then
			xArray = Split(apstrShokuzaiCode, vbLf)
			xSql = xSql & " AND TMP.[仕入先食材CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'仕入先食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrShokuzaiName <> "" Then
		xSql = xSql & " AND (TMP.[食材名] LIKE ? OR TMP.[食材ｶﾅ名] LIKE ?)"
		Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)	'食材名, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)	'食材ｶﾅ名, varchar(50)
	End If
	If apstrKikaku <> "" Then
		xSql = xSql & " AND TMP.[規格] LIKE ?"
		Call xParameterList.AddVarchar("%" & apstrKikaku & "%", 22)	'規格, varchar(20)
	End If
	If apintDaiBunrui <> 0 Then
		xSql = xSql & " AND TMP.[大分類CD] = ?"
		Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)	'大分類CD, numeric(4, 0)
	End If
	If apintChuBunrui <> 0 Then
		xSql = xSql & " AND TMP.[中分類CD] = ?"
		Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)	'中分類CD, numeric(4, 0)
	End If
	If apintShoBunrui <> 0 Then
		xSql = xSql & " AND TMP.[小分類CD] = ?"
		Call xParameterList.AddNumeric(apintShoBunrui, 4, 0)	'小分類CD, numeric(4, 0)
	End If
	Select Case apintRegistStatus
	Case P_CON_REGIST_STATUS_REGISTERED
		xSql = xSql & " AND TMP.オーダーブック仕入先食材CD IS NOT NULL"
	Case P_CON_REGIST_STATUS_NONE
		xSql = xSql & " AND TMP.オーダーブック仕入先食材CD IS NULL"
	End Select
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xintKeyOrder			'表示順
	Dim xintSelectionFlag		'選択フラグ
	Dim xstrSortOrder			'出力順
	Dim xstrKigyoShokuzaiCd		'企業食材CD
	Dim xstrBikou				'オーダーブック表示備考
	Dim xintChokuKuraKubunSP	'個別直倉区分
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim objBASP
	Dim xArray
	Dim xIdx
	
	afUpdateWork_Input = False
	
	Set objBASP = Server.CreateObject("BASP21")
	xArray = Split(cfRequestToCStr("arrKeyOrder"), ",")
	
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xArray)
		On Error Resume Next
		xintKeyOrder			= Trim(xArray(xIdx))
		xintSelectionFlag		= cfRequestToCInt("intSelectionFlag_" & xintKeyOrder, 0)
		xstrSortOrder			= cfNullToDefault(cfRequestToCStr("intSortOrder_" & xintKeyOrder), Null)
		xstrKigyoShokuzaiCd		= cfRequestToCStr("strKigyoShokuzaiCd_" & xintKeyOrder)
		xstrBikou				= cfRequestToCStrWithBASP("strBikou_" & xintKeyOrder, objBASP)
		xintChokuKuraKubunSP	= cfRequestToCInt("intChokuKuraKubunSP_" & xintKeyOrder, P_CON_CHOKU_KURA_KUBUN_DEFAULT)
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdateWork_Input(meisai_ajax_vbs.asp):" & Err.Description, "Error", apstrLogName)
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Set objBASP = Nothing
			Exit Function
		End If
		On Error GoTo 0
		
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WTM_仕入先発注_オーダーブック] SET"
		xSql = xSql & " [選択フラグ] = ?"
		Call xParameterList.AddNumeric(xintSelectionFlag, 1, 0)		'選択フラグ, numeric(1, 0)
		xSql = xSql & ",[出力順] = ?"
		Call xParameterList.AddNumeric(xstrSortOrder, 8, 0)			'表示順, numeric(8, 0)
		xSql = xSql & ",[企業食材CD] = ?"
		Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
		xSql = xSql & ",[オーダーブック表示備考] = ?"
		Call xParameterList.AddVarchar(xstrBikou, 100)				'オーダーブック表示備考, varchar(100)
		xSql = xSql & ",[個別直倉区分] = ?"
		Call xParameterList.AddNumeric(xintChokuKuraKubunSP, 4, 0)	'個別直倉区分, numeric(1, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [表示順] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
		Call xParameterList.AddNumeric(xintKeyOrder, 8, 0)		'表示順, numeric(8, 0)
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Set objBASP = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	Set objBASP = Nothing
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_仕入先発注_オーダーブック] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WTM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & ",[WTM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & ",[WTM_仕入先発注_オーダーブック].[表示順]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WTM_仕入先発注_オーダーブック].[表示仕入先名称]"
	xSql = xSql & ",[WTM_仕入先発注_オーダーブック].[表示仕入先CD]"
	xSql = xSql & ",[WTM_仕入先発注_オーダーブック].[発注先仕入先CD]"
	xSql = xSql & ",[WTM_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ",[WTM_仕入先発注_オーダーブック].[表示順]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WTM_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [WTM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	If aplngDisplayShiiresakiCode > 0 Then
		xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngDisplayShiiresakiCode, 8, 0)	'発注先仕入先CD, numeric(8, 0)
	End If
	If apintDisplaySelectionFlag <> P_CON_DISPLAY_SELECTION_FLAG_ALL Then
		xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[選択フラグ] = ?"
		Call xParameterList.AddNumeric(apintDisplaySelectionFlag, 1, 0)	'選択フラグ, numeric(1, 0)
	End If
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTM_仕入先発注_オーダーブック].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTM_仕入先発注_オーダーブック].[作成日時]"
	xSql = xSql & " AND TMP.[表示順] = [WTM_仕入先発注_オーダーブック].[表示順]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(表示用企業CD＆名称取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業自社管理CD], [M_企業仕入先].[企業CD])"
	xSql = xSql & ",[M_企業].[企業名称]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND [M_企業仕入先].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業自社管理CD…Varchar(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetWorkDataList(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		apstrDisplayKigyoCode = xTempTbl(0,0)
		apstrDisplayKigyoName = xTempTbl(1,0)
	End Select
	xParameterList.Clear()
	
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示対象仕入先リスト取得)
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [発注先仕入先CD]"
	xSql = xSql & ",[表示仕入先名称]"
	xSql = xSql & " FROM [WTM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " ORDER BY [発注先仕入先CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngDisplayShiiresakiCodeCnt, aparrDisplayShiiresakiCodeTbl, _
										  "afGetWorkDataList(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrDisplayShiiresakiCodeTbl
		aplngDisplayShiiresakiCodeCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	xParameterList.Clear()
	
	
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [表示順]"					'0
	xSql = xSql & ",[発注先仕入先CD]"			'1
	xSql = xSql & ",[表示仕入先CD]"				'2
	xSql = xSql & ",[表示仕入先名称]"			'3
	xSql = xSql & ",[仕入先食材CD]"				'4
	xSql = xSql & ",[仕入先食材名称]"			'5
	xSql = xSql & ",[規格]"						'6
	xSql = xSql & ",[入数]"						'7
	xSql = xSql & ",[選択フラグ]"				'8
	xSql = xSql & ",[出力順]"					'9
	xSql = xSql & ",[企業食材CD]"				'10
	xSql = xSql & ",[オーダーブック表示備考]"	'11
	xSql = xSql & ",[直倉区分]"					'12
	xSql = xSql & ",[個別直倉区分]"				'13
	xSql = xSql & ",[発注入力時表示備考]"		'14
	xSql = xSql & ",[行番号]"					'15
	xSql = xSql & " FROM [WTM_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)	'行番号, numeric(8, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)		'行番号, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [更新日付] > ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD…Varchar(8, 0)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付, varchar(19)
	
	afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afDeleteMasterTable()
'************************************************************************
'*  関数名      : Function afDeleteMasterTable
'*  機能概要    : [M_仕入先発注_オーダーブック]の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteMasterTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [M_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [WTM_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [WTM_仕入先発注_オーダーブック].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[作成日時] = ?"
	xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD…Varchar(8, 0)
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMasterTable(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteMasterTable = True
	
End Function


Function afInsertMasterTable()
'************************************************************************
'*  関数名      : Function afInsertMasterTable
'*  機能概要    : [M_仕入先発注_オーダーブック]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertMasterTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_仕入先発注_オーダーブック] "
	xSql = xSql & "([仕入先CD]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[選択フラグ]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[オーダーブック表示備考]"
	xSql = xSql & ",[個別直倉区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS 仕入先CD"
	xSql = xSql & ",? AS 企業CD"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD…Varchar(8, 0)
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[選択フラグ]"
	xSql = xSql & ",[出力順]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[オーダーブック表示備考]"
	xSql = xSql & ",[個別直倉区分]"
	xSql = xSql & ",? AS ﾕｰｻﾞID"
	xSql = xSql & ",? AS 更新日付"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrLastUpdateDate, 19)			'更新日付, varchar(19)
	xSql = xSql & " FROM [WTM_仕入先発注_オーダーブック]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMasterTable(meisai_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afInsertMasterTable = True
	
End Function
%>
