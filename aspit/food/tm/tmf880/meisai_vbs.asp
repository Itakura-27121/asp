<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	Dim apintHaisoPatternCnt    ''配送ﾊﾟﾀｰﾝCD
	Dim apstrHaisoPatternData() ''配送ﾊﾟﾀｰﾝCD
	
	
	
	'--------------------------------------------------
	'【tmf880】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	
	'--------------------------------------------------
	'【tmf880】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit sub
	End If
	
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If
	
	'部門リストの存在チェック
	If Not cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "部門リストなし", apblnConst_DebugMode)
	End If
	
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "科目リストなし", apblnConst_DebugMode)
	End If
	
	'配送ﾊﾟﾀｰﾝCDの存在チェックを追加すること ############
	
	
	'--------------------------------------------------
	'【tmf880】検索条件表示用データを取得
	'--------------------------------------------------
	
	'配送ﾊﾟﾀｰﾝCD
	xSql = " SELECT 0 配送ﾊﾟﾀｰﾝCD,'基本配送' 配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " FROM M_配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 企業CD =" & aplngKigyoCd
	
	xSql = xSql & " UNION"
	
	xSql = xSql & " SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY 配送ﾊﾟﾀｰﾝCD"
	
	select case cfMkArraySearchData(xSql,apintHaisoPatternCnt,apstrHaisoPatternData,false)
	'エラー
	case SQL_NG
		apintDefault_ErrCd = 99
		Exit Sub
	'検索データ無し
	case SQL_DATA_NONE
		apintDefault_ErrCd = 99
		Exit Sub
	end select
	
	
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [企業CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(0, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(100, 8, 0)		'企業CD:Numeric(8, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_KigyoListCnt, aparrMeisai_KigyoList, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
		If apblnConst_DebugMode Then
			'[L_ﾛｸﾞ]にログデータを登録してみる（パラメータ化クエリ対応版）
			Call csInsLog_Param(0, xSql, xParameterList, apintMeisai_KigyoListCnt)
		End If
	End Select
	Set xParameterList = Nothing
	
End Sub
%>
