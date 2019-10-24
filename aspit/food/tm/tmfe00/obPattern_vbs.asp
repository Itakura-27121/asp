<!-- obPattern_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintObMeisai_CountSelected		'選択状態の件数
	Dim apintObMeisai_MaxCount			'データ表示件数
	Dim aplngObMeisai_RcdNumber			'データレコード位置
	Dim apintObMeisai_RcdCount			'データ数
	Dim apstrObMeisai_ListTbl()			'データリスト
	Dim apintObMeisai_SearchResult		'データ検索結果
	Dim apintObMeisai_ErrorMessage		'固有エラーメッセージ
	'(レイヤ用・引継情報等)
	Dim apintObPatternDetail_Idx					'行INDEX
	Dim apstrObPatternDetail_PatternId				'パターンID
	Dim apstrObPatternDetail_HacchuBunruiTani		'発注分類単位
	Dim apstrObPatternDetail_HacchuBunruiTaniName	'発注分類単位名称
	Dim apintObPatternDetail_GyotaiTenpoCd			'業態店舗CD
	Dim apstrObPatternDetail_GyotaiTenpoName		'業態店舗名称
	Dim apintObPatternDetail_HacchuBunruiCd			'発注分類CD
	Dim apstrObPatternDetail_HacchuBunruiName		'発注分類名称
	Dim apintObPatternDetail_SupportTani			'支援単位
	Dim apintObPatternDetail_SupportPattern			'支援パターン
	Dim apintObPatternDetail_RegistMethod			'登録方法
	Dim apstrObPatternDetail_SupportPatternName		'登録支援パターン名称
	Dim apstrObPatternDetail_UpdateConfirmMessage	'確認メッセージ
	'(レイヤ用・画面入力)
	Dim apintObPatternDetail_MenuCodeShiteiMethod	'メニューコード指定条件
	Dim apstrObPatternDetail_MenuCodeFrom			'メニューコードFrom
	Dim apstrObPatternDetail_MenuCodeTo				'メニューコードTo
	Dim apstrObPatternDetail_MenuName				'メニュー名称
	Dim apintObPatternDetail_RecipeUpdDateShitei	'レシピ更新日
	Dim apintObPatternDetail_AvailableMenu			'利用可能メニュー
	Dim apintObPatternDetail_DeleteJyoken			'削除条件
	Dim apstrObPatternDetail_DeleteJyokenKikan		'削除条件期間
	Dim apstrObPatternDetail_TaishoKikan			'実績データ対象期間
	Dim apstrObPatternDetail_MenuCode				'メニューコード複数
	Dim apstrObPatternDetail_MenuGroup				'メニューグループ
	Dim apstrObPatternDetail_MenuBumon				'メニュー部門
	Dim apstrObPatternDetail_MenuBunrui1			'メニュー分類１
	Dim apstrObPatternDetail_MenuBunrui2			'メニュー分類２
	Dim apstrObPatternDetail_Bumon					'部門
	Dim apstrObPatternDetail_Shiiresaki				'仕入先
	Dim apstrObPatternDetail_DaiBunrui				'食材大分類
	Dim apstrObPatternDetail_ChuBunrui				'食材中分類
	
Sub asInitialize_ObMeisai()
'************************************************************************
'*  関数名      : Function asInitialize_ObMeisai() 
'*  機能概要    : ＯＢ登録パターン明細画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	'検索部の初期処理を呼び出す
	Call asInitialize_Search()
	
	Call csOutputLogDebug("asInitialize_ObMeisai(obPattern_vbs.asp)", "ＯＢ登録パターン明細画面・初期処理", apblnConst_DebugMode)
	
	'--------------------------------------------------
	'【tmfe00】前画面からの引継値を取得
	'--------------------------------------------------
	'検索画面項目
	apstrSearch_RecipeUpdateDate	= afFormatDate(cfRequestToCStr("selRecipeUpdateDate_Y"), cfRequestToCStr("selRecipeUpdateDate_M"), cfRequestToCStr("selRecipeUpdateDate_D"))
	apstrSearch_MenuKikanF			= afFormatDate(cfRequestToCStr("selMenuKikanF_Y"), cfRequestToCStr("selMenuKikanF_M"), cfRequestToCStr("selMenuKikanF_D"))
	apstrSearch_MenuKikanT			= afFormatDate(cfRequestToCStr("selMenuKikanT_Y"), cfRequestToCStr("selMenuKikanT_M"), cfRequestToCStr("selMenuKikanT_D"))
	'ＯＢ登録パターン明細画面固有
	apintObMeisai_MaxCount			= cfRequestToCInt("selDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	
	'--------------------------------------------------
	' 【tmfe00】ＯＢ登録パターン明細画面表示用データを取得
	'--------------------------------------------------
	apintObMeisai_SearchResult = afSelectList_ObMeisai(apintSearch_HacchuBunruiTani, _
													   apintSearch_SupportTani, _
													   apintSearch_GyotaiTenpoCd, _
													   apintSearch_HacchuBunruiCd, _
													   0, _
													   apintObMeisai_MaxCount, _
													   aplngObMeisai_RcdNumber, _
													   apintObMeisai_RcdCount, _
													   apstrObMeisai_ListTbl, _
													   apstrLogName)
	
End Sub

Function afSelectList_ObMeisai(ByVal vintHacchuBunruiTani, ByVal vintSupportTani, ByVal vintGyotaiTenpoCd, ByVal vintHacchuBunruiCd, _
							   ByVal vintPageHoukou, ByVal vintMaxCount, ByRef rlngRcdNumber, ByRef rintRcdCount, ByRef rstrListTbl(), ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectList_ObMeisai()
'*  機能概要    : ＯＢ登録パターン明細画面の明細データ取得処理
'*  引数        : ByVal vintHacchuBunruiTani : 発注分類設定単位(IN)
'*              : ByVal vintSupportTani      : 支援単位(IN)
'*              : ByVal vintGyotaiTenpoCd    : 業態店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd   : 発注分類CD(IN)
'*              : ByVal vintPageHoukou       : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vintMaxCount         : データ表示件数(IN)
'*              : ByRef rlngRcdNumber        : データレコード位置(IN/OUT)
'*              : ByRef rintRcdCount         : データ数(OUT)
'*              : ByRef rstrListTbl          : データリスト(OUT)
'*              : ByVal vstrLogName          : ログ名称(IN)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " 発注分類.[発注分類CD]"
	xSql = xSql & ",発注分類.[発注分類名称]"
	If vintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",発注分類.[業態CD] AS 業態店舗CD"
		xSql = xSql & ",[M_業態].[業態名称] AS 業態店舗名称"
	Else
		xSql = xSql & ",発注分類.[店舗CD] AS 業態店舗CD"
		xSql = xSql & ",WK_店舗.[店舗名称] AS 業態店舗名称"
	End If
	xSql = xSql & ",ISNULL(パターン.ﾊﾟﾀｰﾝID, 0) AS パターンID"
	If vintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " FROM [M_業態発注分類] AS 発注分類 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
		xSql = xSql & " ON [M_業態].[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND [M_業態].[業態CD] = 発注分類.[業態CD]"
	Else
		xSql = xSql & " FROM [M_発注分類] AS 発注分類 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " ON WK_店舗.企業CD = 発注分類.[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = 発注分類.[店舗CD]"
	End If
	xSql = xSql & " LEFT JOIN [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS パターン WITH(NOLOCK)"
	xSql = xSql & " ON パターン.[企業CD] = 発注分類.[企業CD]"
	xSql = xSql & " AND パターン.[発注分類設定単位] = ?"
	Call xParameterList.AddNumeric(vintHacchuBunruiTani, 1, 0)		'発注分類設定単位…Numeric(1, 0)
	If vintSupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
		If vintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND パターン.[業態店舗CD] = 発注分類.[業態CD]"
		Else
			xSql = xSql & " AND パターン.[業態店舗CD] = 発注分類.[店舗CD]"
		End If
	Else
		xSql = xSql & " AND パターン.[業態店舗CD] = 0"
	End If
	xSql = xSql & " AND パターン.[発注分類CD] = 発注分類.[発注分類CD]"
	xSql = xSql & " WHERE 発注分類.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
	If vintSupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL And vintGyotaiTenpoCd > 0 Then
		If vintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND 発注分類.[業態CD] = ?"
		Else
			xSql = xSql & " AND 発注分類.[店舗CD] = ?"
		End If
		Call xParameterList.AddNumeric(vintGyotaiTenpoCd, 4, 0)		'業態店舗CD…Numeric(4, 0)
	End If
	If vintHacchuBunruiCd > 0 Then
		xSql = xSql & " AND 発注分類.[発注分類CD] = ?"
		Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	End If
	If vintSupportTani = P_CON_SUPPORT_TANI_COMMON Then
		xSql = xSql & " AND NOT EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_OB作成支援登録ﾊﾟﾀｰﾝ].[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ].[発注分類設定単位] = ?"
		Call xParameterList.AddNumeric(vintHacchuBunruiTani, 1, 0)		'発注分類設定単位…Numeric(1, 0)
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ].[支援単位] = 1"
		If vintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ].[業態店舗CD] = 発注分類.[業態CD]"
		Else
			xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ].[業態店舗CD] = 発注分類.[店舗CD]"
		End If
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ].[発注分類CD] = 発注分類.[発注分類CD]"
		xSql = xSql & ")"
	End If
	If vintSupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
		xSql = xSql & " ORDER BY 業態店舗CD, [発注分類CD]"
	Else
		xSql = xSql & " ORDER BY [発注分類CD], 業態店舗CD"
	End If
	'SQL実行
	afSelectList_ObMeisai = cfMkSearchTblWithKeyIdx_Param(xSql, _
														  xParameterList, _
														  vintPageHoukou, _
														  0, _
														  vintMaxCount, _
														  rlngRcdNumber, _
														  rintRcdCount, _
														  rstrListTbl, _
														  "afSelectList_ObMeisai(obPattern_vbs.asp)", _
														  vstrLogName, _
														  apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afSelectPatternId_ObMeisai(ByVal vintHacchuBunruiTani, ByVal vintGyotaiTenpoCd, ByVal vintHacchuBunruiCd, ByRef rstrPatternId)
'************************************************************************
'*  関数名      : Function afSelectPatternId_ObMeisai
'*  機能概要    : パターンIDの取得
'*  引数        : ByVal vintHacchuBunruiTani : 発注分類設定単位(IN)
'*              : ByVal vintGyotaiTenpoCd    : 業態店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd   : 発注分類CD(IN)
'*              : ByRef rstrPatternId        : パターンID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afSelectPatternId_ObMeisai = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT [ﾊﾟﾀｰﾝID] FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [発注分類設定単位] = ?"
	xSql = xSql & " AND [業態店舗CD] = ?"
	xSql = xSql & " AND [発注分類CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiTani, 1, 0)	'発注分類設定単位:Numeric(1, 0)
	Call xParameterList.AddNumeric(vintGyotaiTenpoCd, 4, 0)		'業態店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afSelectPatternId_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afSelectPatternId_ObMeisai(obPattern_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rstrPatternId = CStr(xTemp)
		afSelectPatternId_ObMeisai = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afDeletePattern_ObMeisai(ByVal vstrPatternId)
'************************************************************************
'*  関数名      : Function afDeletePattern_ObMeisai()
'*  機能概要    : パターンの削除
'*  引数        : ByVal vstrPatternId        : パターンID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeletePattern_ObMeisai = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeletePattern_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeletePattern_ObMeisai = True
	
End Function

Function afDeleteJyokenList_ObMeisai(ByVal vstrPatternId)
'************************************************************************
'*  関数名      : Function afDeleteJyokenList_ObMeisai()
'*  機能概要    : リストの削除
'*  引数        : ByVal vstrPatternId        : パターンID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteJyokenList_ObMeisai = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｺｰﾄﾞ] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ部門] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_部門] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_仕入先] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_大分類] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = "DELETE FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_中分類] WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(vstrPatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteJyokenList_ObMeisai(obPattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteJyokenList_ObMeisai = True
	
End Function
%>
