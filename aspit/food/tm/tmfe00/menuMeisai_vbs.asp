<!-- menuMeisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrMenuMeisai_CreateDate			'作成日時
	Dim apstrMenuMeisai_RecipeUpdateDate	'レシピ更新日
	Dim apstrMenuMeisai_MenuKikanF			'利用可能メニュー期間(From)
	Dim apstrMenuMeisai_MenuKikanT			'利用可能メニュー期間(To)
	Dim apintMenuMeisai_CountSelected		'選択状態の件数
	Dim apintMenuMeisai_MaxCount			'データ表示件数
	Dim aplngMenuMeisai_RcdNumber			'データレコード位置
	Dim apintMenuMeisai_RcdCount			'データ数
	Dim apstrMenuMeisai_ListTbl()			'データリスト
	Dim apintMenuMeisai_SearchResult		'データ検索結果
	Dim apintMenuMeisai_ErrorMessage		'固有エラーメッセージ
	
Sub asInitialize_MenuMeisai()
'************************************************************************
'*  関数名      : Function asInitialize_MenuMeisai()
'*  機能概要    : メニュー別明細画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	'検索部の初期処理を呼び出す
	Call asInitialize_Search()
	
	Call csOutputLogDebug("asInitialize_MenuMeisai(menuMeisai_vbs.asp)", "メニュー別明細画面・初期処理", apblnConst_DebugMode)
	
	'--------------------------------------------------
	'【tmfe00】前画面からの引継値を取得
	'--------------------------------------------------
	'検索条件共通
	apintSearch_DisplayPattern	= cfRequestToCInt("hidDisplayPattern", P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST)
	'メニュー別明細画面固有
	apintMenuMeisai_MaxCount			= cfRequestToCInt("selDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrMenuMeisai_CreateDate			= cfRequestToCStr("hidCreateDate")
	apstrMenuMeisai_RecipeUpdateDate	= ""
	apstrMenuMeisai_MenuKikanF			= ""
	apstrMenuMeisai_MenuKikanT			= ""
	apintMenuMeisai_ErrorMessage		= ""
	
	If cfRequestToCInt("hidFromHacchuBunruiMeisai", 0) = 0 Then
		apstrMenuMeisai_CreateDate = cfSetDatetime()
		Select Case apintSearch_DisplayPattern
		Case P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST
			'--------------------------------------------------
			' 【tmfe00】条件指定登録時の処理
			'--------------------------------------------------
			apintMenuMeisai_SearchResult = afSearchLogic_JyokenRegist(apstrMenuMeisai_CreateDate)
			Select Case apintMenuMeisai_SearchResult
			Case SQL_NG
				Exit Sub
			Case Else
				'処理続行
			End Select
			
		Case P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST
			'--------------------------------------------------
			' 【tmfe00】パターン利用登録時の処理
			'--------------------------------------------------
			apstrMenuMeisai_RecipeUpdateDate = ""
			apintMenuMeisai_SearchResult = afSearchLogic_PatternRegist(apstrMenuMeisai_CreateDate, _
																	   False, _
																	   False, _
																	   apstrMenuMeisai_RecipeUpdateDate, _
																	   apstrMenuMeisai_MenuKikanF, _
																	   apstrMenuMeisai_MenuKikanT)
			Select Case apintMenuMeisai_SearchResult
			Case SQL_NG
				Exit Sub
			Case SQL_DATA_NONE
				apintMenuMeisai_ErrorMessage = "指定された条件のオーダーブック登録パターンは存在しませんでした。"
				Exit Sub
			Case Else
				'処理続行
			End Select
		End Select
	End If
	
	'--------------------------------------------------
	' 【tmfe00】メニュー別明細画面表示用データを取得
	'--------------------------------------------------
	apintMenuMeisai_SearchResult = afSelectList_MenuMeisai(apstrMenuMeisai_CreateDate, _
														   0, _
														   apintMenuMeisai_MaxCount, _
														   aplngMenuMeisai_RcdNumber, _
														   apintMenuMeisai_RcdCount, _
														   apstrMenuMeisai_ListTbl, _
														   apstrLogName)
	Select Case apintMenuMeisai_SearchResult
	Case SQL_DATA_NONE, SQL_DATA_DEL, SQL_NG
		Exit Sub
	Case Else
		'--------------------------------------------------
		' 【tmfe00】選択状態件数の取得
		'--------------------------------------------------
		If Not afSelectCountSelected_MenuMeisai(apstrMenuMeisai_CreateDate, apintMenuMeisai_CountSelected, apstrLogName) Then
			Exit Sub
		End If
	End Select
	
End Sub

Function afSelectCountSelected_MenuMeisai(ByVal vstrCreateDate, ByRef rintCountSelected, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectCountSelected_MenuMeisai()
'*  機能概要    : 選択状態件数の取得処理
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*              : ByRef rintCountSelected : 選択状態件数(OUT)
'*              : ByVal vstrLogName       : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afSelectCountSelected_MenuMeisai = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " ISNULL(COUNT([ﾒﾆｭｰCD]), 0) AS 選択件数"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [ﾒﾆｭｰCD]"
	xSql = xSql & " FROM [WTM_OB作成支援_ﾒﾆｭｰ]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [ﾒﾆｭｰCD]"
	xSql = xSql & ",[ﾒﾆｭｰ名称]"
	xSql = xSql & ") AS TMP"
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, rintCountSelected, "afSelectCountSelected_MenuMeisai(menuMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		'エラー
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rintCountSelected = 0
	Case Else
		'SQL_SUCCESS
		rintCountSelected = CInt(rintCountSelected)
	End Select
	Set xParameterList = Nothing
	
	afSelectCountSelected_MenuMeisai = True
	
End Function

Function afSelectList_MenuMeisai(ByVal vstrCreateDate, ByVal vintPageHoukou, ByVal vintMaxCount, ByRef rlngRcdNumber, ByRef rintRcdCount, ByRef rstrListTbl(), ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectList_MenuMeisai()
'*  機能概要    : メニュー別明細画面の明細データ取得処理
'*  引数        : ByVal vstrCreateDate : 作成日時(IN)
'*              : ByVal vintPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vintMaxCount   : データ表示件数(IN)
'*              : ByRef rlngRcdNumber  : データレコード位置(IN/OUT)
'*              : ByRef rintRcdCount   : データ数(OUT)
'*              : ByRef rstrListTbl    : データリスト(OUT)
'*              : ByVal vstrLogName    : ログ名称(IN)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [ﾒﾆｭｰCD]"
	xSql = xSql & ",[ﾒﾆｭｰ名称]"
	xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [WTM_OB作成支援_ﾒﾆｭｰ]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [ﾒﾆｭｰCD]"
	xSql = xSql & ",[ﾒﾆｭｰ名称]"
	xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [ﾒﾆｭｰCD]"
	'SQL実行
	afSelectList_MenuMeisai = cfMkSearchTbl_Param(xSql, _
												  xParameterList, _
												  vintPageHoukou, _
												  vintMaxCount, _
												  rlngRcdNumber, _
												  rintRcdCount, _
												  rstrListTbl, _
												  "afSelectList_MenuMeisai(menuMeisai_vbs.asp)", _
												  vstrLogName, _
												  apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afUpdateSelectFlg_MenuMeisai(ByVal vstrCreateDate, ByVal vstrCheckDataList, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdateSelectFlg_MenuMeisai()
'*  機能概要    : 選択項目チェック内容をワークテーブルに更新
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*              : ByVal vstrCheckDataList : チェック内容(IN)
'*              : ByVal vstrLogName       : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xItem
	Dim xMenuCd
	Dim xMenuName
	
	afUpdateSelectFlg_MenuMeisai = False
	
	Set xParameterList = New ParameterList
	
	Set objBASP = Server.CreateObject("BASP21")
	For Each xItem In Split(vstrCheckDataList, vbLf)
		'Call csOutputLogDebug("afUpdateSelectFlg_MenuMeisai(menuMeisai_vbs.asp)", "【xItem】" & xItem, apblnConst_DebugMode)
		xArray = Split(xItem, vbTab)
		xMenuCd = Trim(xArray(0))
		xMenuName = objBASP.Base64(Trim(xArray(1)), 5)
		
		'SQL文
		xSql = "UPDATE [WTM_OB作成支援_ﾒﾆｭｰ] SET"
		xSql = xSql & " [選択ﾌﾗｸﾞ] = ?"
		Call xParameterList.AddNumeric(Trim(xArray(2)), 1, 0)	'選択ﾌﾗｸﾞ…Numeric(1, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [企業CD] = ?"
		xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
		xSql = xSql & " AND [ﾒﾆｭｰ名称] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddVarchar(xMenuCd, 20)				'ﾒﾆｭｰCD…Varchar(20)
		Call xParameterList.AddVarchar(xMenuName, 50)			'ﾒﾆｭｰ名称…Varchar(50)
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateSelectFlg_MenuMeisai(menuMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	Set objBASP = Nothing
	
	Set xParameterList = Nothing
	
	afUpdateSelectFlg_MenuMeisai = True
	
End Function
%>
