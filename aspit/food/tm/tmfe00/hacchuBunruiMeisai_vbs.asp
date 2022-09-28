<!-- hacchuBunruiMeisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->

<%
	
	'■変数宣言
	Dim apstrHacchuBunruiMeisai_CreateDate		'作成日時
	Dim apintHacchuBunruiMeisai_CountSelected	'選択状態の件数
	Dim apintHacchuBunruiMeisai_MaxCount		'データ表示件数
	Dim aplngHacchuBunruiMeisai_RcdNumber		'データレコード位置
	Dim apintHacchuBunruiMeisai_RcdCount		'データ数
	Dim apstrHacchuBunruiMeisai_ListTbl()		'データリスト
	Dim apintHacchuBunruiMeisai_SearchResult	'データ検索結果
	Dim apintHacchuBunruiMeisai_ExecuteSupport	'作成支援状態
	Dim apintHacchuBunruiMeisai_WaitCount		'待ち合わせ回数
	Dim apintHacchuBunruiMeisai_ExecRate		'処理率
	Dim apstrHacchuBunruiMeisai_ShoriId			'処理ID
	Dim apintHacchuBunruiMeisai_ObRegistStatus	'ＯＢ反映状態
    Dim apintHacchuBunruiMeisai_ServerName      'サーバー名
	Dim apintHacchuBunruiMeisai_ErrorMessage	'固有エラーメッセージ
	
Sub asInitialize_HacchuBunruiMeisai()
'************************************************************************
'*  関数名      : Sub asInitialize_HacchuBunruiMeisai()
'*  機能概要    : 発注分類明細画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 22.9.28  V2A9-402　メニューマスタ画面における削除エラーの改修 by大隈
'************************************************************************
Dim xWshShell
Dim xstrExe
Dim xstrExecDate
	
	'検索部の初期処理を呼び出す
	Call asInitialize_Search()
	
	Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "発注分類明細画面・初期処理", apblnConst_DebugMode)
	
	'--------------------------------------------------
	'【tmfe00】前画面からの引継値を取得
	'--------------------------------------------------
	'検索条件共通
	apintSearch_DisplayPattern	= cfRequestToCInt("hidDisplayPattern", P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST)
	'発注分類明細画面固有
	apintHacchuBunruiMeisai_MaxCount		= cfRequestToCInt("selDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrHacchuBunruiMeisai_CreateDate		= cfRequestToCStr("hidCreateDate")
	apintHacchuBunruiMeisai_ExecuteSupport	= cfRequestToCInt("hidExecuteSupport", P_CON_EXECUTE_SUPPORT_NONE)
	apintHacchuBunruiMeisai_WaitCount		= cfRequestToCInt("hidWaitCount", 0)
	apintHacchuBunruiMeisai_ObRegistStatus	= cfRequestToCInt("hidObRegistStatus", P_CON_OB_REGIST_STATUS_NONE)
	apintHacchuBunruiMeisai_ExecRate		= 0
	apstrHacchuBunruiMeisai_ShoriId			= cfNullToDefault(cfRequestToCStr("hidShoriId"), "0")
    apintHacchuBunruiMeisai_ServerName      = cfGetServerName()
	apintHacchuBunruiMeisai_ErrorMessage	= ""
	If apblnConst_DebugMode Then
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "【RecipeUpdateDate】" & apstrSearch_RecipeUpdateDate, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "【MenuKikanF】" & apstrSearch_MenuKikanF, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "【MenuKikanT】" & apstrSearch_MenuKikanT, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "【CreateDate】" & apstrHacchuBunruiMeisai_CreateDate, apblnConst_DebugMode)
	End If
	
	If apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_NONE Then
		'メニュー明細からの移動でない場合、
		If cfRequestToCInt("hidFromMenuMeisai", 0) = 0 Then
			apstrHacchuBunruiMeisai_CreateDate = cfSetDatetime()
			
			Select Case apintSearch_DisplayPattern
			Case P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST
				'--------------------------------------------------
				' 【tmfe00】条件指定登録時の処理
				'--------------------------------------------------
				apintHacchuBunruiMeisai_SearchResult = afSearchLogic_JyokenRegist(apstrHacchuBunruiMeisai_CreateDate)
				Select Case apintHacchuBunruiMeisai_SearchResult
				Case SQL_NG
					Exit Sub
				Case Else
					'処理続行
				End Select
				
			Case P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST
				'--------------------------------------------------
				' 【tmfe00】パターン利用登録時の処理
				'--------------------------------------------------
				apintHacchuBunruiMeisai_SearchResult = afSearchLogic_PatternRegist(apstrHacchuBunruiMeisai_CreateDate, _
																				   False, _
																				   False, _
																				   "", _
																				   "", _
																				   "")
				Select Case apintHacchuBunruiMeisai_SearchResult
				Case SQL_NG
					Exit Sub
				Case SQL_DATA_NONE
					apintHacchuBunruiMeisai_ErrorMessage = "指定された条件のオーダーブック登録パターンは存在しませんでした。"
					Exit Sub
				Case Else
					'処理続行
				End Select
			End Select
		End If
	End If
	
	Select Case apintHacchuBunruiMeisai_ExecuteSupport
	Case P_CON_EXECUTE_SUPPORT_EXECUTE
		'--------------------------------------------------
		'【tmfe00】処理状況テーブルに登録
		'--------------------------------------------------
		If Not afInsertWTShoriJyokyo2(apstrHacchuBunruiMeisai_CreateDate, apstrLogName) Then
			apintHacchuBunruiMeisai_ErrorMessage = "OB作成支援実行処理中にエラーが発生しました。"
			Exit Sub
		End If
		
		'--------------------------------------------------
		'【tmfe00】作成支援バッチの実行
		'--------------------------------------------------
		xstrExe = ""
		xstrExe = xstrExe & SERVER_EXEPATH & "tmpi80.exe"
		xstrExe = xstrExe & " ""0"""
		xstrExe = xstrExe & " """ & aplngLogonKigyoCd & """"
		xstrExe = xstrExe & " """ & Session.SessionID & """"
		xstrExe = xstrExe & " """ & apstrHacchuBunruiMeisai_CreateDate & """"
		xstrExe = xstrExe & " """ & apstrLogonUserId & """"
        xstrExe = xstrExe & " """ & apintHacchuBunruiMeisai_ServerName & """"
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "【Exe】" & xstrExe, apblnConst_DebugMode)
		On Error Resume Next
		Set xWshShell = Server.CreateObject("WScript.Shell")
		xWshShell.Run xstrExe
		Set xWshShell = Nothing
		If err <> 0 Then
			apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_ERROR
			apintHacchuBunruiMeisai_ErrorMessage = "OB作成支援実行処理中にエラーが発生しました。"
			Call csOutputLogTxt(err.number, "asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp):" & err.Description & "【Exe】" & xstrExe, "Error", apstrLogName)
			Exit Sub
		End If
		On Error GoTo 0
		
		apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_WAIT
	Case P_CON_EXECUTE_SUPPORT_WAIT
		apintHacchuBunruiMeisai_WaitCount = apintHacchuBunruiMeisai_WaitCount + 1
		
		'--------------------------------------------------
		'【tmfe00】処理率の取得
		'--------------------------------------------------
		If Not afSelectProcRate(apstrHacchuBunruiMeisai_CreateDate, apintHacchuBunruiMeisai_ExecRate, apstrHacchuBunruiMeisai_ShoriId, apstrLogName) Then
			apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_ERROR
			apintHacchuBunruiMeisai_ErrorMessage = "OB作成支援実行処理中にエラーが発生しました。"
			Exit Sub
		End If
		
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", _
							  "【WaitCount】" & apintHacchuBunruiMeisai_WaitCount & "【ExecRate】" & apintHacchuBunruiMeisai_ExecRate, _
							  apblnConst_DebugMode)
		If apintHacchuBunruiMeisai_ExecRate = 0 And apintHacchuBunruiMeisai_WaitCount > P_CON_ALLOW_ZERO_COUNT Then
			apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_ERROR
			apintHacchuBunruiMeisai_ErrorMessage = "OB作成支援実行処理中にエラーが発生しました。"
			Exit Sub
		End If
		If apintHacchuBunruiMeisai_ExecRate = 100 Then
			apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_SUCCESSFUL
		ElseIf apintHacchuBunruiMeisai_ExecRate > 100 Then
			apintHacchuBunruiMeisai_ExecuteSupport = P_CON_EXECUTE_SUPPORT_ERROR
			apintHacchuBunruiMeisai_ErrorMessage = "OB作成支援実行処理中にエラーが発生しました。"
		Else
			Exit Sub
		End If
	End Select
	
	
	If apintHacchuBunruiMeisai_ObRegistStatus = P_CON_OB_REGIST_STATUS_EXECUTE Then
		Call csOutputLogDebug("asInitialize_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", "【apstrHacchuBunruiMeisai_ShoriId】" & apstrHacchuBunruiMeisai_ShoriId, apblnConst_DebugMode)
		'--------------------------------------------------
		'【tmfe00】オーダーブック反映処理実行
		'--------------------------------------------------
		objConn.BeginTrans
		xstrExecDate = cfSetDatetime()
		
		'M_業態ｵｰﾀﾞﾌﾞｯｸ or M_ｵｰﾀﾞﾌﾞｯｸの更新
		If Not afUpdate_ObRegist_OrderBook(apstrHacchuBunruiMeisai_ShoriId, xstrExecDate, apstrLogName) Then
			apintHacchuBunruiMeisai_SearchResult = SQL_NG
			objConn.RollbackTrans
			Exit Sub
		End If
		
		'TMP_OB作成支援_発注分類の更新
		If Not afUpdate_ObRegist_HacchuBunrui(apstrHacchuBunruiMeisai_ShoriId, xstrExecDate, apstrLogName) Then
			apintHacchuBunruiMeisai_SearchResult = SQL_NG
			objConn.RollbackTrans
			Exit Sub
		End If
		
		'L_OB作成支援処理結果の更新
		If Not afUpdate_ObRegist_Result(apstrHacchuBunruiMeisai_ShoriId, xstrExecDate, apstrLogName) Then
			apintHacchuBunruiMeisai_SearchResult = SQL_NG
			objConn.RollbackTrans
			Exit Sub
		End If
		
		objConn.CommitTrans
		apintHacchuBunruiMeisai_ObRegistStatus = P_CON_OB_REGIST_STATUS_SUCCESSFUL
		Exit Sub
	End If
	
	'--------------------------------------------------
	' 【tmfe00】発注分類明細画面表示用データを取得
	'--------------------------------------------------
	apintHacchuBunruiMeisai_SearchResult = afSelectList_HacchuBunruiMeisai(apstrHacchuBunruiMeisai_ShoriId, _
																		   apstrHacchuBunruiMeisai_CreateDate, _
																		   0, _
																		   apintHacchuBunruiMeisai_MaxCount, _
																		   aplngHacchuBunruiMeisai_RcdNumber, _
																		   apintHacchuBunruiMeisai_RcdCount, _
																		   apstrHacchuBunruiMeisai_ListTbl, _
																		   apstrLogName)
	Select Case apintHacchuBunruiMeisai_SearchResult
	Case SQL_DATA_NONE, SQL_DATA_DEL, SQL_NG
		Exit Sub
	Case Else
		'--------------------------------------------------
		' 【tmfe00】選択状態件数の取得
		'--------------------------------------------------
		If Not afSelectCountSelected_HacchuBunruiMeisai(apstrHacchuBunruiMeisai_ShoriId, apstrHacchuBunruiMeisai_CreateDate, apintHacchuBunruiMeisai_CountSelected, apstrLogName) Then
			Exit Sub
		End If
	End Select
	
End Sub

Function afSelectCountSelected_HacchuBunruiMeisai(ByVal vstrShoriId, ByVal vstrCreateDate, ByRef rintCountSelected, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectCountSelected_HacchuBunruiMeisai()
'*  機能概要    : 選択状態件数の取得処理
'*  引数        : ByVal vstrShoriId       : 処理ID(IN)
'*              : ByVal vstrCreateDate    : 作成日時(IN)
'*              : ByRef rintCountSelected : 選択状態件数(OUT)
'*              : ByVal vstrLogName       : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afSelectCountSelected_HacchuBunruiMeisai = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " ISNULL(COUNT([発注分類CD]), 0) AS 選択件数"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [発注分類CD]"
	If vstrShoriId = "0" Then
		xSql = xSql & " FROM [WTM_OB作成支援_発注分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [企業CD] = ?"
		xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Else
		xSql = xSql & " FROM [TMP_OB作成支援_発注分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [処理ID] = ?"
		xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
		Call xParameterList.AddNumeric(vstrShoriId, 32, 0)	'処理ID…Numeric(32, 0)
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ") AS TMP"
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, rintCountSelected, "afSelectCountSelected_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode)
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
	
	afSelectCountSelected_HacchuBunruiMeisai = True
	
End Function

Function afSelectList_HacchuBunruiMeisai(ByVal vstrShoriId, ByVal vstrCreateDate, _
										 ByVal vintPageHoukou, ByVal vintMaxCount, ByRef rlngRcdNumber, ByRef rintRcdCount, ByRef rstrListTbl(), ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectList_HacchuBunruiMeisai()
'*  機能概要    : 発注分類明細画面の明細データ取得処理
'*  引数        : ByVal vstrShoriId    : 処理ID(IN)
'*              : ByVal vstrCreateDate : 作成日時(IN)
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
	If vstrShoriId = "0" Then
		xSql = xSql & " [業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",[業態店舗名称]"
		xSql = xSql & ",[発注分類名称]"
		xSql = xSql & ",[選択ﾌﾗｸﾞ]"
		xSql = xSql & ",0 AS 非活性フラグ"
		xSql = xSql & ",[ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[変更前食材件数]"
		xSql = xSql & ",'&nbsp;' AS [追加食材件数]"
		xSql = xSql & ",'&nbsp;' AS [削除食材件数]"
		xSql = xSql & ",'&nbsp;' AS [変更後食材件数]"
		xSql = xSql & ",'&nbsp;' AS [反映日付]"
		xSql = xSql & " FROM [WTM_OB作成支援_発注分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Else
		xSql = xSql & " [業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & ",(SELECT [M_業態].[業態名称] FROM [M_業態] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_業態].[企業CD] = [TMP_OB作成支援_発注分類].[企業CD] AND [M_業態].[業態CD] = [TMP_OB作成支援_発注分類].[業態CD]"
			xSql = xSql & ") AS [業態店舗名称]"
		Else
			xSql = xSql & ",(SELECT [M_店舗].[店舗名称] FROM [M_店舗] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗].[企業CD] = [TMP_OB作成支援_発注分類].[企業CD] AND [M_店舗].[店舗CD] = [TMP_OB作成支援_発注分類].[店舗CD]"
			xSql = xSql & ") AS [業態店舗名称]"
		End If
		xSql = xSql & ",[発注分類名称]"
		xSql = xSql & ",[選択ﾌﾗｸﾞ]"
		xSql = xSql & ",CASE WHEN [追加食材件数] = 0 AND [削除食材件数] = 0 THEN 1 ELSE 0 END AS 非活性フラグ"
		xSql = xSql & ",[ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[変更前食材件数]"
		xSql = xSql & ",[追加食材件数]"
		xSql = xSql & ",[削除食材件数]"
		xSql = xSql & ",[変更前食材件数] + [追加食材件数] - [削除食材件数] AS [変更後食材件数]"
		xSql = xSql & ",[反映日付]"
		xSql = xSql & " FROM [TMP_OB作成支援_発注分類]"
		xSql = xSql & " WHERE [処理ID] = ?"
		Call xParameterList.AddNumeric(vstrShoriId, 32, 0)	'処理ID…Numeric(32, 0)
	End If
	xSql = xSql & " ORDER BY"
	If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
		xSql = xSql & " [業態CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
	Else
		xSql = xSql & " [発注分類CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[店舗CD]"
	End If
	'SQL実行
	afSelectList_HacchuBunruiMeisai = cfMkSearchTbl_Param(xSql, _
														  xParameterList, _
														  vintPageHoukou, _
														  vintMaxCount, _
														  rlngRcdNumber, _
														  rintRcdCount, _
														  rstrListTbl, _
														  "afSelectList_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", _
														  vstrLogName, _
														  apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afUpdateSelectFlg_HacchuBunruiMeisai(ByVal vstrShoriId, ByVal vstrCreateDate, ByVal vstrCheckDataList, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdateSelectFlg_HacchuBunruiMeisai()
'*  機能概要    : 選択項目チェック内容をワークテーブルに更新
'*  引数        : ByVal vstrShoriId       : 処理ID(IN)
'*              : ByVal vstrCreateDate    : 作成日時(IN)
'*              : ByVal vstrCheckDataList : チェック内容(IN)
'*              : ByVal vstrLogName       : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xItem
	
	afUpdateSelectFlg_HacchuBunruiMeisai = False
	
	Set xParameterList = New ParameterList
	
	For Each xItem In Split(vstrCheckDataList, ",")
		xArray = Split(xItem, ":")
		
		'SQL文
		If vstrShoriId = "0" Then
			xSql = "UPDATE [WTM_OB作成支援_発注分類] SET"
			xSql = xSql & " [選択ﾌﾗｸﾞ] = ?"
			Call xParameterList.AddNumeric(Trim(xArray(3)), 1, 0)	'選択ﾌﾗｸﾞ…Numeric(1, 0)
			xSql = xSql & " WHERE [SESSIONID] = ?"
			xSql = xSql & " AND [作成日時] = ?"
			Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
			Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		Else
			xSql = "UPDATE [TMP_OB作成支援_発注分類] SET"
			xSql = xSql & " [選択ﾌﾗｸﾞ] = ?"
			xSql = xSql & ",[ﾕｰｻﾞID] = ?"
			xSql = xSql & ",[更新日付] = ?"
			Call xParameterList.AddNumeric(Trim(xArray(3)), 1, 0)	'選択ﾌﾗｸﾞ…Numeric(1, 0)
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID…Varchar(8)
			Call xParameterList.AddVarchar(cfSetDatetime(), 19)		'更新日付…Varchar(19)
			xSql = xSql & " WHERE [処理ID] = ?"
			Call xParameterList.AddNumeric(vstrShoriId, 32, 0)		'処理ID…Numeric(32, 0)
		End If
		xSql = xSql & " AND [企業CD] = ?"
		xSql = xSql & " AND [業態CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		xSql = xSql & " AND [発注分類CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(xArray(0)), 4, 0)	'業態CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(Trim(xArray(1)), 4, 0)	'店舗CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(Trim(xArray(2)), 4, 0)	'発注分類CD…Numeric(4, 0)
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateSelectFlg_HacchuBunruiMeisai(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	
	afUpdateSelectFlg_HacchuBunruiMeisai = True
	
End Function

Function afInsertWTShoriJyokyo2(ByVal vstrCreateDate, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afInsertWTShoriJyokyo2()
'*  機能概要    : WT_処理状況2へのレコード登録処理
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*              : ByVal vstrLogName       : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertWTShoriJyokyo2 = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = xSql & "INSERT INTO [WT_処理状況2] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[処理率]"
	xSql = xSql & ",[ﾌｧｲﾙ名]"
	xSql = xSql & ",[保存先ﾊﾟｽ]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"
	xSql = xSql & ",?"
	xSql = xSql & ",0"
	xSql = xSql & ",NULL"
	xSql = xSql & ",NULL"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWTShoriJyokyo2(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWTShoriJyokyo2 = True
	
End Function

Function afSelectProcRate(ByVal vstrCreateDate, ByRef rintProcRate, ByRef rstrShoriId, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectProcRate()
'*  機能概要    : 処理率の取得処理
'*  引数        : ByVal vstrCreateDate : 作成日時(IN)
'*              : ByRef rintProcRate   : 処理率(OUT)
'*              : ByRef rstrShoriId    : 処理ID(OUT)
'*              : ByVal vstrLogName    : ログ名称(IN)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afSelectProcRate = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [処理率]"
	xSql = xSql & ",[ﾌｧｲﾙ名]"
	xSql = xSql & " FROM [WT_処理状況2] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afSelectProcRate(hacchuBunruiMeisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		'エラー
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afSelectProcRate(hacchuBunruiMeisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		rintProcRate = 0
	Case Else
		'SQL_SUCCESS
		rintProcRate = CInt(xTempTbl(0,0))
		If rintProcRate = 100 Then
			rstrShoriId  = CStr(xTempTbl(1,0))
		End If
	End Select
	Set xParameterList = Nothing
	
	afSelectProcRate = True
	
End Function

Function afUpdate_ObRegist_OrderBook(ByVal vstrShoriId, ByVal vstrExecDate, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdate_ObRegist_OrderBook()
'*  機能概要    : M_業態ｵｰﾀﾞﾌﾞｯｸ or M_ｵｰﾀﾞﾌﾞｯｸの更新処理
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*              : ByVal vstrExecDate : OB反映日時(IN)
'*              : ByVal vstrLogName  : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdate_ObRegist_OrderBook = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & "DELETE FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ]"
	Else
		xSql = xSql & "DELETE FROM [M_ｵｰﾀﾞﾌﾞｯｸ]"
	End If
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [TMP_OB作成支援_反映食材] AS 反映食材"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " WHERE 反映食材.[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
		xSql = xSql & " AND 反映食材.[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
		xSql = xSql & " AND 反映食材.[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
		xSql = xSql & " AND 反映食材.[食材CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD]"
	Else
		xSql = xSql & " WHERE 反映食材.[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
		xSql = xSql & " AND 反映食材.[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
		xSql = xSql & " AND 反映食材.[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
		xSql = xSql & " AND 反映食材.[食材CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD]"
	End If
	xSql = xSql & " AND 反映食材.[処理ID] = ?"
	xSql = xSql & " AND 反映食材.[企業CD] = ?"
	xSql = xSql & " AND 反映食材.[食材登録方法区分] = 2"
	xSql = xSql & " AND 反映食材.[更新ﾌﾗｸﾞ] = 0"
	xSql = xSql & " AND EXISTS"
	xSql = xSql & "(SELECT * FROM [TMP_OB作成支援_発注分類]"
	xSql = xSql & " WHERE [TMP_OB作成支援_発注分類].[処理ID] = 反映食材.[処理ID]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[企業CD] = 反映食材.[企業CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[業態CD] = 反映食材.[業態CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[店舗CD] = 反映食材.[店舗CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[発注分類CD] = 反映食材.[発注分類CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[選択ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)		'処理ID…Numeric(32, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_ObRegist_OrderBook(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文
	xSql = ""
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & "INSERT INTO [M_業態ｵｰﾀﾞﾌﾞｯｸ] "
	Else
		xSql = xSql & "INSERT INTO [M_ｵｰﾀﾞﾌﾞｯｸ] "
	End If
	xSql = xSql & "([企業CD]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",[業態CD]"
	Else
		xSql = xSql & ",[店舗CD]"
	End If
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[食材CD]"
	xSql = xSql & ",[優先順位]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",[登録日付]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",[業態CD]"
	Else
		xSql = xSql & ",[店舗CD]"
	End If
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[食材CD]"
	xSql = xSql & ",[優先順位]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	xSql = xSql & ",? AS [登録日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(vstrExecDate, 19)		'更新日付…Varchar(19)
	Call xParameterList.AddVarchar(vstrExecDate, 19)		'登録日付…Varchar(19)
	xSql = xSql & " FROM [TMP_OB作成支援_反映食材] AS 反映食材"
	xSql = xSql & " WHERE 反映食材.[処理ID] = ?"
	xSql = xSql & " AND 反映食材.[食材登録方法区分] = 1"
	xSql = xSql & " AND 反映食材.[更新ﾌﾗｸﾞ] = 1"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [TMP_OB作成支援_発注分類]"
	xSql = xSql & " WHERE [TMP_OB作成支援_発注分類].[処理ID] = 反映食材.[処理ID]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[企業CD] = 反映食材.[企業CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[業態CD] = 反映食材.[業態CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[店舗CD] = 反映食材.[店舗CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[発注分類CD] = 反映食材.[発注分類CD]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[選択ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] AS TMP"
		xSql = xSql & " WHERE TMP.[企業CD] = 反映食材.[企業CD]"
		xSql = xSql & " AND TMP.[業態CD] = 反映食材.[業態CD]"
		xSql = xSql & " AND TMP.[発注分類CD] = 反映食材.[発注分類CD]"
		xSql = xSql & " AND TMP.[食材CD] = 反映食材.[食材CD]"
		xSql = xSql & ")"
	Else
		xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] AS TMP"
		xSql = xSql & " WHERE TMP.[企業CD] = 反映食材.[企業CD]"
		xSql = xSql & " AND TMP.[店舗CD] = 反映食材.[店舗CD]"
		xSql = xSql & " AND TMP.[発注分類CD] = 反映食材.[発注分類CD]"
		xSql = xSql & " AND TMP.[食材CD] = 反映食材.[食材CD]"
		xSql = xSql & ")"
	End If
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)		'処理ID…Numeric(32, 0)
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_ObRegist_OrderBook(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdate_ObRegist_OrderBook = True
	
End Function

Function afUpdate_ObRegist_HacchuBunrui(ByVal vstrShoriId, ByVal vstrExecDate, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdate_ObRegist_HacchuBunrui()
'*  機能概要    : TMP_OB作成支援_発注分類の更新処理
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*              : ByVal vstrExecDate : OB反映日時(IN)
'*              : ByVal vstrLogName  : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdate_ObRegist_HacchuBunrui = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = xSql & "UPDATE [TMP_OB作成支援_発注分類] SET"
	xSql = xSql & " [反映日付] = ?"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(vstrExecDate, 19)		'反映日付…Varchar(19)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(vstrExecDate, 19)		'更新日付…Varchar(19)
	xSql = xSql & " WHERE [処理ID] = ?"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)		'処理ID…Numeric(32, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_ObRegist_HacchuBunrui(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdate_ObRegist_HacchuBunrui = True
	
End Function

Function afUpdate_ObRegist_Result(ByVal vstrShoriId, ByVal vstrExecDate, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdate_ObRegist_Result()
'*  機能概要    : L_OB作成支援処理結果の更新処理
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*              : ByVal vstrExecDate : OB反映日時(IN)
'*              : ByVal vstrLogName  : ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdate_ObRegist_Result = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = xSql & "UPDATE [L_OB作成支援処理結果] SET"
	xSql = xSql & " [最終OB反映日時] = ?"
	xSql = xSql & ",[反映OB数] = "
	xSql = xSql & "(SELECT COUNT(*) AS 作成支援OB数 FROM [TMP_OB作成支援_発注分類]"
	xSql = xSql & " WHERE [TMP_OB作成支援_発注分類].[処理ID] = [L_OB作成支援処理結果].[処理ID]"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[反映日付] <> ''"
	xSql = xSql & ")"
	xSql = xSql & ",[OB反映実行ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	xSql = xSql & " WHERE [処理ID] = ?"
	Call xParameterList.AddVarchar(vstrExecDate, 19)		'最終OB反映日時…Varchar(19)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'OB反映実行ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(vstrExecDate, 19)		'更新日付…Varchar(19)
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)		'処理ID…Numeric(32, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_ObRegist_Result(hacchuBunruiMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdate_ObRegist_Result = True
	
End Function
%>
