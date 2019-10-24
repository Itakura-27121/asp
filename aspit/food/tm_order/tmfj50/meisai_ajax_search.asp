<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/const.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrPrototypeCodeFrom		= apRequestDataMap.GetStr("strPrototypeCodeFrom")
	apstrPrototypeCodeTo		= apRequestDataMap.GetStr("strPrototypeCodeTo")
	apstrPrototypeCode			= apRequestDataMap.GetStr("strPrototypeCode")
	apintPrototypeCodeMethod	= apRequestDataMap.GetInt("intPrototypeCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrPrototypeName			= apRequestDataMap.GetStr("strPrototypeName")
	aplngPrototypeAmount		= apRequestDataMap.GetLng("lngPrototypeAmount", 0)
	apdateUpdateDateFrom		= apRequestDataMap.GetStr("dateUpdateDateFrom")
	apdateUpdateDateTo			= apRequestDataMap.GetStr("dateUpdateDateTo")
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apblnIsError				= apRequestDataMap.GetBool("blnIsError")
	apstrKigyoCd				= apRequestDataMap.GetLng("strKigyoCd", 0)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	If apblnIsError Then
		'エラー動作の確認
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 画面指定に応じてワークテーブルの行番号を更新
	'--------------------------------------------------------
	If apstrSourceId = "" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WZ_プロトタイプ用] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WZ_プロトタイプ用] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[プロトタイプCD]"
	xSql = xSql & ",[プロトタイプ名称]"
	xSql = xSql & ",[プロトタイプ区分]"
	xSql = xSql & ",[プロトタイプ数量]"
	xSql = xSql & ",[プロトタイプ倍率]"
	xSql = xSql & ",[プロトタイプファイル名]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[プロトタイプCD]"
	xSql = xSql & ",[プロトタイプ名称]"
	xSql = xSql & ",[プロトタイプ区分]"
	xSql = xSql & ",[プロトタイプ数量]"
	xSql = xSql & ",[プロトタイプ倍率]"
	xSql = xSql & ",[プロトタイプファイル名]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & " FROM [Z_プロトタイプ用] WITH(NOLOCK)"
	xSql = xSql & " WHERE [プロトタイプ数量] >= ?"
	Call xParameterList.AddNumeric(aplngPrototypeAmount, 8, 0)			'プロトタイプ数量, numeric(8, 0)
	Select Case apintPrototypeCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrPrototypeCodeFrom <> "" Then
			xSql = xSql & " AND [プロトタイプCD] = ?"
			Call xParameterList.AddNumeric(apstrPrototypeCodeFrom, 8, 0)	'プロトタイプCD, numeric(8, 0)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrPrototypeCodeFrom <> "" Then
			xSql = xSql & " AND CONVERT(Varchar, [プロトタイプCD]) LIKE ?"
			Call xParameterList.AddVarchar(apstrPrototypeCodeFrom & "%", 9)	'プロトタイプCD, numeric(8, 0)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrPrototypeCodeFrom <> "" Then
			xSql = xSql & " AND [プロトタイプCD] >= ?"
			Call xParameterList.AddNumeric(apstrPrototypeCodeFrom, 8, 0)	'プロトタイプCD, numeric(8, 0)
		End If
		If apstrPrototypeCodeTo <> "" Then
			xSql = xSql & " AND [プロトタイプCD] <= ?"
			Call xParameterList.AddNumeric(apstrPrototypeCodeTo, 8, 0)		'プロトタイプCD, numeric(8, 0)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrPrototypeCode <> "" Then
			xArray = Split(apstrPrototypeCode, vbLf)
			xSql = xSql & " AND [プロトタイプCD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)		'プロトタイプCD, numeric(8, 0)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrPrototypeName <> "" Then
		xSql = xSql & " AND [プロトタイプ名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & apstrPrototypeName & "%", 32)	'プロトタイプ名称, varchar(30)
	End If
	If apdateUpdateDateFrom <> "" Then
		xSql = xSql & " AND [更新日付] >= ?"
		Call xParameterList.AddVarchar(apdateUpdateDateFrom & " 00:00:00", 19)			'更新日付, varchar(19)
	End If
	If apdateUpdateDateTo <> "" Then
		xSql = xSql & " AND [更新日付] <= ?"
		Call xParameterList.AddVarchar(apdateUpdateDateTo & " 99:99:99", 19)			'更新日付, varchar(19)
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_search.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xlngProtoTypeCode
	Dim xstrPrototypeName
	Dim xintPrototypeKubun
	Dim xlngPrototypeAmount
	Dim xcurPrototypeRate
	Dim xstrPrototypeFileName
	Dim xintDeleteFlg
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	
	xlngProtoTypeCode		= apRequestDataMap.GetLng("lngProtoTypeCode_" & vIdx, 0)
	xstrPrototypeName		= apRequestDataMap.GetStr("strPrototypeName_" & vIdx)
	xintPrototypeKubun		= apRequestDataMap.GetInt("intPrototypeKubun_" & vIdx, 0)
	xlngPrototypeAmount		= apRequestDataMap.GetLng("lngPrototypeAmount_" & vIdx, 0)
	xcurPrototypeRate		= apRequestDataMap.GetCur("curPrototypeRate_" & vIdx, 0)
	xstrPrototypeFileName	= apRequestDataMap.GetStr("strPrototypeFileName_" & vIdx)
	xintDeleteFlg			= apRequestDataMap.GetInt("blnDeleteFlg_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WZ_プロトタイプ用] SET"
	xSql = xSql & " [プロトタイプ名称] = ?"
	Call xParameterList.AddVarchar(xstrPrototypeName, 30)		'プロトタイプ名称, varchar(30)
	xSql = xSql & ",[プロトタイプ区分] = ?"
	Call xParameterList.AddNumeric(xintPrototypeKubun, 1, 0)	'プロトタイプ区分, numeric(1, 0)
	xSql = xSql & ",[プロトタイプ数量] = ?"
	Call xParameterList.AddNumeric(xlngPrototypeAmount, 8, 0)	'プロトタイプ数量, numeric(8, 0)
	xSql = xSql & ",[プロトタイプ倍率] = ?"
	Call xParameterList.AddNumeric(xcurPrototypeRate, 7, 3)		'プロトタイプ倍率, numeric(7, 3)
	xSql = xSql & ",[プロトタイプファイル名] = ?"
	Call xParameterList.AddVarchar(xstrPrototypeFileName, 100)	'プロトタイプファイル名, varchar(100)
	xSql = xSql & ",[削除フラグ] = ?"
	Call xParameterList.AddNumeric(xintDeleteFlg, 1, 0)			'削除フラグ, numeric(1, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [プロトタイプCD] = ?"
	Call xParameterList.AddNumeric(xlngProtoTypeCode, 8, 0)		'プロトタイプCD, numeric(8, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WZ_プロトタイプ用] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WZ_プロトタイプ用] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WZ_プロトタイプ用].[SESSIONID]"
	xSql = xSql & ",[WZ_プロトタイプ用].[作成日時]"
	xSql = xSql & ",[WZ_プロトタイプ用].[プロトタイプCD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WZ_プロトタイプ用].[プロトタイプCD]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WZ_プロトタイプ用]"
	xSql = xSql & " WHERE [WZ_プロトタイプ用].[SESSIONID] = ?"
	xSql = xSql & " AND [WZ_プロトタイプ用].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WZ_プロトタイプ用].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WZ_プロトタイプ用].[作成日時]"
	xSql = xSql & " AND TMP.[プロトタイプCD] = [WZ_プロトタイプ用].[プロトタイプCD]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WZ_プロトタイプ用] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [プロトタイプCD]"			'0
	xSql = xSql & ",[プロトタイプ名称]"			'1
	xSql = xSql & ",[プロトタイプ区分]"			'2
	xSql = xSql & ",[プロトタイプ数量]"			'3
	xSql = xSql & ",[プロトタイプ倍率]"			'4
	xSql = xSql & ",[プロトタイプファイル名]"	'5
	xSql = xSql & ",[ﾕｰｻﾞID]"					'6
	xSql = xSql & ",[更新日付]"					'7
	xSql = xSql & ",[行番号]"					'8
	xSql = xSql & ",[削除フラグ]"				'9
	xSql = xSql & " FROM [WZ_プロトタイプ用] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="9">
			<div class="divKensakuJyoken" style="margin : 5px;">
				<table>
				<colgroup>
					<col width="80px">
					<col width="*">
					<col width="150px">
					<col width="80px">
					<col width="*">
					<col width="150px">
				</colgroup>
				<tr>
					<td>コード</td>
					<td>：</td>
					<td>
						<%
						Select Case apintPrototypeCodeMethod
						Case G_CON_SHITEI_METHOD_VALUE
							Response.Write apstrPrototypeCodeFrom
						Case G_CON_SHITEI_METHOD_MULTIPLE
							Response.Write "<pre>" & apstrPrototypeCode & "</pre>"
						Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
							Response.Write apstrPrototypeCodeFrom & "(前方一致)"
						Case G_CON_SHITEI_METHOD_RANGE
							Response.Write apstrPrototypeCodeFrom & " ～ " & apstrPrototypeCodeTo
						End Select
						%>
					</td>
					<td>名称</td>
					<td>：</td>
					<td><% = apstrPrototypeName %></td>
				</tr>
				<tr>
					<td>企業</td>
					<td>：</td>
					<td><% = apstrKigyoCd %></td>
					<td>apstrLogName</td>
					<td>：</td>
					<td><% = apstrLogName %></td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
			 onclick="$('#divResult_MeisaiSearch input.blnDeleteFlg').attr('checked','checked');" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
			 onclick="$('#divResult_MeisaiSearch input.blnDeleteFlg').removeAttr('checked');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
<colgroup>
	<col width="40px"><%'削除%>
	<col width="70px"><%'プロトタイプCD%>
	<col width="220px"><%'プロトタイプ名称%>
	<col width="70px"><%'プロトタイプ区分%>
	<col width="*"><%'プロトタイプ数量%>
	<col width="*"><%'プロトタイプ倍率%>
	<col width="220px"><%'プロトタイプファイル名%>
	<col width="70px"><%'ﾕｰｻﾞID%>
	<col width="130px"><%'更新日付%>
	<col width="40px"><%'行番号%>
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>削除</td>
	<td class="cell_header cell_center" nowrap>コード</td>
	<td class="cell_header cell_center" nowrap>名称</td>
	<td class="cell_header cell_center" nowrap>区分</td>
	<td class="cell_header cell_center" nowrap>数量</td>
	<td class="cell_header cell_center" nowrap>倍率</td>
	<td class="cell_header cell_center" nowrap>ファイル名</td>
	<td class="cell_header cell_center" nowrap>ﾕｰｻﾞID</td>
	<td class="cell_header cell_center" nowrap>更新日付</td>
	<td class="cell_header cell_center" nowrap>行番号</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Const IDX_PROTOTYPE_CODE			= 0
	Const IDX_PROTOTYPE_NAME			= 1
	Const IDX_PROTOTYPE_KUBUN			= 2
	Const IDX_PROTOTYPE_AMOUNT			= 3
	Const IDX_PROTOTYPE_RATE			= 4
	Const IDX_PROTOTYPE_FILENAME		= 5
	Const IDX_USER_ID					= 6
	Const IDX_UPDATE_DATE				= 7
	Const IDX_ROW_NUMBER				= 8
	Const IDX_DELETE_FLG				= 9
	Dim xKubun
	xKubun = aparrRecordTbl(IDX_PROTOTYPE_KUBUN, vIdx)
%>
<tr>
	<td class="cell_field cell_center" nowrap>
		<input type="checkbox" id="blnDeleteFlg_<% = vIdx %>" value="1" class="blnDeleteFlg"
		 <% = cfCompareToChecked(CInt(aparrRecordTbl(IDX_DELETE_FLG, vIdx)), "1") %> />
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_PROTOTYPE_CODE, vIdx)) %>
		<input type="hidden" id="lngProtoTypeCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_PROTOTYPE_CODE, vIdx) %>" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="strPrototypeName_<% = vIdx %>" style="width: 215px;" maxlength="30"
		 value="<% = aparrRecordTbl(IDX_PROTOTYPE_NAME, vIdx) %>" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<label for="intPrototypeKubun_<% = vIdx %>_<%=0%>">
			<input type="radio" name="intPrototypeKubun_<% = vIdx %>" id="intPrototypeKubun_<% = vIdx %>_<%=0%>" value="<%=0%>"
			 <% = cfCompareToChecked(xKubun, 0) %>
			 />0
		</label>
		<label for="intPrototypeKubun_<% = vIdx %>_<%=1%>">
			<input type="radio" name="intPrototypeKubun_<% = vIdx %>" id="intPrototypeKubun_<% = vIdx %>_<%=1%>" value="<%=1%>"
			 <% = cfCompareToChecked(xKubun, 1) %>
			 />1
		</label>
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="lngPrototypeAmount_<% = vIdx %>" class="txtNum8" maxlength="8"
		 value="<% = aparrRecordTbl(IDX_PROTOTYPE_AMOUNT, vIdx) %>" />
	</td>
	<td class="cell_field cell_left" nowrap>
		<input type="text" id="curPrototypeRate_<% = vIdx %>" class="txtNum8" maxlength="8"
		 value="<% = aparrRecordTbl(IDX_PROTOTYPE_RATE, vIdx) %>" />
	</td>
	<td class="cell_field cell_left" nowrap>
		<input type="text" id="strPrototypeFileName_<% = vIdx %>" style="width: 215px;" maxlength="100"
		 value="<% = aparrRecordTbl(IDX_PROTOTYPE_FILENAME, vIdx) %>" />
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_USER_ID, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_UPDATE_DATE, vIdx)) %>
	</td>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_ROW_NUMBER, vIdx)) %>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
