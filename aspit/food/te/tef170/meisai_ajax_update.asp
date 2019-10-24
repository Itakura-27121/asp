<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef170/const.asp"-->
<!--#INCLUDE FILE="../tef170/default_vbs.asp" -->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim apintResultCode
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apRequestDataMap
	Dim apstrTenpoList				'店舗INDEXリスト
	DIm apstrBushoList				'部署INDEXリスト
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 初期化処理
	'--------------------------------------------------------
	apstrTenpoList				= ""
	apstrBushoList				= ""
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apstrTenpoList				= apRequestDataMap.GetStr("hidStrTenpoSelect")
	apstrBushoList				= apRequestDataMap.GetStr("hidStrBushoSelect")
	apintFcMode					= apRequestDataMap.GetInt("idSelect_Common_Mode",0)
	apstrKitenDay				= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apintResultCode 			= G_CON_RESULT_CODE_NG
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	'--------------------------------------------------------
	' 他ユーザにより更新が行われていないかをチェック
	'--------------------------------------------------------
	Select Case afValidate_Exist_UpdateOtherUser()
	Case SQL_NG
		objConn.RollbackTrans
		Exit Sub
	Case SQL_DATA_NONE
		'OK
	Case Else
		'他ユーザによる更新あり
		apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
		objConn.RollbackTrans
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 実テーブルの更新・削除
	'--------------------------------------------------------
	If Not afUpdateTable() Then
		Exit Sub
	End If
	
	objConn.CommitTrans
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
End Sub


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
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


Function afUpdateWork_Input_Sub(ByVal vRowNumber)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(1行(7レコード)単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xlngNinzu
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xlngBfrTenpoCd
	Dim xlngBusyoCd
	Dim xIdx
	
	afUpdateWork_Input_Sub = False
	
	For xIdx = 1 to 7  '1週間分
		'曜日をvIdxで判断
		xlngNinzu		= apRequestDataMap.GetLng("strNinzu" & xIdx & "_" & vRowNumber, 0)
		
		xlngBfrTenpoCd		= apRequestDataMap.GetLng("hidBeforeTenpoPageNum", 0)
		xlngBusyoCd			= apRequestDataMap.GetLng("BusyoCd_Row_" & vRowNumber, 0)
		
		Set xParameterList = New ParameterList
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WE_曜日別人員F] SET"
		xSql = xSql & " [必要人数] = ?"
		Call xParameterList.AddNumeric(xlngNinzu, 3, 0)	'必要人数, numeric(3, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(xlngBfrTenpoCd, 8, 0)		'店舗CD, numeric(8, 0)
		xSql = xSql & " AND [曜日] = ? "
		Call xParameterList.AddNumeric(xIdx, 1, 0)				'曜日, numeric(1, 0)
		xSql = xSql & " AND [部署CD] = ? "
		Call xParameterList.AddNumeric(xlngBusyoCd, 8, 0)			'部署CD, numeric(8, 0)
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
	Next
	
	afUpdateWork_Input_Sub = True
	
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
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [E_曜日別時間別人員F]"
	xSql = xSql & " WHERE [更新日付] > ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付, varchar(19)
	
	afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	afUpdateTable = False
	
	If Not afUpdateTable_BfrDELETE() Then
		Exit Function
	End If
	
	If Not afUpdateTable_INSERT() Then
		Exit Function
	End If
	
	afUpdateTable = True
	
End Function



Function afUpdateTable_BfrDELETE()
'************************************************************************
'*  関数名      : Function afUpdateTable_BfrDELETE
'*  機能概要    : 実テーブルの更新前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	afUpdateTable_BfrDELETE = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " DELETE FROM [E_曜日別時間別人員F] "
	xSql = xSql & " FROM [E_曜日別時間別人員F] "
	xSql = xSql & " INNER JOIN WE_曜日別人員F "
	xSql = xSql & " ON E_曜日別時間別人員F.企業CD = WE_曜日別人員F.企業CD "
	xSql = xSql & " AND E_曜日別時間別人員F.部署CD = WE_曜日別人員F.部署CD "
	xSql = xSql & " AND E_曜日別時間別人員F.店舗CD = WE_曜日別人員F.店舗CD "
	xSql = xSql & " AND E_曜日別時間別人員F.曜日 = WE_曜日別人員F.曜日 "
	xSql = xSql & " AND E_曜日別時間別人員F.時間 = WE_曜日別人員F.時間 "
	xSql = xSql & " AND E_曜日別時間別人員F.分   = WE_曜日別人員F.分 "
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & " AND 作成日時 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable(DELETE)(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afUpdateTable_BfrDELETE = True	
End Function


Function afUpdateTable_INSERT()
'************************************************************************
'*  関数名      : Function afUpdateTable_INSERT()
'*  機能概要    : 実テーブルの更新本処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	afUpdateTable_INSERT = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INSERT INTO [E_曜日別時間別人員F] "
	xSql = xSql & " SELECT [企業CD]   , "
	xSql = xSql & "        [店舗CD]   , "
	xSql = xSql & "        [部署CD]   , "
	xSql = xSql & "        [曜日]     , "
	xSql = xSql & "        [時間]     , "
	xSql = xSql & "        [分]       , "
	xSql = xSql & "        [必要人数] , "
	xSql = xSql & "        [平均売上金額],"
	xSql = xSql & "        ? AS [ﾕｰｻﾞID] , "
	xSql = xSql & "        ? AS [更新日付] "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'更新日付…Varchar(19)
	xSql = xSql & " FROM  [WE_曜日別人員F] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & "   AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_INSERT(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afUpdateTable_INSERT = True	
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		'"更新が終了しました。"
		xMessage = MSG_INF003
	Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>,
"strResultMessage"  : "<% = xMessage %>"
}
<%
End Sub
%>
