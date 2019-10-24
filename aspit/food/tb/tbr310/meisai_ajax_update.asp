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
<!--#INCLUDE FILE="../tbr310/const.asp"-->
<!--#INCLUDE FILE="../tbr310/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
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
	apstrTenpoCD				= apRequestDataMap.GetStr("idTenpoSelector")
	apstrTenpoName				= apRequestDataMap.GetStr("idTenpoSelect_Name")
	apintTenpoNum				= apRequestDataMap.GetInt("idTenpoSelect_Num", 0)
	apintKigyoCD				= apRequestDataMap.GetStr("idKigyoSelector")
	aplngJugyoinCD				= apRequestDataMap.GetStr("txtJyugyoin")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())	'←引数になければ、現在時刻をセット
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apDateHyojiKbn				= apRequestDataMap.GetInt("intDateHyojiKbn", 1)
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
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************

	objConn.BeginTrans
	
'	※▼今後、実装する可能性があるため、コメントにしています。▼
'	'--------------------------------------------------------
'	' 他ユーザにより更新が行われていないかをチェック
'	'--------------------------------------------------------
'	Select Case afValidate_Exist_UpdateOtherUser()
'	Case SQL_NG
'		apintResultCode = G_CON_RESULT_CODE_NG
'		objConn.RollbackTrans
'		Exit Sub
'	Case SQL_DATA_NONE
'		'OK
'	Case Else
'		'他ユーザによる更新あり
'		apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
'		objConn.RollbackTrans
'		Exit Sub
'	End Select
'	※▲今後、実装する可能性があるため、コメントにしています。▲

	'--------------------------------------------------------
	' 実テーブルの更新・削除
	'--------------------------------------------------------
	If Not afUpdateTable() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.CommitTrans
	
End Sub


'※▼今後、実装する可能性があるため、コメントにしています。▼
'Function afValidate_Exist_UpdateOtherUser()
''************************************************************************
''*  関数名      : Function afValidate_Exist_UpdateOtherUser
''*  機能概要    : 他ユーザにより更新が行われていないかをチェック
''*  引数        : 無し
''*  戻り値      : SQL_NG        異常終了
''*              : SQL_DATA_NONE データ無し
''*              : SQL_SUCCESS   データあり
''*  備考        :
''*  更新履歴    : Rev 14.9.4 新規作成 by安田
''************************************************************************
'	Dim xSql
'	Dim xParameterList
'	
'	Set xParameterList = New ParameterList
'	'SQL文
'	xSql = "SELECT"
'	xSql = xSql & " *"
'	xSql = xSql & " FROM [SVB_研修者一覧]"
'	xSql = xSql & " WHERE [作成日時] > ?"
'	xSql = xSql & "   AND [表示区分] = ?"
'	xSql = xSql & "   AND [SESSIONID] = ?"
'	xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ? "
'	xSql = xSql & "   AND [企業CD] = ?"
'	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
'	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)	 	'表示区分, numeric(1, 0)
'	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
'	Call xParameterList.AddVarchar(cfGetServerName(), 20) 		 'ｻｰﾊﾞｰ名, varchar(20)
'	Call xParameterList.AddNumeric(apintKigyoCD, 8, 0)			'企業CD,Numeric(8, 0)
'	
'	afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
'	Set xParameterList = Nothing
'	
'End Function
'	※▲今後、実装する可能性があるため、コメントにしています。▲

Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_社員] SET"
	xSql = xSql & " [研修者区分] = 0 "
	xSql = xSql & ",[研修完了日] = SVB研修者一覧.選択研修完了日 "
	xSql = xSql & ",[ﾕｰｻﾞID] = ? "
	xSql = xSql & ",[更新日付] = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " FROM [M_社員] "
	xSql = xSql & " INNER JOIN( "
	xSql = xSql & "            SELECT 企業CD "
	xSql = xSql & "                  ,社員CD "
	xSql = xSql & "                  ,研修完了ﾌﾗｸﾞ "
	xSql = xSql & "                  ,選択研修完了日 "
	xSql = xSql & "              FROM SVB_研修者一覧 "
	xSql = xSql & "             WHERE [SESSIONID] = ? "
	xSql = xSql & "               AND [作成日時] = ? "
	xSql = xSql & "               AND [ｻｰﾊﾞｰ名] = ? "
	xSql = xSql & "               AND 研修完了ﾌﾗｸﾞ = 1 "
	xSql = xSql & "               AND 表示区分 = ? "
	xSql = xSql & "            ) SVB研修者一覧 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20) 		'ｻｰﾊﾞｰ名, varchar(20)
	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)		'表示区分, numeric(1, 0)
	xSql = xSql & "        ON M_社員.企業CD = SVB研修者一覧.企業CD "
	xSql = xSql & "       AND M_社員.社員CD = SVB研修者一覧.社員CD "
	xSql = xSql & " WHERE M_社員.企業CD = ? "
	xSql = xSql & "   AND M_社員.研修者区分 = 1 "
	Call xParameterList.AddNumeric(apintKigyoCD, 8, 0)			'企業CD,Numeric(8, 0)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'L_ログ登録
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	
	Set xParameterList = Nothing
	
	afUpdateTable = True
	
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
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
