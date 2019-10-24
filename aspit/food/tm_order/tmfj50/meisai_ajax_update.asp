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
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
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
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
		apintResultCode = G_CON_RESULT_CODE_NG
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
	
End Sub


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
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_update.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [Z_プロトタイプ用]"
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable = False
	
	'実処理の実装は保留
	
	afUpdateTable = True
	
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
