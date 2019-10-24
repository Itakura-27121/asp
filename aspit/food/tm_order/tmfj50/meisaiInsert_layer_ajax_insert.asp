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
'*  ファイル名  : meisaiInsert_layer_ajax_insert.asp
'*  機能概要    : 登録処理時のajax処理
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
	Call asMain_Insert()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_Insert()
'************************************************************************
'*  関数名      : Sub asMain_Insert()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	objConn.BeginTrans
	
	'--------------------------------------------------------
	' 重複チェック
	'--------------------------------------------------------
	Select Case afValidate_Exist_ForInsert()
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		objConn.RollbackTrans
		Exit Sub
	Case SQL_DATA_NONE
		'OK
	Case Else
		'重複あり
		apintResultCode = G_CON_RESULT_CODE_DUPLICATE
		objConn.RollbackTrans
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 実テーブルへの登録
	'--------------------------------------------------------
	If Not afInsertTable() Then
		Exit Sub
	End If
	
	objConn.CommitTrans
	
End Sub


Function afValidate_Exist_ForInsert()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ForInsert
'*  機能概要    : 重複チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xlngProtoTypeCode
	Dim xSql
	Dim xParameterList
	
	xlngProtoTypeCode		= apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [Z_プロトタイプ用]"
	xSql = xSql & " WHERE [プロトタイプCD] = ?"
	Call xParameterList.AddNumeric(xlngProtoTypeCode, 8, 0)		'プロトタイプCD, numeric(8, 0)
	
	afValidate_Exist_ForInsert = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ForInsert(meisaiInsert_layer_ajax_insert.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertTable = False
	
	'実処理の実装は保留
	
	afInsertTable = True
	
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
		'"登録が終了しました。"
		xMessage = MSG_INF001
	Case G_CON_RESULT_CODE_DUPLICATE
		'"コード「{1}」は登録済みです。"
		xMessage = Replace(Replace(MSG_ERR042, "{0}", ""), "{1}", apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0))
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strResultMessage"  : "<% = xMessage %>",
"blnInsertFinished" : <% = cfIIf(apintResultCode = G_CON_RESULT_CODE_DUPLICATE, "false", "true") %>
}
<%
End Sub
%>
