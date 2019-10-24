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
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : inputBikou_layer_ajax_insert.asp
'*  機能概要    : 発注書備考入力レイヤー一時保存処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
	Dim apintRecordCount
	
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
	apintRecordCount			= apRequestDataMap.GetInt("lngRecordCnt_InputBikou", 0)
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
	Call asMain_InputBikou()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_InputBikou()
	
Sub asMain_InputBikou()
'************************************************************************
'*  関数名      : Sub asMain_InputBikou()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngHacchuSakiShiiresaki	'発注先仕入先CD
	Dim xstrBikou3					'備考3
	Dim xstrNouhinBikou				'納品備考
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	
	Set xParameterList = New ParameterList
	For xIdx = 0 To apintRecordCount - 1
		xlngHacchuSakiShiiresaki	= apRequestDataMap.GetLng("lngHacchusakiShiiresaki_InputBikou_" & xIdx, 0)
		xstrBikou3					= apRequestDataMap.GetStr("strBikou3_InputBikou_" & xIdx)
		xstrNouhinBikou				= apRequestDataMap.GetStr("strNouhinBikou_InputBikou_" & xIdx)
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WTN_発注代行入力_備考] SET"
		xSql = xSql & " [備考3] = ?"
		Call xParameterList.AddVarchar(xstrBikou3, 100)				'備考3, varchar(100)
		xSql = xSql & ",[納品備考] = ?"
		Call xParameterList.AddVarchar(xstrNouhinBikou, 50)			'納品備考, varchar(50)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
		xSql = xSql & " AND [発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(xlngHacchuSakiShiiresaki, 8, 0)	'発注先仕入先CD, numeric(8, 0)
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "asMain_InputBikou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintResultCode = G_CON_RESULT_CODE_NG
		End If
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	
End Sub


Sub asCreateJSON_InputBikou()
'************************************************************************
'*  関数名      : Sub asCreateJSON_InputBikou()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		xMessage = "入力内容を保存しました。<br>入力を確定するには更新を実行して下さい。"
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
