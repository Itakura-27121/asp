<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->
<%
Call  asDelete_WorkTable()

'************************************************************************
'*  ファイル名	: ajax_Delete_WorkTable.asp
'*  機能概要	: WTS_振替伝票MF_ﾒﾆｭｰ食材/食材テーブルのレコード削除
'*  備考		:
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function asDelete_WorkTable()

	Dim objBASP
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
    Dim xResultCode
    Dim xlngLogonKigyoCd
    Dim xintShoriKbn        '-- 処理区分　1:WTS_振替伝票MF_食材 2:WTS_振替伝票MF_ﾒﾆｭｰ食材

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList

    xlngLogonKigyoCd       = cfTryCLng(Trim(Session("wk_ComCd")), 0)                '-- ログオン企業CD
	'--------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'--------------------------------------------------
    apstrLogName            = cfRequestToCStr("strLogName")
    apstrStartUpDateTime    = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP) '-- アプリケーション起動日時
    xintShoriKbn            = cfRequestToCLng("intShoriKbn", 0)
	

    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------
	' メイン処理
	'--------------------
	
	' ■■ワークテーブルのレコード削除■■
	xSql = ""	
	' DELETE
	Select Case xintShoriKbn
    Case 1
    	xSql = xSql & " DELETE FROM [WTS_振替伝票MF_食材]"
    Case 2
    	xSql = xSql & " DELETE FROM [WTS_振替伝票MF_ﾒﾆｭｰ食材]"
    Case 3
    	xSql = xSql & " DELETE FROM [WTS_振替伝票MF_ﾒﾆｭｰ]"
    End Select

	' WHERE
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
    xSql = xSql & " AND [作成日時] =  ?"
	Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)		'作成日時:Varchar(19)
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asDelete_WorkTable(ajax_Delete_WorkTable.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End If

	Set xParameterList = Nothing	

	'--------------------------------------------------------
	' 返却データ作成（HTML作成）
	'--------------------------------------------------------
	Response.Clear()

	Select Case apintDefault_ErrCd
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE			'-- 処理タイムアウト
		Call afReturnErrorHtml("timeout","")
	Case G_CON_RESULT_CODE_NG						    '-- エラー発生
		Call afReturnErrorHtml("err","")
	End Select    
    '--------------------------------------------------
	' DB切断
	'--------------------------------------------------
	cfCloseDatabase

End Function

Function afReturnErrorHtml(xResultWord,xReturnItems)
'************************************************************************
'*  関数名		: Function afReturnErrorHtml() 
'*  機能概要	: 呼び出し元にコードを返却する
'*  引数		: xResultWord：処理結果
'*				: xReturnItems：返却アイテム
'*  備考		: 
'*  更新履歴    : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************		
%>
	<div>
		  <input type="hidden" id="idResult" 		value="<% = xResultWord %>" />
		  <input type="hidden" id="idReturnItems"	value="<% = xReturnItems %>" />
	</div>
<%
End Function
%>