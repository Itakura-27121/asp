<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmfi70/const.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名	: meisai_ajax_showLayer_setKamoku_js.asp
'*  機能概要	: 大分類変更時、科目設定を行うajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************

	'■変数宣言
	Dim apstrSelDaibunrui			'大分類CD
	Dim apstrSelKigyo				'企業CD
	
	Dim apstrDaibunrui				'結果

	'POSTされた値を取得
	apstrLogName       = cfRequestToCStr("strLogName")
	apstrSelDaibunrui  = cfRequestToCStr("hidSelDaibunrui")
	apstrSelKigyo      = cfRequestToCStr("hidSelKigyo")

	'--------------------------------------------------
	' セッションチェック
	'--------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------
	' データ取得処理実行
	'--------------------------------------------------
	'エラーコードクリア	
	apintDefault_ErrCd = 0

	'SQL実行
	Call asCreateSql_Kamoku
	
	If Cint(apintDefault_ErrCd) <> 0 Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<span id="idKamokuName"><%=apstrDaibunrui%></span>


<%
Sub asCreateSql_Kamoku()
'************************************************************************
'*  関数名      : Sub asCreateSql_Kamoku() 
'*  機能概要    : 科目表示画面のSQLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDaibunrui
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "           M_科目.科目名称 "
	xSql = xSql & "      FROM "
	xSql = xSql & "           M_科目 "
	xSql = xSql & "     WHERE "
	xSql = xSql & "           M_科目.企業CD = ?"
	Call xParameterList.AddNumeric(apstrSelKigyo, 8, 0)
	xSql = xSql & "       AND M_科目.科目CD = ( "
	xSql = xSql & "                             SELECT "
	xSql = xSql & "                                    科目CD "
	xSql = xSql & "                               FROM "
	xSql = xSql & "                                    M_大分類 "
	xSql = xSql & "                              WHERE "
	xSql = xSql & "                                    M_大分類.企業CD = ?"
	Call xParameterList.AddNumeric(apstrSelKigyo, 8, 0)
	xSql = xSql & "                                AND M_大分類.大分類CD = ?"
	Call xParameterList.AddNumeric(apstrSelDaibunrui, 4, 0)
	xSql = xSql & "                           ) "
	
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, apstrDaibunrui, "asCreateSql_Kamoku(meisai_ajax_showLayer_setKamoku.asp)" ,apstrLogName ,apblnConst_DebugMode)
		Case SQL_DATA_NONE
			apintDefault_ErrCd = SQL_DATA_NONE
			Exit Sub
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
			Exit Sub
	End Select

End Sub
%>
