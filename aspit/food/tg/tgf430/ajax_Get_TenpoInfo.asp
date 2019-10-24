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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<%
'************************************************************************
'*  モジュール名    : ajax_Get_TenpoInfo.asp
'*  機能概要        : 振替元店舗情報を取得する
'*  備考            : 
'*  更新履歴        : Rev 13.11.19 新規作成 by 成尾
'*                  : Rev 14.6.13  引継パラメータ変更(店舗Idx→店舗CD) by 福岡
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xTenpoNo

	Dim xGetColumn
	Dim xMotoSaki

	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
    Dim xResultCode

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If	

	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------

    xTenpoNo     = Trim(CLng(Request("strTenpoCd")))
    xGetColumn   = Trim(CLng(Request("strGetColumn")))
    xMotoSaki    = Trim(CLng(Request("strMotoSaki")))
	

	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(ajax_Get_TenpoInfo.asp):" & err.Description, "Error", "tgf430")
		Response.End()
	End If

	'--------------------------------------------------------
	' 店舗情報取得
	'--------------------------------------------------------	
	Set xParameterList = New ParameterList
	xSql = "SELECT"

    If xGetColumn <> 1 Then
	    xSql = xSql & " [MT_店舗選択表示].[表示店舗区分]"
	Else
	    xSql = xSql & " [MT_店舗選択表示].[表示店舗CD]"
    End If
	xSql = xSql & " FROM [MT_店舗選択表示] WITH(NOLOCK)"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & Session("Wk_ComCD")
	xSql = xSql & " AND 表示順 = " & xTenpoNo

	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ajax_Get_TenpoInfo.asp)", "tgf430", xblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
		Set xParameterList = Nothing
		Call cfCloseDatabase
        Response.Clear()
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"timeout","err"))
		Response.End()
    End Select

	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()

    If xGetColumn <> 1 Then
    	Response.Write "<input type='hidden' id='idFurikaeMotoTenpoSelector_TenpoKbn' value='" & xDataListTbl(0,0) & "'>"
    Else
        If xMotoSaki = 1 Then
	        Response.Write "<input type='text' id='idFurikaeMotoTenpoSelector_TenpoCd' value='" & xDataListTbl(0,0) & "'>"
        Else
	        Response.Write "<input type='text' id='idFurikaeSakiTenpoSelector_TenpoCd' value='" & xDataListTbl(0,0) & "'>"
        End If
    End If

%>
