<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript.asp"-->

<%
'************************************************************************
'*  モジュール名    : ajax_Get_FurikaeHonbuTankaSeigyoInfo.asp
'*  機能概要        : M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞを取得する
'*  備考            : 
'*  更新履歴        : Rev 22.4.15  新規作成 by 横尾
'************************************************************************

  
	'■変数宣言
	'・引継パラメータ
	Dim xblnDebugMode			'デバッグモードフラグ

	Dim xGetColumn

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


	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(ajax_Get_FurikaeHonbuTankaSeigyoInfo.asp):" & err.Description, "Error", "tgf430")
		Response.End()
	End If

	'--------------------------------------------------------
	' 店舗情報取得
	'--------------------------------------------------------	
	Set xParameterList = New ParameterList
	xSql =        "SELECT"
	xSql = xSql & "[M_在庫ｺﾝﾄﾛｰﾙ].[振替機能本部単価表示制御ﾌﾗｸﾞ]"
	xSql = xSql & "FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"
    xSql = xSql & "WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = " & Session("Wk_ComCD")
	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ajax_Get_FurikaeHonbuTankaSeigyoInfo.asp)", "layer_shokuzai", xblnDebugMode)

  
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
    Response.Write "<input type='hidden' id='idFurikaeHonbuTankaFlg' value='" & xDataListTbl(0,0) & "'>"

  
%>
