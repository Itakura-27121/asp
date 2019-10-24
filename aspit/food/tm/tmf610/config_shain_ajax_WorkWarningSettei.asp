<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="config_shain_Control.asp"-->

<%
'************************************************************************
'*  ファイル名  : config_shain_ajax.asp
'*  機能概要    : SQLデータ取得のajax処理
'*  備考        : 労働時間警告管理設定セレクト部の制御
'*              : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'*				: Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************
	'■変数宣言
	Dim xRequestDataMap
	Dim apintInitValue
	Dim apWorkTimeWarningTbl()	'勤務時間警告管理区分データ
	Dim apWorkTimeWarningCnt	'勤務時間警告管理区分件数
	
	'■定数宣言

	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	Set xRequestDataMap		= New RequestDataMap
	apstrTenpoCd			= xRequestDataMap.GetStr("selTenpo")
	If afIsTMF611() Then
		agstrKigyoCd = cfNullToDefault(CStr(Request("hidKigyoCd")), CStr(SESSION("WK_ComCD")))
	Else
		agstrKigyoCd = CStr(SESSION("WK_ComCD"))
	End If
	apintInitValue = cfNullToDefault(Request("hidInitValue"),-1)
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateHTML()
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'*				: Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************
	'労働時間警告管理設定データ取得
	If Not(afGetKigyoHenkeiSyosaiPatternData(apWorkTimeWarningTbl,apWorkTimeWarningCnt)) Then
		Call asGotoErrorPage
		Exit Sub
	End If
End Sub



Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateJSON_BackData()
'*  機能概要    : 結果HTML返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<option value="-1"></option>
	<% Call csMakeList(apWorkTimeWarningTbl, 1, 2, apintInitValue, False, apWorkTimeWarningCnt) %>
<%
End Sub
%>
