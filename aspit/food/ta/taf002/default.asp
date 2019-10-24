<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../sys_portal/default.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数		: 001
'*  機能概要	: 
'*  備考		: FCザー本部起動時専用
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする  by 鈴木
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'************************************************************************
%>
<!--Revision 13.4.1-->
<%

	SESSION("PROCID") = "TAF002"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "売上管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_URIAGE
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_SOR
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		agstrDefault_CssFilePass     = "../ta/taf000/ss_noframe.css"
		agstrDefault_PortalPagePass  = "../ta/taf000/portal.asp"
	Else
		agstrDefault_CssFilePass     = "../ta/taf000/ss_frame.css"
		agstrDefault_PortalPagePass  = "../../ta/taf000/portal.asp"
	End If
	agstrDefault_BackImageHeader = "sm_ta.gif"
	agstrDefault_BackImageCategory = "ssm_ta.gif"
	agstrDefault_MenuTitleImage = "title_sm_ta.gif"
	'メイン処理呼出
	Call asMain
%>

