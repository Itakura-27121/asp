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
'*  機能概要	: マイメニューポータル
'*  備考		: 
'*  更新履歴	: 2011/05/30 Ver 001 版数を001とする  by 鈴木
'************************************************************************
%>
<!--Revision 11.5.30-->
<%

	SESSION("PROCID") = "MYM000"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "マイメニュー"
	agintDefault_SystemId        = SYS_PORTAL_ID_MYMENU
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
	If afIsUseFrame() Then
		agstrDefault_CssFilePass     = "../mymenu/my000/ss_frame.css"
		agstrDefault_PortalPagePass  = "../../mymenu/my000/portal.asp"
	Else
		agstrDefault_CssFilePass     = "../mymenu/my000/ss_noframe.css"
		agstrDefault_PortalPagePass  = ""
	End If
	agstrDefault_BackImageHeader = "sm_my.gif"
	agstrDefault_BackImageCategory = "ssm_my.gif"
	agstrDefault_MenuTitleImage = "title_sm_my.gif"
	'メイン処理呼出
	Call asMain
%>

