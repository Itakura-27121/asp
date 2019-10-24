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
'*  機能概要	: 小口現金ポータル
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
%>
<!-- Revision 12.10.16 default.asp -->
<%


	SESSION("PROCID") = "TFF001"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "小口現金管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_KOGUCHI
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_SEE
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		agstrDefault_CssFilePass     = "../tf/tff000/ss_noframe.css"
		agstrDefault_PortalPagePass  = "../tf/tff000/portal.asp"
	Else
		agstrDefault_CssFilePass     = "../tf/tff000/ss_frame.css"
		agstrDefault_PortalPagePass  = "../../tf/tff000/portal.asp"
	End If
	agstrDefault_BackImageHeader = "sm_tf.gif"
	agstrDefault_BackImageCategory = "ssm_tf.gif"
	agstrDefault_MenuTitleImage = "title_sm_tf.gif"
	'メイン処理呼出
	Call asMain
%>

