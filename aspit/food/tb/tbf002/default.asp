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
'*  機能概要	: 勤怠ポータル
'*  備考		: 
'*  更新履歴	: 2011/05/06 Ver 001 版数を001とする  by 鈴木
'*				: Rev 12.9.4 新勤怠管理対応4次　by 高木
'*              : Rev 22.1.31  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<!-- Revision 22.1.31 default.asp -->
<%

	SESSION("PROCID") = "TBF002"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "勤怠管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_KINTAI
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_SOR
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		agstrDefault_CssFilePass     = "../tb/tbf000/ss_noframe.css"
		agstrDefault_PortalPagePass  = "../tb/tbf000/portal.asp"
	Else
		agstrDefault_CssFilePass     = "../tb/tbf000/ss_frame.css?20220131a"
		agstrDefault_PortalPagePass  = "../../tb/tbf000/portal.asp"
	End If
	agstrDefault_BackImageHeader = "sm_tb.gif"
	agstrDefault_BackImageCategory = "ssm_tb.gif"
	agstrDefault_MenuTitleImage = "title_sm_tb.gif"
	'メイン処理呼出
	Call asMain
%>

