<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.1.31-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../sys_portal/default.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 勤怠ポータル(勤怠・シフト共通)
'*  備考        : 
'*  更新履歴    : Rev 12.9.13 新規作成 by 西野
'*              : Rev 21.8.13 No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'*              : Rev 22.1.31  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<%

	SESSION("PROCID") = "TEF000"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "シフト管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_SHIFT
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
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

