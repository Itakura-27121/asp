<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/sys_portal/default.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 食の安心情報ポータル：開始画面
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*					: Rev 12.10.29 タイトル変更 by 鈴木
'************************************************************************
%>
<!--Revision 11.6.17-->
<%

	SESSION("PROCID") = "SFF000"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "商品検索"
	agintDefault_SystemId        = SYS_PORTAL_ID_ANSHIN
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
	agstrDefault_CssFilePass     = "../../safetyfood/sf/sff000/ss_frame.css"
	'End If
	If Request("hidRedirectUrl") <> "" Then
		agstrDefault_PortalPagePass  = "../" & Request("hidRedirectUrl")
	Else
		agstrDefault_PortalPagePass  = "../../../safetyfood/sf/sff000/portal.asp"
	End If
	'Call csOutputLogTxt(err.number, "(default.asp):" & err.Description & "【PortalPagePass】" & agstrDefault_PortalPagePass, "Debug", "sff000")

	agstrDefault_BackImageHeader = "sm_sf.gif"
	agstrDefault_BackImageCategory = "ssm_sf.gif"
	agstrDefault_MenuTitleImage = "title_sm_sf.gif"
	'メイン処理呼出
	Call asMain
%>

