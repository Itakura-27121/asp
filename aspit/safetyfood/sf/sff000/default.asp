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
'*                  : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*  			    : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*  			    : Rev 25.6.9 V2A9-1090 食の安心情報サービス通知機能追加（s-1329）by 伊藤
'************************************************************************
%>
<!--Revision 25.6.9-->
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

