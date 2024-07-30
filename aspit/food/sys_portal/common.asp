<!-- common.asp Rev 24.6.17-->

<%
'************************************************************************
'*  ファイル名	: common.asp
'*  機能概要	: 共通処理を定義
'*  備考		:
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'*              : Rev 24.6.17 V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
	'■変数宣言
	Const G_CON_IMG_BG_FOLDER     = "../common_t/images/background/"
	Const G_CON_IMG_PORTAL_FOLDER = "../common_t/images/portal/"
	Const G_CON_IMG_LOGO_FOLDER   = "../common_t/images/company_logo/"
	Const G_CON_FILENM_ASPIT_LOGO  = "aspit.gif"
	Const G_CON_IMG_BTN_PORTAL_MENU_LIST = "../common_t/images/button/PortalMenulist.gif?20240617"
	Const G_CON_IMG_BTN_PORTAL_MENU_LIST_ON = "../common_t/images/button/PortalMenulist_On.gif?20240617"
	Const G_CONL_CSS_FRAME  = "ss_frame.css?20240617"

%>


<%
Function afGetUserKbn()
'************************************************************************
'*  関数名		: Function afGetUserKbn() 
'*  機能概要	: ユーザ区分を取得する
'*  引数		: 無し
'*  戻り値		: 2：仕入先、3：企業、6：メーカー
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Select Case Session("Wk_ComType")
		Case "2"
			afGetUserKbn = 2
		Case "6"
			afGetUserKbn = 6
		Case Else
			afGetUserKbn = 3
	End Select
End Function
%>

<%
Sub asErrorHtml_Frame(xSystemId, xErrorCd)
'************************************************************************
'*  関数名		: Function asErrorHtml_Frame() 
'*  機能概要	: エラー画面に遷移する(フレーム画面用)
'*  引数		: xSystemId : システムID
'*				: xErrorCd  : エラーCD
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</head>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?hidSystemId=<%= xSystemId%>&hidErrorCd=<%= CStr(xErrorCd)%>&hidFlagFrame=1";
}
//-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>

<%
Sub asErrorHtml_NoFrame(xSystemId, xErrorCd)
'************************************************************************
'*  関数名		: Function asErrorHtml_NoFrame() 
'*  機能概要	: エラー画面に遷移する(フレームなし画面用)
'*  引数		: xSystemId : システムID
'*				: xErrorCd  : エラーCD
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xUrl
	xUrl = ""
	xUrl = xUrl & "error.asp"
	xUrl = xUrl & "?hidSystemId=" & xSystemId
	xUrl = xUrl & "&hidErrorCd=" & xErrorCd
	xUrl = xUrl & "&hidFlagFrame=0"
	Response.Redirect(xUrl)
End Sub
%>

