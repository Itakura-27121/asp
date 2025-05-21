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
'*  機能概要	: 小口現金ポータル
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*				: Rev 21.7.30 【保守対応】 No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'*				: Rev 25.5.21 V2A9-1236 売上管理　カレンダーのコメント入力が後日消えてしまう (help-13854) by 廣瀬
'************************************************************************
%>
<!-- Revision 25.5.21 default.asp -->
<%

	SESSION("PROCID") = "TFF000"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "小口現金管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_KOGUCHI
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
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

