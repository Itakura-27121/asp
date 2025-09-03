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
'*  機能概要	: 
'*  備考		: 
'*  更新履歴	: Rev 11.5.6   新規作成 by 鈴木
'*  			: Rev 12.3.27  年月日のプルダウン化 by 吉村
'*  			: Rev 12.12.6  日報表示設定に売上以外の項目が表示される不具合を修正 by 田坂
'*  			: Rev 13.1.16  直営/FC別の表示機能追加 by 井上
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'*  			: Rev 14.6.26 全日付にてコメント入力可能に変更 by酒匂
'*  			:             Android iframeによる画面要素(javascript)スクロールしない不具合対応 by tamura
'*				: Rev 14.10.15 includeの見直し　by 江崎
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'*              : Rev 18.9.18 No.18_014 ポータル機能強化 by 鈴木
'*              : Rev 19.5.29 タイムアウト対応(help-4064) by 末永
'*              : Rev 21.1.18  No.223 売上モジュールにおける仕入価格表示の改修（s-1097） by 鈴木
'*				: Rev 21.7.30 【保守対応】 No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'*				: Rev 25.5.21 V2A9-1236 売上管理　カレンダーのコメント入力が後日消えてしまう (help-13854) by 廣瀬
'*				: Rev 25.9.2  V2A9-1257 売上ポータルエラー (help-14140) by 堺
'************************************************************************
%>
<!--Revision 25.9.2-->
<%

	SESSION("PROCID") = "TAF000"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "売上管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_URIAGE
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
	
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		agstrDefault_CssFilePass     = "../ta/taf000/ss_noframe.css"
		agstrDefault_PortalPagePass  = "../ta/taf000/portal.asp"
	Else
		agstrDefault_CssFilePass     = "../ta/taf000/ss_frame.css"
		agstrDefault_PortalPagePass  = "../../ta/taf000/portal.asp"
        
        '初期表示画面判定
        If Trim(CStr(Request("hidTopPortal"))) <> "" Then
            agstrDefault_PortalPagePass  = "../../" & Trim(CStr(Request("hidTopPortal"))) & "/default.asp"
        End If
        
	End If
	agstrDefault_BackImageHeader = "sm_ta.gif"
	agstrDefault_BackImageCategory = "ssm_ta.gif"
	agstrDefault_MenuTitleImage = "title_sm_ta.gif"
	'メイン処理呼出
	Call asMain
%>

