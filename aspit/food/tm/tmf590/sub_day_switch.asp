<%@ Language=VBScript %>
<% Option Explicit %>
<!-- sub_day_switch -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->				<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->				<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->				<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: sub_day_switch.asp
'*	版数			: 001
'*	機能概要		: 日付切替時刻説明画面処理
'*	備考			:
'*	更新履歴		: 2014/04/24 Rev 14.4.24  版数を001とする by 樋野
'************************************************************************
	'メイン処理
	Call asMain
		
Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2014/04/24 Rev 14.4.24  版数を001とする by 樋野
'************************************************************************
Dim xKigyoCd
Dim xStartDay

%>
<!--#INCLUDE FILE="sub_day_switch_main.asp"-->
<%
	
End Sub

%>  
