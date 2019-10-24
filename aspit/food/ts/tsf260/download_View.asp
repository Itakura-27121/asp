<!-- download_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_View.asp
'*	機能概要		: 入荷予定・実績ダウンロード：ダウンロード画面HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Sub asCreateDownloadHtml(ByVal vStep)
'************************************************************************
'*	関数名			: Sub asCreateDownloadHtml
'*	機能概要		: ダウンロード画面のHTML出力
'*	引数			: ByVal vStep：1:ダウンロード条件画面、2:ダウンロード実行画面
'*	備考			:
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tsf260/tsf260.css">
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tsf260/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tsf260/title.asp"-->
	</div>

</div>

<div class="divMain">
	<%
	Select Case vStep
	Case 1
		Call asCreateDownloadHtml_Jyoken()
	Case 2
		Call asCreateDownloadHtml_Execute()
	End Select
	%>
</div>

<%'Ajaxタイムアウトメッセージ用%>
<div id="divTimeout" class="nodisp">
	<%	Call asMake_MessageHtml_Height(MSG_ERR001, "300px") %>
</div>
<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	'共通使用div読込み用
	Call csCommonDivHtml()
	'店舗検索用
	Call csCreateTenpoSearchHtml()
	'仕入先検索用
	Call asCreateShiiresakiSearchHtml()
	
	'JavaScript関連
	Call asCreateDownloadJavascript(vStep)
%>
</body>
</html>
<%
End Sub
%>
