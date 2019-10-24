<!-- default_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_View.asp
'*	機能概要		: 週間管理報告書：HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************

Sub asCreateErrorHtml()
'************************************************************************
'*	関数名			: Sub asCreateErrorHtml
'*	機能概要		: 初期処理エラー時のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	'内部変数apblnIsErrorで分岐する
	Call asCreateHtml()
End Sub

Sub asCreateHtml()
'************************************************************************
'*	関数名			: Sub asCreateHtml
'*	機能概要		: 週間管理報告書のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xMainCSS
	xMainCSS = TA_CSS
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<title><% = apstrTitle %></title>
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
</head>
<body>
<div class="divHeader">
	<table>
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="divCommand">
			<!--#INCLUDE FILE="../tara10/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
			<!--#INCLUDE FILE="../tara10/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>
<div class="divMain" id="divMain">
	<%'メイン部分%>
	<%
		If Not(apblnIsError) Then
			Call asCreateReportHtml()
		End If
	%>
</div>

<div id="divReport" class="clearfix nodisp"></div>
<div id="divReport_Message" class="<% = cfIIf(apblnIsError, "", "nodisp") %>">
	<table width="90%" height="50px">
	<tr>
		<td width="90%" height="50px" align="center" valign="middle">
			<span id="idMessage" class="forMessage"><% = apstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%'Ajaxタイムアウトメッセージ用%>
<div id="divTimeout" class="nodisp">
	<%	Call asMake_MessageHtml_Height(MSG_ERR001, "300px") %>
</div>
<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	'共通使用div読込み用
	Call csCommonDivHtmlSecond()
	'店舗検索用
	Call csCreateTenpoSearchHtml()
	
	'JavaScript関連
	Call asCreateReportJavascript()
%>
</body>
</html>
<%
End Sub
%>

