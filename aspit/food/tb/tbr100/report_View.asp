<!-- report_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View.asp
'*	機能概要		: 勤怠集計表(部署)：HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************

Sub asCreateReportHtml()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml
'*	機能概要		: 勤怠集計表(部署)のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
Dim xMainCSS
Dim xSubCSS
	xMainCSS = TB_CSS
	xSubCSS = "../tbr100/tbr100.css"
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
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
<link rel="StyleSheet" type="text/css" href="<% = xSubCSS %>">
<title><% = apstrTitle %></title>
</head>
<body style="margin:0px; padding:0px;">
<div id="idDivMain"> 
<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tbr100/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:500px;">
	<!--#INCLUDE FILE="../tbr100/title.asp"-->
	</div>

</div>

<div class="divMain" id="divKensakuMeisai" style="width:500px;">
	<%
	If apblnShowActionBtn Then
		'共通検索部
		Call asCreateReportHtml_1()
		%>
		<div id="divWrapMeisai">
		<%
		Select Case apintPhase
		Case 1
		Case 2
			Call asCreateReportHtml_2()
		End Select
		%>
		</div>
		<%
	Else
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
	End If
	%>
</div>
<%'画面遷移用フォーム%>
<form action="" method="post" name="frmMovePage" onsubmit="return false">
<input type="hidden" name="hidPageMove"		 value="1">
<input type="hidden" name="hidSearchJyoken">
<input type="hidden" name="hidHizuke">
<input type="hidden" name="hidKikanJyoken"	 value="<% = apintKikanJyoken %>">
<input type="hidden" name="hidFromY"		 value="<% = apstrFromY %>">
<input type="hidden" name="hidFromM"		 value="<% = apstrFromM %>">
<input type="hidden" name="hidFromD"		 value="<% = apstrFromD %>">
<input type="hidden" name="hidToY"			 value="<% = apstrToY %>">
<input type="hidden" name="hidToM"			 value="<% = apstrToM %>">
<input type="hidden" name="hidToD"			 value="<% = apstrToD %>">
<input type="hidden" name="hidKigyoCd"		 value="<% = apstrKigyo %>">
<input type="hidden" name="hidTenpo"		 value="<% = apstrTenpo %>">
<input type="hidden" name="hidShainKbn"		 value="<% = apintShowShainKbn %>">
<input type="hidden" name="hidCurrentTenpo">
<input type="hidden" name="hidBackUrl"		 value="<% = Request.ServerVariables("PATH_INFO") %>">
<input type="hidden" name="hidBackInfo"		 value="<% = apPageInfomation.GetStringPageInfo() %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%'Ajaxタイムアウトメッセージ用%>
<div id="divTimeout" class="nodisp">
	<%	Call asMake_MessageHtml_Height(MSG_ERR001, "300px") %>
</div>

</div>

<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	'共通使用div読込み用
	Call csCommonDivHtml()
	'店舗検索レイヤー用
	Call csCreateTenpoSearchHtml()
%>

<%
	'JavaScript関連
	Call asCreateJavascript()
%>
</body>
</html>
<%
End Sub
%>
