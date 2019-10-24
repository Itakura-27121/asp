<!-- report_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View.asp
'*	機能概要		: 勤怠一覧表：HTML出力asp
'*	備考			: 
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************

Sub asCreateReportHtml()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml
'*	機能概要		: 勤怠一覧表のHTML出力
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xMainCSS
Dim xSubCSS
	xMainCSS = TB_CSS
	xSubCSS = "../tbr020/tbr020.css?v120409"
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
	<!--#INCLUDE FILE="../tbr020/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:810px;">
	<!--#INCLUDE FILE="../tbr020/title.asp"-->
	</div>

</div>

<div class="divMain" id="divKensakuMeisai" style="width:810px;">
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
<form action="../../tb/tbf05<% = cfIIf(apintFcMode = 1, 1, 0) %>/default.asp" method="post" name="frmMovePage_KintaiNyuryoku" onsubmit="return false">
<input type="hidden" name="hidPageMove"		 value="1">
<input type="hidden" name="hidSearchJyoken"	 value="<% = cfIIf(apintSearchJyoken = 0, 0, 1) %>">
<input type="hidden" name="hidFromY"		 value="<% = apstrFromY %>">
<input type="hidden" name="hidFromM"		 value="<% = apstrFromM %>">
<input type="hidden" name="hidFromD"		 value="<% = apstrFromD %>">
<input type="hidden" name="hidToY"			 value="<% = apstrToY %>">
<input type="hidden" name="hidToM"			 value="<% = apstrToM %>">
<input type="hidden" name="hidToD"			 value="<% = apstrToD %>">
<input type="hidden" name="hidKigyoCd"		 value="<% = apstrKigyo %>">
<input type="hidden" name="hidTenpo"		 value="<% = apstrTenpo %>">
<input type="hidden" name="hidBusho"		 value="<% = apstrBusho %>">
<input type="hidden" name="hidKanriKbnType"	 value="<% = apintKanriKbnType %>">
<input type="hidden" name="hidKanriKbn"		 value="<% = apstrKanriKbn %>">
<input type="hidden" name="hidKanriKbn1"	 value="<% = apstrKanriKbn1 %>">
<input type="hidden" name="hidKanriKbn2"	 value="<% = apstrKanriKbn2 %>">
<input type="hidden" name="hidKanriKbn3"	 value="<% = apstrKanriKbn3 %>">
<input type="hidden" name="hidShainCd"		 value="<% = apstrJyugyoin %>">
<input type="hidden" name="hidSelTenpo"		 value="">
<input type="hidden" name="hidBackUrl"		 value="<% = Request.ServerVariables("PATH_INFO") %>">
<input type="hidden" name="hidBackInfo"		 value="<% = apPageInfomation.GetStringPageInfo() %>">
<%
	'セッションチェック用hidden項目apintShowShainKbn
	Call csSessionCheck_hiddenHtml()
%>
</form>

<form action="../../tb/tbr25<% = apintFcMode %>/default.asp" method="post" name="frmMovePage_Keikokusha" onsubmit="return false">
<input type="hidden" name="hidPageMove"		 value="1">
<input type="hidden" name="hidSearchJyoken"	 value="2">
<input type="hidden" name="hidFromY"		 value="<% = apstrFromY %>">
<input type="hidden" name="hidFromM"		 value="<% = apstrFromM %>">
<input type="hidden" name="hidFromD"		 value="<% = apstrFromD %>">
<input type="hidden" name="hidToY"			 value="<% = apstrToY %>">
<input type="hidden" name="hidToM"			 value="<% = apstrToM %>">
<input type="hidden" name="hidToD"			 value="<% = apstrToD %>">
<input type="hidden" name="hidKigyoCd"		 value="<% = apstrKigyo %>">
<input type="hidden" name="hidTenpo"		 value="<% = apstrTenpo %>">
<input type="hidden" name="hidBusho"		 value="<% = apstrBusho %>">
<input type="hidden" name="hidKanriKbnType"	 value="<% = apintKanriKbnType %>">
<input type="hidden" name="hidKanriKbn"		 value="<% = apstrKanriKbn %>">
<input type="hidden" name="hidKanriKbn1"	 value="<% = apstrKanriKbn1 %>">
<input type="hidden" name="hidKanriKbn2"	 value="<% = apstrKanriKbn2 %>">
<input type="hidden" name="hidKanriKbn3"	 value="<% = apstrKanriKbn3 %>">
<input type="hidden" name="hidShainKbn"		 value="<% = cfIIf(apintShowShainKbn = 9, 2, apintShowShainKbn) %>">
<input type="hidden" name="hidShainCd"		 value="<% = apstrJyugyoin %>">
<input type="hidden" name="hidDispKbn"		 value="1">
<input type="hidden" name="hidCurrentTenpo">
<input type="hidden" name="hidCurrentShainCd">
<input type="hidden" name="hidBackUrl"		 value="<% = Request.ServerVariables("PATH_INFO") %>">
<input type="hidden" name="hidBackInfo"		 value="<% = apPageInfomation.GetStringPageInfo() %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
	If apblnShowBackToPreUrlBtn Then
		'戻る用フォーム
%>
<form action="<% = Request("hidBackUrl") %>" method="post" name="frmBackToPrePage" onsubmit="return false">
<input type="hidden" name="hidPageMove"		 value="2">
<input type="hidden" name="hidBackInfo"		 value="<% = Request("hidBackInfo") %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
	End If
%>
<%'Ajaxタイムアウトメッセージ用%>
<div id="divTimeout" class="nodisp">
	<%	Call asMake_MessageHtml_Height(MSG_ERR001, "300px") %>
</div>

</div>
<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	'共通使用div読込み用
	Call csCommonDivHtmlSecond()
	'店舗検索レイヤー用
	Call csCreateTenpoSearchHtml()
	'従業員検索レイヤー用
	Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)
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