<!-- portal_html.asp -->

<%
Sub asPortalHtml()
'************************************************************************
'*  関数名		: Sub asPortalHtml() 
'*  機能概要	: 小口現金ポータル部のHTMLを出力する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'共通Include
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
'画面Include
If apintPortal_ErrorCd = 0 Then
	Call asMeisaiJavascript()
End If
%>
<script type="text/javascript" src="portal.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TF_CSS%>">
<link rel="StyleSheet" type="text/css" href="ss_frame.css">
<title>小口現金管理ポータル</title>
</head>

<body>

<div id="idDivMain">

	<div class="divHeader">
	
		<%'コマンド画面%>
		<div class="divCommand">
		<!--#INCLUDE FILE="../tff000/command.asp"-->
		</div>

		<%'タイトル画面%>
<!--	
		<div class="divTitle">
		</div>
-->
	</div>

	<div class="divMain">
		<%
		If apintPortal_ErrorCd = 0 Then
			Call asMeisaiHtml()
		Else
			%>
			<!--#INCLUDE FILE="../tff000/error.asp"-->
			<%
		End If
		%>
	</div>

	<%
	'共通使用div読込み用
	Call csCommonDivHtml()
	If apintPortal_ErrorCd = 0 Then
		'店舗検索画面
		Call csCreateTenpoPortalSearchHtml()
		'レイヤー読込み
		Call asCreateMeisaiPopUpHtml_Frame()
	End If
	%>
</div>

</body>
</html>

<%
End Sub
%>

<%
Sub asPortalHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asPortalHtml_ForSmartPhone() 
'*  機能概要	: 小口現金ポータル部のHTMLを出力する(スマートフォン向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%
'共通Include
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call asMeisaiJavascript_ForSmartPhone()
%>
<script type="text/javascript" src="portal.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TF_CSS%>">
<link rel="StyleSheet" type="text/css" href="ss_noframe.css">
<title>小口現金管理ポータル</title>
</head>
<body>

<div class="divMain">
	<%
	If apintPortal_ErrorCd = 0 Then
		Call asMeisaiHtml_ForSmartPhone()
	Else
		%>
		<!--#INCLUDE FILE="../tff000/error.asp"-->
		<%
	End If
	%>
</div>

<%
'共通使用div読込み用
Call csCommonDivHtml_NoFrame()

If apintPortal_ErrorCd = 0 Then
	Call csCreateTenpoPortalSearchHtml_NoFrame()
End If
%>
</body>
</html>
<%
End Sub
%>