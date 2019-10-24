<!-- portal_html.asp -->

<%
Sub asPortalHtml()
'************************************************************************
'*  関数名		: Sub asPortalHtml() 
'*  機能概要	: 売上ポータル部のHTMLを出力する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  更新履歴	: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'共通Include
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
'画面別Include
If apintPortal_ErrorCd = 0 Then
	Select Case apintPortal_DispMode
		Case 0, 2
			Call asMeisaiJavascript()
		Case 1
			Call asConfigJavascript()
	End Select
End If
%>
<script type="text/javascript" src="../taf000/portal.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../taf000/ss_frame.css?20180806">
<title>売上管理ポータル</title>
</head>

<body>

<div id="idDivMain">

	<div class="divHeader">

		<%'コマンド画面%>
		<div class="divCommand">
		<!--#INCLUDE FILE="../taf000/command.asp"-->
		</div>
		
		<%If apintPortal_DispMode = 1 Then%>
		<%'タイトル画面%>
		<div class="divTitle">
		<!--#INCLUDE FILE="../taf000/title.asp"-->
		</div>
		<%End If%>
		
	</div>

	<div class="divMain">
		<%
		If apintPortal_ErrorCd = 0 Then
			Select Case apintPortal_DispMode
				Case 0, 2	'★ データ表示の場合
					Call asMeisaiHtml()
				Case 1	'★ 設定表示の場合
					Call asConfigHtml()
			End Select
		Else
			%>
			<!--#INCLUDE FILE="../taf000/error.asp"-->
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
		'処理モード別レイヤー読込み
		Select Case apintPortal_DispMode
			Case 0, 2
				Call asCreateMeisaiPopUpHtml_Frame()
			Case 1
				Call asCreateConfigPopUpHtml_Frame()
		End Select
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
'*  機能概要	: 売上ポータル部のHTMLを出力する(スマートフォン向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  更新履歴	: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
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
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
Call asMeisaiJavascript_ForSmartPhone()
%>
<script type="text/javascript" src="../taf000/portal.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../taf000/ss_noframe.css?20180806">
<title>売上管理ポータル</title>
</head>
<body>

<div class="divMain">
	<%
	If apintPortal_ErrorCd = 0 Then
		Call asMeisaiHtml_ForSmartPhone()
	Else
		%>
		<!--#INCLUDE FILE="../taf000/error.asp"-->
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