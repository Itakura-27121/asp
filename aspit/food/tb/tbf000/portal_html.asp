<!-- portal_html.asp -->

<%
Sub asPortalHtml()
'************************************************************************
'*  関数名      : Sub asPortalHtml() 
'*  機能概要    : 勤怠ポータル部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成　by 高木
'*              : Rev 14.10.27 勤怠シフト４次対応(警告詳細選択 追加) by 藤本
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'*              : Rev 22.1.31  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xMessage 'ｴﾗｰﾒｯｾｰｼ用変数ﾞ
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
'共通Include
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
'画面別Include
If apintPortal_ErrorCd = 0 Then
	Select Case apintPortal_DispMode
		Case 0, 2, 4
			Call asMeisaiJavascript()
		Case 1
			Call asConfigJavascript()
		Case 3
			Call asConfigSecurityJavascript()
		Case 5
			Call asConfigWarningJavascript()
		Case 7
			Call asConfigWarningDetailsJavascript()
		Case 11
			Call asConfigWarningDetailsSelectJavascript()
	End Select
End If
%>
<script type="text/javascript" src="../tbf000/portal.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS%>">
<%
select case apintPortal_DispMode
case 1,3,5,6,7,8,11
	%>
	<link rel="StyleSheet" type="text/css" href="<%= TM_CSS%>">
	<%
end select
%>
<link rel="StyleSheet" type="text/css" href="../tbf000/ss_frame.css?20220131a">
<title>勤怠管理ポータル</title>
</head>

<body>

<div id="idDivMain">

	<div class="divHeader">

		<%'コマンド画面%>
		<div class="divCommand">
		<!--#INCLUDE FILE="../tbf000/command.asp"-->
		</div>
			
		<%
		select case apintPortal_DispMode
		case 1,3,5,6,7,8,9,10,11
			'タイトル画面
			%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tbf000/title.asp"-->
			</div>
		<%
		End select
		%>
	</div>

	<div class="divMain">
		<%
		If apintPortal_ErrorCd = 0 Then
			Select Case apintPortal_DispMode
				Case 0, 2, 4		'★ データ表示の場合
					Call asMeisaiHtml()
				Case 1				'★ 基本設定表示の場合
					Call asConfigHtml()
				Case 3				'★ セキュリティ設定表示の場合
					Call asConfigSecuritySearchHtml()
				Case 5			'★ 警告設定表示の場合
					Call asConfigWarningHtml()
				Case 7				'★ 警告詳細設定表示の場合
					Call asConfigWarningDetailsHtml()
				case 6, 8			'★ 警告登録の場合
					if Request("hidSubPhase") = 1 Then 
						apintPortal_ErrorCd = 22
					else
						apintPortal_ErrorCd = 23
					end if
					%>
					<!--#INCLUDE FILE="../tbf000/error.asp"-->
					<%
				Case 11				'★ 警告詳細選択表示の場合
					Call asConfigWarningDetailsSelectHtml()
			End Select
		Else
			%>
			<!--#INCLUDE FILE="../tbf000/error.asp"-->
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
			Case 9
				'【POPUP】設定用店舗検索画面 
				%>
				<div id="divConfigSearchTenpoArea" class="PopupWrapper divConfigSearchTenpoArea">
					<%
					Call asConfigSearchTenpoHtml() 
					%>
				</div>
			<%	
			Case 10
				'【POPUP】設定用ﾊﾟﾀｰﾝ検索画面 
				%>
				<div id="divConfigSearchPatternArea" class="PopupWrapper divConfigSearchPatternArea">
					<%
					Call asConfigSearchPatternHtml()
					%>
				</div>
		<%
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
Sub asMessageHtml(xstrMessage)
'************************************************************************
'*	関数名		: Sub asMessageHtml
'*	機能概要	: メッセージHTMLを出力
'*	引数		: xstrMessage：メッセージ
'*	備考		:
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'************************************************************************
%>
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub
%>


<%
Sub asPortalHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asPortalHtml_ForSmartPhone() 
'*  機能概要	: 勤怠ポータル部のHTMLを出力する(スマートフォン向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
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
<script type="text/javascript" src="../tbf000/portal.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tbf000/ss_noframe.css?20141204121212">
<title>勤怠管理ポータル</title>
</head>
<body>

<div class="divMain">
	<%
	If apintPortal_ErrorCd = 0 Then
		Call asMeisaiHtml_ForSmartPhone()
	Else
		%>
		<!--#INCLUDE FILE="../tbf000/error.asp"-->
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