<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.30 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="error.asp"-->

<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="title_js.asp"-->
<!--#INCLUDE FILE="../../../portal/login_deviceTypeSetter.asp"-->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.9.5   新規作成 by 神田
'*              : Rev 12.12.13 曜日が不正(スマホのみ)のバグ修正 by 神田
'*              : Rev 14.11.18 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'*          　　: Rev 23.5.26  V2A9-765 「非同期通信に失敗しました」という表示が出てシフト入力ができない（help-9547） by 松尾
'************************************************************************

	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>

<%
Sub asMain()


	apintErrCd = 0
	aplngKigyoCd  = CStr(Trim(Request("KigyoCode")))
	apstrNaibuShainCD  = CStr(Trim(Request("ShainCode")))
	apstrDateFrom = CStr(Trim(Request("DateFrom")))
	apstrDateTo   = CStr(Trim(Request("DateTo")))

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		apintErrCd = 99
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(default.asp):" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If

    'デバイス定数をセッションに設定
    Call afSetSessionDeviceType

	'引数チェック
	If Not afCheckURL() Then
		apintErrCd = P_CON_ERR_URL_WRONG
		Exit Sub
	End If

	'検索部ﾃﾞｰﾀ取得
	If Not afMain_Kensaku() Then
		'DB接続解除
		Call cfCloseDatabase()
		Exit Sub
	End If

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************
Dim xWidth
Dim xSubWidth

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xWidth = "93%"
		xSubWidth = "93%"
	Else
		'PC・タブレット
		xWidth = "700px"
		xSubWidth = "500px"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<!-- SmartPhone -->
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%End If%>
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()

'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asJavaScript_Command()
	Call asJavaScript_Kensaku()
	Call asJavaScript_Title()
End If
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="tef200.css">
<title><%= P_CON_TITLE %></title>
</head>


<body>

<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:<%=xWidth%>;">
		<!--#INCLUDE FILE="title.asp"-->
	</div>

</div>



<div class="divMain">
<%	If apintErrCd = 0 Then
	'検索部%>
	<div id="divKensakuFrame" class="divKensakuFrame" style="width:<%=xWidth%>;height:auto;">
<%		Call asMakeHtml_Kensaku()%>
	</div>

<%	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'明細部(条件)%>
	<div id="divMeisaiJouken" style="width:<%=xWidth%>;"></div>
	<%'明細部(明細)%>
	<div id="divMeisai"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>


<div id="divShinsei" class="PopupWrapper common_search_background" style="width:<%= xSubWidth %>;"></div>

<%
Call csCommonDivHtml()	'共通使用div読込み用
%>

</div>
</body>
</html>
<%
End Sub
%>
