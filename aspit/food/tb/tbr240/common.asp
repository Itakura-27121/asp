<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr240/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 共通初期処理
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>

<%

	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>


<%
Sub asMain()


	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(common.asp):" & err.Description, "Error", SESSION("PROCID"))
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
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xWidthStyle

	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット
		xWidthStyle = "width:" & P_CON_TABLE_WIDTH & ";"
	Else
	'スマートフォン
		xWidthStyle = ""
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

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()

'* 共通関数Include *
Call csGetCookie
Call csSetCookie
%>

<%
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asJavaScript_Command()
	Call asJavaScript_Common()
	Call asJavaScript_Title()
	Call asJavaScript_Kensaku()
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tbr240/tbr240.css">
<title><%= P_CON_TITLE %></title>
</head>


<body>

<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand" style="<%=xWidthStyle%>">
		<!--#INCLUDE FILE="../tbr240/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%=xWidthStyle%>">
		<!--#INCLUDE FILE="../tbr240/title.asp"-->
	</div>

</div>


<div class="divMain" id="divKensakuMeisai">
<%	If apintErrCd = 0 Then
	'検索部%>
	<div id="divKensakuFrame" class="divKensakuFrame" style="<%=xWidthStyle%>height:auto;">
<%		Call asMakeHtml_Kensaku()%>
	</div>

<%	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'明細部%>
	<div id="divMeisai"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

<%
Call csCommonDivHtml()			'共通使用div読込み用
If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	Call csCreateTenpoSearchHtml()			'【POPUP】店舗検索画面(PC・タブレット)
Else
	Call csCreateTenpoSearchHtml_NoFrame()	'【POPUP】店舗検索画面(スマホ)
End If
%>

</div>
</body>
</html>
<%
End Sub
%>
