<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr180/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 共通初期処理
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************

	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>


<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'************************************************************************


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


Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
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
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()
'* 部署選択Include *
Call csIncludeBushoSelectHeader_Param("idBushoSelector", False) 

'* 管理区分選択(企業識別なし版)Include *
Call csIncludeKanriKubun2SelectHeader()
'* 従業員検索 *
Call csIncludeJugyoinSearchHeader_Param(False, False, True, False)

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
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>


<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tbr180/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:840px;">
		<!--#INCLUDE FILE="../tbr180/title.asp"-->
	</div>

</div>

<div class="divMain">
<%	If apintErrCd = 0 Then
	'検索部%>
	<div id="divKensaku" style="width:840px;">
		<div id="divKensakuFrame" class="divKensakuFrame">
<%			Call asMakeHtml_Kensaku()%>
		</div>
	</div>

<%	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'明細部%>
	<div id="divMeisai_jouken" style="width:840px;"></div>
	<div id="divMeisai_meisai"></div>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" style="width:100%;"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

<%
Call csCommonDivHtml()				'共通使用div読込み用
Call csCreateTenpoSearchHtml()		'【POPUP】店舗検索画面
Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)	'【POPUP】従業員検索画面
%>

</div>
</body>
</html>
<%
End Sub
%>
