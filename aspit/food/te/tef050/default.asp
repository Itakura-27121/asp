<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.10.13 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : シフト変更申請入力：初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 12.11.19 iOS6,Android4対応 by 高木
'*              : Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 15.8.20  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 追加修正 by 藤本
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'*              : Rev 15.11.20 pop_pdf.aspのタイトルをベタ書きに修正(const値廃止) by 土井
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 18.9.20  No.18_037 レスポンス改善(s-867) by 松尾み
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../tef050/include_default.asp"-->
<%
	SESSION("PROCID") = "TEF050"
	agstrLogName = SESSION("PROCID")


	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev ??.?.?   ？？？？？ by ？？
'************************************************************************


	'セッションの値設定
	Call cfSessionSet()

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
	apintFcMode       = CLng(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	'画面遷移ﾌﾗｸﾞ初期化
	apblnBackFlag_tef06 = False
	'画面遷移ﾌﾗｸﾞ設定
	If CStr(Request("hidTEF06")) <> "" Then
		apblnBackFlag_tef06 = True
	End If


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
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.8.20  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
Dim xStyle

	xStyle = ""
	If apblnBackFlag_tef06 Then
		xStyle = "display:none;"
	End If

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
'* 部署選択Include *
Call csIncludeBushoSelectHeader_Param("idBushoSelector", False)
'* 従業員選択Include *
Call csIncludeJugyoinSearchHeader_Param(False, apblnConst_DebugMode, True, False)
'* 共通関数Include *
Call csGetCookie
Call csSetCookie
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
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
<link rel="StyleSheet" type="text/css" href="tef050.css">
<title><%= P_CON_TITLE %></title>
</head>


<body>

<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand" style="width:800px; <%=xStyle%>">
		<!--#INCLUDE FILE="command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:800px; <%=xStyle%>">
		<!--#INCLUDE FILE="title.asp"-->
	</div>

</div>


<div class="divMain" id="divKensakuMeisai">
<%	If apintErrCd = 0 Then
	'検索部%>
	<div id="divKensakuFrame" class="divKensakuFrame" style="width:800px;height:auto; <%=xStyle%>">
<%		Call asMakeHtml_Kensaku()%>
	</div>

<%	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'明細部(条件)%>
	<div id="divMeisaiJouken" style="width:800px;"></div>
	<%'明細部(明細)%>
	<div id="divMeisai"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

</div>

<div id="divShinsei" class="PopupWrapper common_search_background"></div>

<div id="divMail" class="PopupWrapper common_search_background"></div>

<%
Call csCommonDivHtml()				'共通使用div読込み用
Call asMakeDivHtmlSecond()
Call csCreateTenpoSearchHtml()		'【POPUP】店舗検索画面
Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)	'【POPUP】従業員検索画面
%>
<script Language="JavaScript">
<!--
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#Ajax_divWait").hide();
}
//-->
</script>
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
<script type="text/javascript" src="../../../food/common_t/js_ajax_escape.js"></script>
</body>
</html>
<%
End Sub
%>
