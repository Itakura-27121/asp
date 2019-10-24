<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: gef040からの移行(ﾌﾟﾛｸﾞﾗﾑ名のみ変更。仕様書はgef040のまま)
'*  　　　　　　　: →Rev 12.8.3 より新系プログラムに変更
'*  更新履歴　　　: Rev 11.9.26  新規作成 by 神田
'*  　　　　　　　: Rev 12.8.3   新勤怠4次対応 by 神田
'*          　　  : Rev 12.11.15 iOS6,Android4対応 by 西野
'*				  : Rev 12.11.21 iOS6,Android4対応 by 高木
'*				  : Rev 12.12.13 年セレクトの範囲修正 by 神田
'*  　　　　　　  : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
%>
<!-- Revision 14.11.20 -->
<%
	SESSION("PROCID") = "TEF030"


	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>

<%
Sub asMain()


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
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'*          　　: Rev 12.11.15 iOS6,Android4対応(ﾚｲｱｳﾄ微調整) by 西野
'************************************************************************
Dim xClass

	If Cstr(Session("wk_ComType")) = CON_TENPO Then
		xClass = "nodisp"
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
%>

<%
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asJavaScript_Command()
	Call asJavaScript_Common()
	Call asJavaScript_Title()
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>


<body>

<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand" style="width:600px;">
		<!--#INCLUDE FILE="command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:600px;">
		<!--#INCLUDE FILE="title.asp"-->
	</div>

</div>


<div class="divMain" id="divKensakuMeisai">
<%	If apintErrCd = 0 Then
	'検索部%>
	<div id="divKensakuFrame" class="divKensakuFrame <%=xClass%>" style="width:600px;height:auto;">
<%		Call asMakeHtml_Kensaku()%>
	</div>

<%	Else
	'ｴﾗｰ時
		Call asMakeErrorHtml()
	End If%>

	<%'明細部%>
	<div id="divMeisai"style="width:690px;"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

</div>

</div>

<%
Call csCommonDivHtml()			'共通使用div読込み用
Call csCreateTenpoSearchHtml()	'【POPUP】店舗検索画面
%>

</body>
</html>
<%
End Sub
%>
