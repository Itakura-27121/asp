<!-- default_view.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../thf410/kensaku_view.asp"-->
<!--#INCLUDE FILE="../thf410/common_js.asp"-->
<!--#INCLUDE FILE="../thf410/kensaku_common_js.asp"-->
<!--#INCLUDE FILE="../thf410/title_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : default_view.asp
'*  機能概要    : 初期画面の表示
'*  備考        : 
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavaScriptHtml()
Call csSetCookie()
Call csGetCookie()

'表示画面別のヘッダファイル
If apstrMessage = "" Then
	Call asCreateTitleJavascript()
	Call asCreateCommonJavascript()
	Call asJavaScript_PC
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_THF410 %>">
<title><%= P_CON_TITLE %></title>
</head>
<body>

<div class="divHeader">
	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../thf410/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../thf410/title_view.asp"-->
	</div>
</div>
<div class="divMain">
	<%
	If apstrMessage = "" Then
		'--- 検索画面表示
		Call asCreateKensakuHtml
		%><div id="divUpdate" style="width:100%;" style="display:none;"></div><%
		'--- 明細部
		%><div id="divMeisai" style="width:100%;" style="display:none;"></div><%
		%><div id="divCheckTanaoroshi" style="width:100%;" style="display:none;"></div><%
		%><div id="divBatch" style="width:100%;"></div><%
		'--- 検索待機中画像
		Call csCommonAjaxWaitHtml()
		'--- 共通使用div読込み用
		Call csCommonDivHtml
		'--- 店舗検索レイヤ
		Call csCreateTenpoSearchLayerHtml_Param(False)
		'--- 仕入先検索レイヤ
		Call csCreateShiiresakiSearchLayerHtml_Param(False)
		
	Else
		Call asMake_MessageHtml(apstrMessage)
	End If
	%>
</div>
<div id="divZenTanaoroshiSet" style="width:100%;"></div>

</body>
</html>
<%	
End Sub
%>
